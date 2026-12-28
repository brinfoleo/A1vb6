using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Sales;
using A1.Core.Stock;

namespace A1.Data;

/// <summary>Supplier invoices and their effect on stock and payables (VB6 formFaturamentoNFeEntrada).</summary>
public sealed class EntryRepository(Database database, Session session) : IEntryRepository
{
    private const string Invoices = "faturamentonfeentrada";

    private readonly StockRepository _stock = new(database, session);

    private (string, object?) Company => ("@company", session.CompanyId);

    private static string Now => DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);

    public IReadOnlyList<EntrySummary> Latest(int limit) => database.Query(
        $"SELECT Id, ide_nNF, ide_dEmi, emit_xNome, total_vNF FROM {Invoices} WHERE Id_Empresa = @company " +
        $"ORDER BY Id DESC LIMIT {limit}",
        r =>
        {
            var row = NfeRepository.ReadRow(r);
            var issued = DateOnly.TryParse(row["ide_dEmi"], CultureInfo.InvariantCulture, out var day)
                ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : "";
            return new EntrySummary(
                int.Parse(row["Id"], CultureInfo.InvariantCulture), row["ide_nNF"], issued, row["emit_xNome"],
                row["total_vNF"]);
        },
        Company);

    public int SupplierId(string taxId) => Integer(database.Query(
        "SELECT Id FROM fornecedores WHERE Id_Empresa = @company " +
        "AND REPLACE(REPLACE(REPLACE(Doc,'.',''),'/',''),'-','') = @doc LIMIT 1",
        NfeRepository.ReadRow, Company, ("@doc", taxId)).FirstOrDefault()?["Id"]);

    public int ProductFor(string supplierTaxId, string supplierCode) => Integer(database.Query(
        "SELECT i.det_IdProduto FROM faturamentonfeentradaitens i " +
        $"JOIN {Invoices} n ON n.IdNFe = i.IdNFe " +
        "JOIN estoqueproduto p ON p.Id = i.det_IdProduto " +
        "WHERE n.Id_Empresa = @company AND n.emit_CNPJ = @doc AND i.det_cProd = @code AND p.Status = 'ATIVO' " +
        "AND (@warehouse = 0 OR p.Deposito = @warehouse) ORDER BY i.Id DESC LIMIT 1",
        NfeRepository.ReadRow, Company, ("@doc", supplierTaxId), ("@code", supplierCode),
        DefaultWarehouse.Parameter(database, session))
        .FirstOrDefault()?["det_IdProduto"]);

    public string CompanyTaxId() => database.Query(
        "SELECT CNPJ FROM empresas WHERE Id = @company", NfeRepository.ReadRow, Company)
        .FirstOrDefault()?["CNPJ"] ?? "";

    public EntryDefaults Defaults()
    {
        var config = Config();
        return new EntryDefaults(
            Integer(config?["FornecedorCC"]), Integer(config?["FornecedorTpDoc"]),
            Integer(config?["FornecedorPlanoContas"]));
    }

    public IReadOnlyList<LookupItem> CostCentres() => database.Query(
        "SELECT Id, Descricao FROM financeirocentrocustos WHERE Id_Empresa = @company ORDER BY Descricao",
        r => new LookupItem(Convert.ToInt32(r.GetValue(0)), Convert.ToString(r.GetValue(1)) ?? ""), Company);

    public int Save(EntryInvoice invoice, int supplierId, EntryOptions options)
    {
        if (supplierId == 0)
        {
            throw new IssueException("Fornecedor não registrado no sistema. Cadastre-o antes de gravar a nota.");
        }

        if (options.Stock && invoice.Items.FirstOrDefault(i => i.ProductId == 0) is { } unknown)
        {
            throw new IssueException(
                $"O item {unknown.Columns["det_cProd"]} não foi identificado junto ao estoque. Favor verificar!");
        }

        if (options.Financial && invoice.Charges.Any(c => c.CostCentreId == 0 || c.DocumentTypeId == 0))
        {
            throw new IssueException("Favor vincular as duplicatas a um centro de custos e tipo de documento.");
        }

        return database.InTransaction("Purchase invoice", transaction =>
        {
            var key = invoice.AccessKey;
            var number = invoice["ide_nNF"];
            var taxId = invoice["emit_CNPJ"];
            var exists = transaction.Query(
                $"SELECT Id FROM {Invoices} WHERE Id_Empresa = @company " +
                "AND (IdNFe = @key OR (ide_nNF = @number AND emit_CNPJ = @doc)) LIMIT 1",
                NfeRepository.ReadRow, Company, ("@key", key), ("@number", number), ("@doc", taxId));
            if (exists.Count > 0)
            {
                throw new IssueException("Nota fiscal já registrada no sistema.");
            }

            var header = invoice.Header.Where(h => !h.Key.StartsWith("cobr_", StringComparison.Ordinal))
                .Select(h => (h.Key, Stored(h.Value))).ToList();
            header.AddRange(
            [
                ("IdNFe", key), ("emit_id", supplierId), ("dest_idDest", "10"), ("MovEstoque", Flag(options.Stock)),
                ("MovFinanceiro", Flag(options.Financial)), ("MovFisco", Flag(options.Fiscal)),
                ("NFDevolucao", Flag(options.Return)), ("retICMSST", 0), ("xmlNfe", invoice.Xml),
            ]);
            var id = Insert(transaction, Invoices, header);

            var config = Config();
            var warehouse = config?["EstoqueDepositoPadrao"] ?? "";
            var updateCost = config?["EstoqueAtualizarCusto"] == "1";
            var allowed = DefaultWarehouse.Parameter(database, session);
            foreach (var item in invoice.Items)
            {
                if (item.ProductId != 0 && transaction.Query(
                    "SELECT Id FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id" + DefaultWarehouse.Condition,
                    NfeRepository.ReadRow, Company, ("@id", item.ProductId), allowed).Count == 0)
                {
                    throw new IssueException($"Produto {item.ProductId} não encontrado no depósito padrão.");
                }

                var values = item.Columns.Select(c => (c.Key, Stored(c.Value))).ToList();
                values.AddRange([("IdReg", id), ("IdNFe", key), ("det_IdProduto", item.ProductId)]);
                if (options.Stock)
                {
                    var unit = Text(item.StockUnitValue);
                    var original = item.Columns;
                    var movement = new StockMovement(
                        item.ProductId, 0, invoice.Issued, number, invoice["emit_xNome"], taxId, item.StockQuantity,
                        item.StockUnitValue,
                        $"Unid.: {original["det_uCom"]}  Qtd.: {original["det_qCom"]} Vl.Unit.: {original["det_vUnCom"]}")
                    {
                        AccessKey = key,
                        NameId = supplierId,
                    };
                    if (_stock.Apply(transaction, movement, true, item.ProductId, item.StockQuantity, warehouse, 0) is null)
                    {
                        throw new IssueException($"Produto {item.ProductId} não encontrado.");
                    }

                    var product = transaction.Query(
                        "SELECT Unidade FROM estoqueproduto WHERE Id = @id", NfeRepository.ReadRow,
                        ("@id", item.ProductId)).First();
                    values.AddRange(
                    [
                        ("Estoque_Unid", Stored(product["Unidade"])),
                        ("Estoque_Qtd", item.StockQuantity.ToString("0.0000", CultureInfo.InvariantCulture)),
                        ("Estoque_vUnit", unit),
                    ]);
                    if (updateCost)
                    {
                        transaction.Execute(
                            "UPDATE estoqueproduto SET Custo = @cost WHERE Id_Empresa = @company AND Id = @id",
                            Company, ("@cost", PreSaleRules.Stored(item.StockUnitValue, 2)), ("@id", item.ProductId));
                    }
                }

                Insert(transaction, "faturamentonfeentradaitens", values);
            }

            foreach (var charge in invoice.Charges)
            {
                var value = PreSaleRules.Stored(charge.Value, 2);
                Insert(transaction, "faturamentonfeentradacobranca",
                [
                    ("IdReg", id), ("IdNFe", key), ("cobr_nFat", Stored(invoice["cobr_nFat"])),
                    ("cobr_vOrig", Stored(invoice["cobr_vOrig"])), ("cobr_vDesc", Stored(invoice["cobr_vDesc"])),
                    ("cobr_vLiq", Stored(invoice["cobr_vLiq"])), ("cobr_nDup", Stored(charge.Number)),
                    ("cobr_dVenc", Iso(charge.Due)), ("cobr_vDup", value), ("cobr_PlanoContas", charge.ChartId),
                    ("cobr_CC", charge.CostCentreId), ("cobr_tpDoc", charge.DocumentTypeId),
                ]);
                if (options.Financial)
                {
                    Insert(transaction, "financeirocontasprcadastro",
                    [
                        ("ContaPR", "P"), ("Tabela", "FORNECEDORES"), ("Emissao", Iso(invoice.Issued)),
                        ("NumFatura", number), ("VlFatura", Stored(invoice["cobr_vLiq"])), ("idSacado", supplierId),
                        ("Nome", Stored(invoice["emit_xNome"])), ("CNPJ", taxId), ("Conta", 0),
                        ("CentroCusto", charge.CostCentreId), ("TpDocumento", charge.DocumentTypeId),
                        ("PlanoContas", charge.ChartId), ("Vencimento", Iso(charge.Due)),
                        ("NumDuplicata", Stored(charge.Number)), ("VlDuplicata", value), ("VlCobrado", value),
                        ("Multa", "0"), ("Juros", "0"), ("IdBanco", 0), ("Acrescimo", "0"), ("Abatimento", "0"),
                        ("Deducoes", "0"), ("MultaMora", "0"), ("DiasProtesto", 0), ("ide_NFe", key),
                        ("FixoVariavel", "V"), ("IdFixa", 0),
                    ]);
                }
            }

            return id;
        });
    }

    public void Delete(int id) => database.InTransaction("Delete purchase invoice", transaction =>
    {
        var invoice = transaction.Query(
            $"SELECT IdNFe, ide_nNF, emit_xNome FROM {Invoices} WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
            NfeRepository.ReadRow, Company, ("@id", id)).FirstOrDefault()
            ?? throw new IssueException("Nota não encontrada.");
        var key = invoice["IdNFe"];
        // VB6 falls back to the record number for notes typed without an access key.
        var reference = key.Trim() == "" ? id.ToString(CultureInfo.InvariantCulture) : key;
        var settled = transaction.Query(
            "SELECT Id FROM financeirocontasprcadastro WHERE Id_Empresa = @company AND ide_NFe = @key " +
            "AND DataQuitacao IS NOT NULL LIMIT 1",
            NfeRepository.ReadRow, Company, ("@key", reference));
        if (settled.Count > 0)
        {
            throw new IssueException("Há duplicatas quitadas. Retire a quitação antes de excluir a nota.");
        }

        if (key.Trim() != "")
        {
            // What this invoice still holds in stock, product by product.
            var held = transaction.Query(
                    "SELECT IdProduto, Movimento, Quantidade, Deposito FROM estoquekardex " +
                    "WHERE Id_Empresa = @company AND NFe = @key", NfeRepository.ReadRow, Company, ("@key", key))
                .GroupBy(r => (Product: Integer(r["IdProduto"]), Warehouse: r["Deposito"]))
                .Select(g => (g.Key.Product, g.Key.Warehouse, Quantity: g.Sum(r =>
                    r["Movimento"].StartsWith("SOMAR", StringComparison.OrdinalIgnoreCase)
                        ? Number(r["Quantidade"]) : -Number(r["Quantidade"]))));
            foreach (var (product, warehouse, quantity) in held.Where(h => h.Quantity != 0).ToList())
            {
                var balance = transaction.Query(
                    "SELECT Saldo FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
                    NfeRepository.ReadRow, Company, ("@id", product)).FirstOrDefault();
                if (balance is null)
                {
                    continue;
                }

                var after = (Number(balance["Saldo"]) - quantity).ToString("F3", CultureInfo.InvariantCulture);
                transaction.Execute(
                    "UPDATE estoqueproduto SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
                    Company, ("@balance", after), ("@id", product));
                Insert(transaction, "estoquekardex",
                [
                    ("IdProduto", product), ("Deposito", warehouse == "" ? null : warehouse),
                    ("Data", Iso(DateOnly.FromDateTime(DateTime.Today))),
                    ("DataMov", Iso(DateOnly.FromDateTime(DateTime.Today))), ("Documento", invoice["ide_nNF"]),
                    ("Quantidade", Math.Abs(quantity).ToString("F3", CultureInfo.InvariantCulture)),
                    ("Movimento", quantity > 0 ? "SUBTRAIR (-)" : "SOMAR (+)"), ("Saldo", after),
                    ("Obs", "EXCLUSAO DA NFE DE ENTRADA"), ("Nome", invoice["emit_xNome"]), ("NFe", key),
                ]);
            }
        }

        transaction.Execute(
            "DELETE FROM financeirocontasprcadastro WHERE Id_Empresa = @company AND ide_NFe = @key",
            Company, ("@key", reference));
        foreach (var table in new[] { "faturamentonfeentradaitens", "faturamentonfeentradacobranca" })
        {
            transaction.Execute(
                $"DELETE FROM {table} WHERE Id_Empresa = @company AND IdReg = @id", Company, ("@id", id));
        }

        transaction.Execute($"DELETE FROM {Invoices} WHERE Id_Empresa = @company AND Id = @id", Company, ("@id", id));
        return 0;
    });

    private NfeRow? Config() => database.Query(
        "SELECT * FROM configuracoes WHERE Id_Empresa = @company", NfeRepository.ReadRow, Company).FirstOrDefault();

    private int Insert(Database.Transaction transaction, string table, List<(string Column, object? Value)> values)
    {
        values.AddRange([("DtHr", Now), ("Id_Empresa", session.CompanyId), ("UsuID", session.UserId)]);
        return transaction.Execute(
            $"INSERT INTO {table} ({string.Join(", ", values.Select(v => v.Column))}) " +
            $"VALUES ({string.Join(", ", values.Select((_, i) => "@p" + i))})",
            [.. values.Select((v, i) => ("@p" + i, v.Value))]);
    }

    private static object? Stored(string value) => value.Trim() == "" ? null : LegacyText.ForInsert(value.Trim());

    private static string Flag(bool value) => value ? "1" : "0";

    private static string Text(decimal value) => value.ToString("0.0000000000", CultureInfo.InvariantCulture);

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    private static int Integer(string? value) => int.TryParse(value, out var number) ? number : 0;

    private static decimal Number(string value) => decimal.TryParse(
        value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
}
