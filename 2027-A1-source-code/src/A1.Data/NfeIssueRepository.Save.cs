using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Core.Sales;

namespace A1.Data;

// Writing the invoice: header, lines, charges, stock and receivables, all or nothing.
public sealed partial class NfeIssueRepository
{
    public bool NumberExists(string series, string number) => database.Query(
        "SELECT Id FROM faturamentonfe WHERE Id_Empresa = @company AND ide_serie = @series AND ide_nNF = @number LIMIT 1",
        r => 1, Company, ("@series", series), ("@number", number)).Count > 0;

    public int NextNumber(NfeRow invoiceType)
    {
        var config = Rows("SELECT Ambiente FROM configuracoes WHERE Id_Empresa = @company").FirstOrDefault();
        var last = database.Query(
            "SELECT MAX(CAST(ide_nNF AS UNSIGNED)) FROM faturamentonfe " +
            "WHERE Id_Empresa = @company AND ide_serie = @series AND ide_tpAmb = @environment",
            r => r.IsDBNull(0) ? 0 : Convert.ToInt32(r.GetValue(0), CultureInfo.InvariantCulture),
            Company, ("@series", invoiceType["Serie"]), ("@environment", config?["Ambiente"] ?? "")).FirstOrDefault();
        return last > 0 ? last + 1 : Math.Max(1, Number(invoiceType["numInicial"]));
    }

    public bool IsAlreadyInvoiced(int preSaleId) => database.Query(
        "SELECT Id FROM faturamentonfe WHERE Id_Empresa = @company AND ger_idPV = @id LIMIT 1",
        r => 1, Company, ("@id", preSaleId)).Count > 0;

    public void Save(IssueDraft draft, IssueSource source) => database.InTransaction("Issue invoice", transaction =>
    {
        if (NumberExists(source.InvoiceType["Serie"], draft.Number))
        {
            throw new IssueException($"Número de nota fiscal {draft.Number} já cadastrado.");
        }

        Insert(transaction, "faturamentonfe", Values(draft.Header));
        foreach (var item in draft.Items)
        {
            if (source.InvoiceType["MovEstoque"] is not ("" or "0"))
            {
                MoveStock(transaction, draft, source, item, item.ProductId, Parse(item.StockQuantity), 0);
            }

            Insert(transaction, "faturamentonfeitens", Values(item.Fields));
        }

        foreach (var charge in draft.Charges)
        {
            Insert(transaction, "faturamentonfecobranca", Values(charge.Fields));
            if (source.InvoiceType["MovContasPR"] == "1")
            {
                Receivable(transaction, draft, source, charge);
            }
        }

        return 0;
    });

    // Follows VB6 MovimentarEstoque, including the components of a kit.
    private void MoveStock(
        Database.Transaction transaction, IssueDraft draft, IssueSource source, DraftItem item, int productId,
        decimal quantity, int depth)
    {
        var decimals = Math.Max(0, Number(source.Config["cDecQtd"]));
        var product = transaction.Query(
            "SELECT Saldo, Unidade FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
            NfeRepository.ReadRow, Company, ("@id", productId)).FirstOrDefault()
            ?? throw new IssueException($"Produto {productId} não encontrado no estoque.");
        var entry = draft["ide_tpNf"] == "0";
        var moved = PreSaleRules.Round(quantity, decimals);
        var balance = PreSaleRules.Round(Parse(product["Saldo"]), decimals) + (entry ? moved : -moved);
        var stored = PreSaleRules.Stored(balance, decimals);

        transaction.Execute(
            "UPDATE estoqueproduto SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
            Company, ("@balance", stored), ("@id", productId));
        Insert(transaction, "estoquekardex",
        [
            ("idProduto", productId),
            ("Deposito", Number(source.Config["EstoqueDepositoPadrao"])),
            ("Data", draft["ide_dEmi"]),
            ("DataMov", DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
            ("Documento", draft.Number),
            ("Descricao", LegacyText.ForInsert("Movimentação automatica pelo sistema")),
            ("Quantidade", PreSaleRules.Stored(quantity, decimals)),
            ("Unidade", Text(product["Unidade"])),
            ("ValorUnitario", item.StockUnitPrice),
            ("ValorTotal", item.Total),
            ("Movimento", entry ? "SOMAR (+)" : "SUBTRAIR (-)"),
            ("Saldo", stored),
            ("Obs", Text(item.StockNote)),
            ("idNome", Number(draft["dest_idDest"])),
            ("Nome", Text(draft["dest_xNome"])),
            ("docNome", Text(draft["dest_CNPJ"])),
            ("NFe", draft.AccessKey),
        ]);

        if (depth > 3)
        {
            return;
        }

        var components = transaction.Query(
            "SELECT IdItemKit, qtd FROM estoqueprodutokit WHERE idProduto = @id",
            NfeRepository.ReadRow, ("@id", productId));
        foreach (var component in components)
        {
            MoveStock(
                transaction, draft, source, item, Number(component["IdItemKit"]),
                PreSaleRules.Round(Parse(component["qtd"]) * quantity, decimals), depth + 1);
        }
    }

    private void Receivable(
        Database.Transaction transaction, IssueDraft draft, IssueSource source, DraftCharge charge)
    {
        var (customer, type, account) = (source.Customer, source.InvoiceType, source.Account);
        int Own(string column, string fallback) =>
            customer[column].Trim() is "0" or "" ? Number(type[fallback]) : Number(customer[column]);

        Insert(transaction, "financeirocontasprcadastro",
        [
            ("Tabela", "CLIENTES"),
            ("ContaPR", "R"),
            ("Emissao", draft["ide_dEmi"]),
            ("NumFatura", draft.Number),
            ("VlFatura", charge.Original),
            ("IdSacado", customer["Id"]),
            ("Nome", Text(draft["dest_xNome"])),
            ("CNPJ", Text(draft["dest_CNPJ"])),
            ("Conta", Number(type["Conta"])),
            ("CentroCusto", Own("CentroCustos", "CentroCusto")),
            ("TpDocumento", Number(source.PreSale["FormaPagamento"])),
            ("PlanoContas", Own("PlanoContas", "PlanoContas")),
            ("Vencimento", charge.DueDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
            ("NumDuplicata", charge.Number),
            ("VlDuplicata", charge.Value),
            ("Multa", Text(account?["Multa"] ?? "")),
            ("Juros", Text(account?["Juros"] ?? "")),
            ("idBanco", Text(account?["Banco"] ?? "")),
            ("Acrescimo", "0"),
            ("Abatimento", "0"),
            ("Deducoes", "0"),
            ("MultaMora", "0"),
            ("vlCobrado", charge.Value),
            ("DiasProtesto", Text(account?["DiasProtesto"] ?? "")),
            ("ide_NFe", draft.AccessKey),
            ("FixoVariavel", "V"),
            ("IdFixa", "0"),
        ]);
    }

    // As VB6 writes new rows: text in capitals without accents, blank as NULL, stamped with who and when.
    private static (string Column, object? Value)[] Values(IReadOnlyList<Field> fields) =>
    [
        .. fields.Select(f => (f.Column, f.Kind switch
        {
            FieldKind.Text => Text(f.Value),
            FieldKind.Number => f.Value.Trim() == "" ? 0 : (object)f.Value,
            _ => f.Value == "" ? null : f.Value,
        })),
    ];

    private static object? Text(string value) =>
        value.Trim() == "" ? null : LegacyText.ForInsert(value);

    private void Insert(Database.Transaction transaction, string table, (string Column, object? Value)[] values)
    {
        (string Column, object? Value)[] all =
        [
            ("DtHr", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
            ("Id_Empresa", session.CompanyId),
            ("UsuID", session.UserId),
            .. values,
        ];
        transaction.Execute(
            $"INSERT INTO {table} ({string.Join(", ", all.Select(v => v.Column))}) " +
            $"VALUES ({string.Join(", ", all.Select((_, i) => "@p" + i))})",
            [.. all.Select((v, i) => ("@p" + i, v.Value))]);
    }

    private static decimal Parse(string value) => decimal.TryParse(
        value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
}
