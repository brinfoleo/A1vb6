using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;

namespace A1.Data;

public sealed class NfeEventRepository(Database database, Session session) : INfeEventRepository
{
    private (string, object?) Company => ("@company", session.CompanyId);

    private static string Now => DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);

    public NfeRow Config() => Rows("SELECT * FROM configuracoes WHERE Id_Empresa = @company").FirstOrDefault()
        ?? throw new IssueException("Configurações da empresa não encontradas.");

    public EventContext? Load(string accessKey)
    {
        var invoice = Rows("SELECT * FROM faturamentonfe WHERE Id_Empresa = @company AND IdNFe = @key",
            ("@key", accessKey)).FirstOrDefault();
        var company = Rows("SELECT * FROM empresas WHERE Id = @company").FirstOrDefault();
        return invoice is null || company is null ? null : new EventContext(invoice, Config(), company);
    }

    public void Cancel(EventContext context, string reason) => database.InTransaction("Cancel invoice", transaction =>
    {
        var key = context.Invoice["IdNFe"];
        transaction.Execute(
            "UPDATE faturamentonfe SET DtHr = @now, UsuID = @user, canc_xJust = @reason " +
            "WHERE Id_Empresa = @company AND IdNFe = @key",
            Company, ("@key", key), ("@now", Now), ("@user", session.UserId),
            ("@reason", LegacyText.ForUpdate(reason.Trim())));
        ReturnStock(transaction, key, "Estorno devido Nota Fiscal Cancelada");
        transaction.Execute(
            "DELETE FROM financeirocontasprcadastro WHERE Id_Empresa = @company AND ide_NFe = @key",
            Company, ("@key", key));
        return 0;
    });

    public void Delete(EventContext context) => database.InTransaction("Delete invoice", transaction =>
    {
        var key = context.Invoice["IdNFe"];
        if (context.Invoice["nProt"].Trim() != "")
        {
            throw new IssueException("Nota Fiscal já registrada na Receita Federal. Não é possível excluir!");
        }

        ReturnStock(transaction, key, "Entrada devido Nota Fiscal Excluida");
        foreach (var (table, column) in new[]
        {
            ("faturamentonfe", "IdNFe"), ("faturamentonfecobranca", "IdNFe"), ("faturamentonfeitens", "IdNFe"),
            ("financeirocontasprcadastro", "ide_NFe"),
        })
        {
            transaction.Execute(
                $"DELETE FROM {table} WHERE Id_Empresa = @company AND {column} = @key", Company, ("@key", key));
        }

        return 0;
    });

    public int SaveCorrection(EventContext context, string text)
    {
        var invoice = context.Invoice;
        return database.Insert(
            "INSERT INTO faturamentonfecartacorrecao (DtHr, Id_Empresa, UsuID, Nome, Doc, ChvNFe, nProt, dEmi, nNF, Correcao) " +
            "VALUES (@now, @company, @user, @name, @doc, @key, @protocol, @issued, @number, @text)",
            Company, ("@now", Now), ("@user", session.UserId), ("@name", invoice["dest_xNome"]),
            ("@doc", invoice["dest_CNPJ"]), ("@key", invoice["IdNFe"]), ("@protocol", invoice["nProt"]),
            ("@issued", invoice["ide_dEmi"]), ("@number", invoice["ide_nNF"]),
            ("@text", LegacyText.ForInsert(text.Trim())));
    }

    public string LastCorrection(string accessKey) => Rows(
        "SELECT Correcao FROM faturamentonfecartacorrecao WHERE Id_Empresa = @company AND ChvNFe = @key " +
        "ORDER BY Id DESC LIMIT 1", ("@key", accessKey)).FirstOrDefault()?["Correcao"] ?? "";

    public EventFile Disable(int typeId, int first, int last, DateOnly date, string reason)
    {
        if (first <= 0 || last < first || last - first > 999)
        {
            throw new IssueException("Informe um intervalo de números válido (no máximo 1000).");
        }

        if (reason.Trim().Length < 15)
        {
            throw new IssueException("A justificativa deve ter no mínimo 15 caracteres!");
        }

        var type = Rows("SELECT * FROM faturamentotiponotafiscal WHERE Id_Empresa = @company AND Id = @id",
            ("@id", typeId)).FirstOrDefault() ?? throw new IssueException("Selecione o Tipo de Nota Fiscal!");
        var config = Config();
        var company = Rows("SELECT * FROM empresas WHERE Id = @company").First();
        var state = Rows("SELECT codUF FROM tributacaouf WHERE Sigla = @uf", ("@uf", company["UF"]))
            .FirstOrDefault()?["codUF"] ?? "";
        var taxId = new string([.. company["CNPJ"].Where(char.IsAsciiDigit)]);
        var key = state + date.ToString("yy", CultureInfo.InvariantCulture) + taxId +
            type["Modelo"].Trim().PadLeft(2, '0') + type["Serie"].Trim().PadLeft(3, '0') +
            first.ToString("000000000", CultureInfo.InvariantCulture) +
            last.ToString("000000000", CultureInfo.InvariantCulture);
        var justification = LegacyText.ForInsert(reason.Trim());

        database.InTransaction("Disable invoice numbers", transaction =>
        {
            var used = transaction.Query(
                "SELECT ide_nNF FROM faturamentonfe WHERE Id_Empresa = @company AND ide_serie = @series " +
                "AND ide_tpAmb = @environment AND CAST(ide_nNF AS UNSIGNED) BETWEEN @first AND @last LIMIT 1",
                NfeRepository.ReadRow, Company, ("@series", type["Serie"]), ("@environment", config["Ambiente"]),
                ("@first", first), ("@last", last));
            if (used.Count > 0)
            {
                throw new IssueException("Impossível inutilizar: há número(s) já usado(s) em documentos fiscais.");
            }

            for (var number = first; number <= last; number++)
            {
                (string Column, object? Value)[] values =
                [
                    ("DtHr", Now), ("Id_Empresa", session.CompanyId), ("UsuID", session.UserId), ("IdNFe", key),
                    ("Versao", "4.00"), ("ide_cUF", state), ("ide_mod", type["Modelo"]), ("ide_Serie", type["Serie"]),
                    ("ide_nNF", number.ToString("000000000", CultureInfo.InvariantCulture)),
                    ("ide_dEmi", date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
                    ("ide_tpAmb", config["Ambiente"]), ("ide_verProc", NfeIssueRules.ProgramVersion),
                    ("total_vBC", "0.00"), ("total_vICMS", "0.00"), ("total_vBCST", "0.00"), ("total_vICMSST", "0.00"),
                    ("total_vProd", "0.00"), ("total_vFrete", "0.00"), ("total_vSeg", "0.00"), ("total_vDesc", "0.00"),
                    ("total_vOutro", "0.00"), ("total_vIPI", "0.00"), ("total_vPIS", "0.00"), ("total_vCOFINS", "0.00"),
                    ("total_vNF", "0.00"), ("inut_xJust", justification), ("dest_xNome", "INUTILIZADO"),
                    ("emit_CNPJ", taxId),
                ];
                transaction.Execute(
                    $"INSERT INTO faturamentonfe ({string.Join(", ", values.Select(v => v.Column))}) " +
                    $"VALUES ({string.Join(", ", values.Select((_, i) => "@p" + i))})",
                    [.. values.Select((v, i) => ("@p" + i, v.Value))]);
            }

            return 0;
        });

        return new EventFile($"{key}-ped-inu.txt",
        [
            $"ID|{key}", "versao|4.00", $"tpAmb|{config["Ambiente"]}", $"cUF|{state}",
            $"Ano|{date.ToString("yy", CultureInfo.InvariantCulture)}", $"mod|{type["Modelo"]}",
            $"Serie|{type["Serie"]}", $"CNPJ|{taxId}",
            $"nNFIni|{first.ToString("000000000", CultureInfo.InvariantCulture)}",
            $"nNFFin|{last.ToString("000000000", CultureInfo.InvariantCulture)}", $"xJust|{justification}",
        ]);
    }

    public void Update(string accessKey, IReadOnlyDictionary<string, string> values)
    {
        if (values.Count == 0)
        {
            return;
        }

        var columns = values.Keys.ToList();
        database.Execute(
            $"UPDATE faturamentonfe SET {string.Join(", ", columns.Select((c, i) => $"{c} = @p{i}"))} " +
            "WHERE Id_Empresa = @company AND IdNFe = @key",
            [Company, ("@key", accessKey),
                .. columns.Select((c, i) => ($"@p{i}", (object?)LegacyText.ForUpdate(values[c])))]);
    }

    // One movement back for each one recorded; kit components already have their own movements.
    private void ReturnStock(Database.Transaction transaction, string accessKey, string note)
    {
        var movements = transaction.Query(
            "SELECT * FROM estoquekardex WHERE Id_Empresa = @company AND NFe = @key ORDER BY Id",
            NfeRepository.ReadRow, Company, ("@key", accessKey));
        foreach (var movement in movements)
        {
            var product = transaction.Query(
                "SELECT Saldo FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
                NfeRepository.ReadRow, Company, ("@id", movement["idProduto"])).FirstOrDefault();
            if (product is null)
            {
                continue;
            }

            var quantity = Number(movement["Quantidade"]);
            var outward = movement["Movimento"].StartsWith("SUBTRAIR", StringComparison.OrdinalIgnoreCase);
            var decimals = movement["Quantidade"].Contains('.')
                ? movement["Quantidade"].Length - movement["Quantidade"].IndexOf('.') - 1
                : 0;
            var balance = (Number(product["Saldo"]) + (outward ? quantity : -quantity))
                .ToString("F" + decimals, CultureInfo.InvariantCulture);
            transaction.Execute(
                "UPDATE estoqueproduto SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
                Company, ("@balance", balance), ("@id", movement["idProduto"]));
            transaction.Execute(
                "INSERT INTO estoquekardex (DtHr, Id_Empresa, UsuID, idProduto, Deposito, Data, DataMov, Documento, " +
                "Descricao, Quantidade, Unidade, ValorUnitario, ValorTotal, Movimento, Saldo, Obs, idNome, Nome, " +
                "docNome, NFe) SELECT @now, Id_Empresa, @user, idProduto, Deposito, CURDATE(), CURDATE(), Documento, " +
                "Descricao, Quantidade, Unidade, ValorUnitario, ValorTotal, @movement, @balance, @note, idNome, Nome, " +
                "docNome, NFe FROM estoquekardex WHERE Id = @source",
                ("@now", Now), ("@user", session.UserId), ("@movement", outward ? "SOMAR (+)" : "SUBTRAIR (-)"),
                ("@balance", balance), ("@note", LegacyText.ForInsert(note)), ("@source", movement["Id"]));
        }
    }

    private static decimal Number(string value) => decimal.TryParse(
        value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    private List<NfeRow> Rows(string sql, params (string Name, object? Value)[] parameters) =>
        database.Query(sql, NfeRepository.ReadRow, [Company, .. parameters]);
}
