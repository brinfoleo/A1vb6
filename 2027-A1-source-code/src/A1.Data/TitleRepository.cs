using System.Globalization;
using A1.Core.Common;
using A1.Core.Stock;
using A1.Core.Customers;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Core.Sales;

namespace A1.Data;

/// <summary>Payable and receivable titles and the account ledger they are settled into.</summary>
public sealed class TitleRepository(Database database, Session session) : ITitleRepository
{
    private const string Titles = "financeirocontasprcadastro";

    private (string, object?) Company => ("@company", session.CompanyId);

    private static string Now => DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);

    public IReadOnlyList<NfeRow> Search(TitleFilter filter, int limit)
    {
        var column = filter.Date switch
        {
            TitleDate.Issue => "Emissao",
            TitleDate.Settlement => "DataQuitacao",
            _ => "Vencimento",
        };
        var conditions = new List<string> { "Id_Empresa = @company" };
        var parameters = new List<(string, object?)> { Company };
        void Where(string condition, string name, object value)
        {
            conditions.Add(condition);
            parameters.Add((name, value));
        }

        if (filter.From is { } from)
        {
            Where($"{column} >= @from", "@from", Iso(from));
        }

        if (filter.To is { } to)
        {
            Where($"{column} <= @to", "@to", Iso(to));
        }

        if (filter.Kind != "")
        {
            Where("ContaPR = @kind", "@kind", filter.Kind);
        }

        if (filter.Settled is { } settled)
        {
            conditions.Add(settled ? "DataQuitacao IS NOT NULL" : "DataQuitacao IS NULL");
        }

        if (filter.Name.Trim() != "")
        {
            Where("Nome LIKE @name", "@name", "%" + filter.Name.Trim() + "%");
        }

        if (filter.Document.Trim() != "")
        {
            Where("(NumDuplicata LIKE @document OR NumFatura LIKE @document)", "@document",
                "%" + filter.Document.Trim() + "%");
        }

        if (filter.Fixed != "")
        {
            Where("FixoVariavel = @fixed", "@fixed", filter.Fixed);
        }

        void AnyOf(string prefix, string column, IEnumerable<object> values, string operation = "=")
        {
            var alternatives = values.Select((value, i) =>
            {
                parameters.Add(($"@{prefix}{i}", value));
                return $"{column} {operation} @{prefix}{i}";
            }).ToList();
            if (alternatives.Count > 0)
            {
                conditions.Add($"({string.Join(" OR ", alternatives)})");
            }
        }

        AnyOf("type", "TpDocumento", filter.DocumentTypes.Cast<object>());
        AnyOf("centre", "CentroCusto", filter.CostCentres.Cast<object>());
        AnyOf("chart", "PlanoContasCodigo", filter.ChartCodes.Select(c => (object)(c + "%")), "LIKE");
        AnyOf("party", "Nome", filter.Names);
        if (filter.ValueFrom is { } least)
        {
            Where("CAST(VlDuplicata AS DECIMAL(15,2)) >= @least", "@least", least);
        }

        if (filter.ValueTo is { } most)
        {
            Where("CAST(VlDuplicata AS DECIMAL(15,2)) <= @most", "@most", most);
        }

        if (filter.BankNumber.Trim() != "")
        {
            Where("NossoNumero LIKE @bank", "@bank", "%" + filter.BankNumber.Trim() + "%");
        }

        return database.Query(
            $"SELECT * FROM {Titles} WHERE {string.Join(" AND ", conditions)} ORDER BY {column}, Id LIMIT {limit}",
            NfeRepository.ReadRow, [.. parameters]);
    }

    public IReadOnlyList<string> Names(string text, bool anywhere) => database.Query(
        $"SELECT DISTINCT Nome FROM {Titles} WHERE Id_Empresa = @company AND Nome LIKE @text ORDER BY Nome",
        r => Convert.ToString(r.GetValue(0)) ?? "",
        Company, ("@text", (anywhere ? "%" : "") + text.Trim() + "%"));

    public NfeRow? Find(int id) => database.Query(
        $"SELECT * FROM {Titles} WHERE Id_Empresa = @company AND Id = @id",
        NfeRepository.ReadRow, Company, ("@id", id)).FirstOrDefault();

    public TitleLists Lists() => new(
        Items("SELECT Id, CONCAT(IFNULL(Banco,''), ' Ag ', IFNULL(Agencia,''), ' C/C ', IFNULL(Conta,'')) " +
              "FROM financeiroconta WHERE Id_Empresa = @company ORDER BY Id"),
        Items("SELECT Id, Descricao FROM financeirocentrocustos WHERE Id_Empresa = @company ORDER BY Descricao"),
        Items("SELECT Id, Descricao FROM financeirotipodocumento WHERE Id_Empresa = @company ORDER BY Descricao"),
        Items("SELECT Id, CONCAT(IFNULL(Descricao,''), ' (', IFNULL(Codigo,''), ')') " +
              "FROM financeiroplanocontas WHERE Id_Empresa = @company ORDER BY Codigo"),
        Items("SELECT Id, Nome FROM financeirobancocadastro WHERE Id_Empresa = @company ORDER BY Id"));

    public IReadOnlyList<LookupItem> Parties(string table, string namePrefix)
    {
        var (name, column) = Party(table);
        return name == ""
            ? []
            : database.Query(
                $"SELECT Id, {column} FROM {name} WHERE Id_Empresa = @company AND {column} LIKE @prefix " +
                $"ORDER BY {column} LIMIT 200",
                r => new LookupItem(Convert.ToInt32(r.GetValue(0)), Convert.ToString(r.GetValue(1)) ?? ""),
                Company, ("@prefix", namePrefix + "%"));
    }

    public string PartyTaxId(string table, int id)
    {
        var (name, _) = Party(table);
        if (name == "")
        {
            return "";
        }

        var row = database.Query(
            $"SELECT * FROM {name} WHERE Id_Empresa = @company AND Id = @id",
            NfeRepository.ReadRow, Company, ("@id", id)).FirstOrDefault();
        return row is null ? "" : row[name == "clientes" || name == "fornecedores" ? "doc" : name == "rhfuncionariocadastro" ? "CPF" : "CNPJ"];
    }

    public int Save(TitleData t)
    {
        if (TitleRules.Problem(t) is { } problem)
        {
            throw new IssueException(problem);
        }

        return database.InTransaction("Save title", transaction =>
        {
            var before = t.Id == 0
                ? null
                : transaction.Query(
                    $"SELECT * FROM {Titles} WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
                    NfeRepository.ReadRow, Company, ("@id", t.Id)).FirstOrDefault()
                    ?? throw new IssueException("Título não encontrado.");
            Func<string, string> format = t.Id == 0 ? LegacyText.ForInsert : LegacyText.ForUpdate;
            object? Text(string value) => value.Trim() == "" ? null : format(value.Trim());
            string Amount(decimal value) => PreSaleRules.Stored(value, 2);

            (string Column, object? Value)[] values =
            [
                ("ContaPR", t.Payable ? "P" : "R"), ("Emissao", Iso(t.Issued)), ("NumFatura", Text(t.InvoiceNumber)),
                ("VlFatura", Amount(t.InvoiceValue)), ("Tabela", Text(t.PartyTable)), ("idSacado", t.PartyId),
                ("Nome", Text(t.PartyName)), ("CNPJ", Text(t.PartyTaxId)), ("Conta", t.AccountId),
                ("CentroCusto", t.CostCentreId), ("TpDocumento", t.DocumentTypeId), ("PlanoContas", t.ChartId),
                ("PlanoContasCodigo", Text(t.ChartCode)), ("LinhaDigitavel", Text(t.DigitableLine)),
                ("NossoNumero", Text(t.BankNumber)), ("Vencimento", Iso(t.Due)), ("NumDuplicata", Text(t.Number)),
                ("VlDuplicata", Amount(t.Value)), ("Multa", Text(t.Fine)), ("Juros", Text(t.Interest)),
                ("DiasProtesto", t.ProtestDays), ("IdBanco", t.BankId), ("Acrescimo", Amount(t.Addition)),
                ("Abatimento", Amount(t.Rebate)), ("Deducoes", Amount(t.Deduction)),
                ("MultaMora", Amount(t.LateCharges)), ("VlCobrado", Amount(t.Charged)), ("Obs", Text(t.Notes)),
                ("DataQuitacao", t.SettledOn is { } on ? Iso(on) : null),
                ("IdContaQuitacao", t.SettledOn is null ? 0 : t.SettlementAccountId),
                ("DtHr", Now), ("UsuID", session.UserId),
            ];

            int id;
            if (t.Id == 0)
            {
                (string Column, object? Value)[] all = [("Id_Empresa", session.CompanyId), .. values];
                id = transaction.Execute(
                    $"INSERT INTO {Titles} ({string.Join(", ", all.Select(v => v.Column))}) " +
                    $"VALUES ({string.Join(", ", all.Select((_, i) => "@p" + i))})",
                    [.. all.Select((v, i) => ("@p" + i, v.Value))]);
            }
            else
            {
                id = t.Id;
                transaction.Execute(
                    $"UPDATE {Titles} SET {string.Join(", ", values.Select((v, i) => $"{v.Column} = @p{i}"))} " +
                    "WHERE Id_Empresa = @company AND Id = @id",
                    [Company, ("@id", id), .. values.Select((v, i) => ("@p" + i, v.Value))]);
            }

            // VB6 reverses the earlier settlement and posts the new one only when something changed.
            var wasSettled = before is not null && before["DataQuitacao"] != "";
            var wasAccount = wasSettled ? Integer(before!["IdContaQuitacao"]) : 0;
            var wasValue = wasSettled ? Number(before!["VlCobrado"]) : 0;
            var changed = wasSettled != (t.SettledOn is not null) ||
                (wasSettled && (wasAccount != t.SettlementAccountId || wasValue != t.Charged ||
                    before!["DataQuitacao"] != Iso(t.SettledOn!.Value) || (before["ContaPR"] == "P") != t.Payable));
            if (changed && wasSettled)
            {
                Entry(transaction, wasAccount, before!["ContaPR"] == "P", DateOnly.FromDateTime(DateTime.Today),
                    before["NumDuplicata"], Integer(before["TpDocumento"]), "ESTORNO " + before["Nome"], wasValue, id);
            }

            if (changed && t.SettledOn is { } settled)
            {
                Entry(transaction, t.SettlementAccountId, !t.Payable, settled, t.Number, t.DocumentTypeId,
                    t.PartyName, t.Charged, id);
            }

            return id;
        });
    }

    public void Delete(int id) => database.InTransaction("Delete title", transaction =>
    {
        var title = transaction.Query(
            $"SELECT DataQuitacao FROM {Titles} WHERE Id_Empresa = @company AND Id = @id",
            NfeRepository.ReadRow, Company, ("@id", id)).FirstOrDefault();
        if (title is not null && title["DataQuitacao"] != "")
        {
            throw new IssueException("Título quitado. Retire a quitação antes de excluir.");
        }

        transaction.Execute($"DELETE FROM {Titles} WHERE Id_Empresa = @company AND Id = @id", Company, ("@id", id));
        return 0;
    });

    public int Settle(IReadOnlyList<int> ids, DateOnly on, int accountId) =>
        database.InTransaction("Settle titles", transaction =>
        {
            var done = 0;
            foreach (var id in ids)
            {
                var title = transaction.Query(
                    $"SELECT * FROM {Titles} WHERE Id_Empresa = @company AND Id = @id AND DataQuitacao IS NULL FOR UPDATE",
                    NfeRepository.ReadRow, Company, ("@id", id)).FirstOrDefault();
                if (title is null)
                {
                    continue;
                }

                var value = Number(title["VlDuplicata"]);
                transaction.Execute(
                    $"UPDATE {Titles} SET DataQuitacao = @on, IdContaQuitacao = @account, " +
                    "DtHr = @now, UsuID = @user WHERE Id_Empresa = @company AND Id = @id",
                    Company, ("@id", id), ("@on", Iso(on)), ("@account", accountId),
                    ("@now", Now), ("@user", session.UserId));
                Entry(transaction, accountId, title["ContaPR"] == "P", on, title["NumDuplicata"],
                    Integer(title["TpDocumento"]), title["Nome"], value, id);
                done++;
            }

            return done;
        });

    public IReadOnlyList<LedgerEntry> Ledger(int accountId, DateOnly from, DateOnly to) => database.Query(
        "SELECT Id, tpDoc, Data, Documento, Descricao, CD, Valor, Saldo FROM financeirocontahistorico " +
        "WHERE Id_Empresa = @company AND IDConta = @account AND Data BETWEEN @from AND @to ORDER BY Data, Id LIMIT 5000",
        r =>
        {
            var row = NfeRepository.ReadRow(r);
            var date = DateOnly.TryParse(row["Data"], CultureInfo.InvariantCulture, out var day)
                ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : "";
            return new LedgerEntry(date, row["Documento"], row["Descricao"], row["CD"] == "C", row["Valor"], row["Saldo"],
                (int)Number(row["Id"]), (int)Number(row["tpDoc"]));
        },
        Company, ("@account", accountId), ("@from", Iso(from)), ("@to", Iso(to)));

    public void Post(int accountId, bool credit, DateOnly date, string document, string description, decimal value)
    {
        if (accountId == 0 || value <= 0)
        {
            throw new IssueException("Informe a conta e um valor maior que zero.");
        }

        database.InTransaction("Account entry", transaction =>
        {
            Entry(transaction, accountId, !credit, date, document, 0, description, value, 0);
            return 0;
        });
    }

    public decimal Balance(int accountId) => Number(database.Query(
        "SELECT Saldo FROM financeiroconta WHERE Id_Empresa = @company AND Id = @id",
        NfeRepository.ReadRow, Company, ("@id", accountId)).FirstOrDefault()?["Saldo"] ?? "0");

    private const string History =
        "SELECT Id, CD, Valor FROM financeirocontahistorico WHERE Id_Empresa = @company AND IDConta = @account " +
        "ORDER BY Data, Id";

    private static (bool Credit, decimal Value) Movement(NfeRow row) => (row["CD"] == "C", Number(row["Valor"]));

    public decimal CalculatedBalance(int accountId) => LedgerRules.Balances(
        database.Query(History, NfeRepository.ReadRow, Company, ("@account", accountId)).Select(Movement))
        .LastOrDefault();

    public void RecalculateBalance(int accountId) => database.InTransaction("Account balance", transaction =>
    {
        var rows = transaction.Query(History + " FOR UPDATE", NfeRepository.ReadRow, Company, ("@account", accountId))
            .ToList();
        var balances = LedgerRules.Balances(rows.Select(Movement));
        for (var i = 0; i < rows.Count; i++)
        {
            transaction.Execute(
                "UPDATE financeirocontahistorico SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
                Company, ("@balance", PreSaleRules.Stored(balances[i], 2)), ("@id", rows[i]["Id"]));
        }

        transaction.Execute(
            "UPDATE financeiroconta SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
            Company, ("@balance", PreSaleRules.Stored(balances.LastOrDefault(), 2)), ("@id", accountId));
        return 0;
    });

    // VB6 MovimentarConta: a history line with the new balance, then the balance on the account.
    private void Entry(
        Database.Transaction transaction, int accountId, bool debit, DateOnly date, string document, int documentType,
        string description, decimal value, int titleId)
    {
        var account = transaction.Query(
            "SELECT Saldo FROM financeiroconta WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
            NfeRepository.ReadRow, Company, ("@id", accountId)).FirstOrDefault()
            ?? throw new IssueException("Erro ao localizar conta.");
        var balance = PreSaleRules.Stored(Number(account["Saldo"]) + (debit ? -value : value), 2);
        var text = LegacyText.ForInsert(description);
        transaction.Execute(
            "INSERT INTO financeirocontahistorico (DtHr, Id_Empresa, UsuID, IDConta, IdRegDoc, Data, Documento, " +
            "tpDoc, Descricao, CD, Valor, Saldo) VALUES (@now, @company, @user, @account, @title, @date, @document, " +
            "@type, @description, @cd, @value, @balance)",
            Company, ("@now", Now), ("@user", session.UserId), ("@account", accountId), ("@title", titleId),
            ("@date", Iso(date)), ("@document", LegacyText.ForInsert(document)), ("@type", documentType),
            ("@description", text.Length > 250 ? text[..250] : text), ("@cd", debit ? "D" : "C"),
            ("@value", PreSaleRules.Stored(value, 2)), ("@balance", balance));
        transaction.Execute(
            "UPDATE financeiroconta SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
            Company, ("@balance", balance), ("@id", accountId));
    }

    private static (string Table, string Column) Party(string table) => table.Trim().ToUpperInvariant() switch
    {
        "CLIENTES" => ("clientes", "xNome"),
        "FORNECEDORES" => ("fornecedores", "xNome"),
        "TRANSPORTADORAS" => ("transportadoras", "xNome"),
        "RHFUNCIONARIOCADASTRO" or "FUNCIONARIOS" => ("rhfuncionariocadastro", "xNome"),
        _ => ("", ""),
    };

    private IReadOnlyList<LookupItem> Items(string sql) => database.Query(
        sql, r => new LookupItem(
            Convert.ToInt32(r.GetValue(0)),
            $"{Convert.ToInt32(r.GetValue(0)):000} - {(r.IsDBNull(1) ? "" : Convert.ToString(r.GetValue(1)))}"),
        Company);

    private static decimal Number(string value) => ProductRules.Number(value);

    private static int Integer(string value) => int.TryParse(value, out var number) ? number : 0;

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
}
