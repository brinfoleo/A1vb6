using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Sales;
using A1.Core.Stock;
using MySqlConnector;

namespace A1.Data;

public sealed class SalesDeskRepository(Database database, Session session) : ISalesDeskRepository
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private (string, object?) Company => ("@company", session.CompanyId);

    public IReadOnlyList<LookupItem> Sellers() => database.Query(
        "SELECT Id, xNome FROM rhfuncionariocadastro WHERE Id_Empresa = @company ORDER BY xNome",
        r => new LookupItem(r.Number("Id"), $"{r.Number("Id"):000} - {r.Text("xNome")}"), Company);

    public IReadOnlyList<string[]> Customers(int sellerId, string name)
    {
        var (match, words) = Words("c.xNome", name);
        const string titles =
            "(SELECT COUNT(*) FROM financeirocontasprcadastro t WHERE t.Id_Empresa = @company AND t.idSacado = c.Id " +
            "AND t.Tabela = 'Clientes' AND t.Vencimento";
        return database.Query(
            "SELECT c.Id, c.xNome, c.Doc, c.Fone, " +
            "(SELECT CAST(MAX(n.ide_dEmi) AS CHAR) FROM faturamentonfe n WHERE n.Id_Empresa = @company " +
            "AND n.dest_idDest = c.Id) AS LastBuy, " +
            $"{titles} <= @today AND t.DataQuitacao IS NULL) AS Overdue, {titles} > @today) AS Upcoming " +
            $"FROM clientes c WHERE c.Id_Empresa = @company AND c.Vendedor = @seller{match} ORDER BY c.Id LIMIT 50",
            r => new[]
            {
                r.Text("Id"), r.Text("xNome"), r.Text("Doc"), r.Text("Fone"), "",
                r.Text("LastBuy") == "" ? "00/00/0000" : Day(r.Text("LastBuy")), r.Text("Overdue"), r.Text("Upcoming"),
            },
            [Company, ("@seller", sellerId), ("@today", Iso(DateOnly.FromDateTime(DateTime.Today))), .. words]);
    }

    public IReadOnlyList<string[]> PreSales(int customerId, int year)
    {
        const string invoice =
            " FROM faturamentonfe n WHERE n.Id_Empresa = @company AND n.ger_idPV = p.Id " +
            "ORDER BY CAST(n.ide_nNF AS UNSIGNED) DESC LIMIT 1)";
        return database.Query(
            "SELECT p.Id, CAST(p.Emissao AS CHAR) AS Emissao, p.vlTotalPV, p.Validade, " +
            $"(SELECT n.ide_nNF{invoice} AS Invoice, (SELECT n.IdNFe{invoice} AS InvoiceKey " +
            "FROM faturamentopv p WHERE p.Id_Empresa = @company AND p.idCliente = @customer " +
            "AND p.Emissao BETWEEN @from AND @to ORDER BY p.Id LIMIT 200",
            r => new[]
            {
                r.Text("Id"), Day(r.Text("Emissao")), r.Text("vlTotalPV") == "" ? "" : Money(r.Text("vlTotalPV")),
                r.Text("Validade"),
                r.Text("InvoiceKey") == "" ? "" : $"{r.Text("Invoice")} [{r.Text("InvoiceKey")}]",
            },
            Company, ("@customer", customerId), ("@from", $"{year:0000}-01-01"), ("@to", $"{year:0000}-12-31"));
    }

    private const string Owed =
        "SELECT t.Id, t.Nome, t.NumDuplicata, CAST(t.Vencimento AS CHAR) AS Vencimento, t.vlDuplicata, t.Multa, " +
        "t.Juros, t.Acrescimo, t.Abatimento, t.Deducoes FROM financeirocontasprcadastro t " +
        "WHERE t.Id_Empresa = @company AND t.DataQuitacao IS NULL AND t.Vencimento <= @until";

    public IReadOnlyList<OwedTitle> OwedByCustomer(int customerId, DateOnly until) => database.Query(
        $"{Owed} AND t.idSacado = @customer AND t.Tabela = 'Clientes' ORDER BY t.Vencimento",
        Title, Company, ("@until", Iso(until)), ("@customer", customerId));

    public IReadOnlyList<OwedTitle> OwedToSeller(int sellerId, DateOnly until) => database.Query(
        $"{Owed} AND t.ContaPR = 'R' AND t.idSacado IN " +
        "(SELECT c.Id FROM clientes c WHERE c.Id_Empresa = @company AND c.Vendedor = @seller) " +
        "ORDER BY t.Nome, t.Vencimento",
        Title, Company, ("@until", Iso(until)), ("@seller", sellerId));

    private static OwedTitle Title(MySqlDataReader r) => new(
        r.Number("Id"), r.Text("Nome"), r.Text("NumDuplicata"),
        DateOnly.FromDateTime(DateTime.Parse(r.Text("Vencimento"), CultureInfo.InvariantCulture)),
        Number(r.Text("vlDuplicata")), r.Text("Multa"), r.Text("Juros"), Number(r.Text("Acrescimo")),
        Number(r.Text("Abatimento")), Number(r.Text("Deducoes")));

    public IReadOnlyList<string[]> Contacts(int customerId) => database.Query(
        "SELECT Id, CAST(DtHr AS CHAR) AS DtHr, Descricao FROM comercialgerenciadorclientes " +
        "WHERE Id_Empresa = @company AND idCliente = @customer ORDER BY Id LIMIT 50",
        r => new[] { r.Text("Id"), r.Text("DtHr"), r.Text("Descricao") }, Company, ("@customer", customerId));

    public void SaveContact(int id, int customerId, string text)
    {
        var now = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);
        database.Execute(
            id == 0
                ? "INSERT INTO comercialgerenciadorclientes (DtHr, Id_Empresa, UsuID, idCliente, DtHrReg, descricao) " +
                  "VALUES (@now, @company, @user, @customer, @now, @text)"
                : "UPDATE comercialgerenciadorclientes SET DtHr = @now, UsuID = @user, idCliente = @customer, " +
                  "DtHrReg = @now, descricao = @text WHERE Id_Empresa = @company AND Id = @id",
            Company, ("@id", id), ("@now", now), ("@user", session.UserId), ("@customer", customerId),
            ("@text", id == 0 ? LegacyText.ForInsert(text.Trim()) : LegacyText.ForUpdate(text.Trim())));
    }

    public void DeleteContact(int id) => database.Execute(
        "DELETE FROM comercialgerenciadorclientes WHERE Id_Empresa = @company AND Id = @id", Company, ("@id", id));

    public IReadOnlyList<string[]> Invoices(int sellerId, string customerName)
    {
        var (match, words) = Words("dest_xNome", customerName);
        return database.Query(
            "SELECT Id, dest_xNome, CAST(ide_dEmi AS CHAR) AS ide_dEmi, ide_nNF, IdNFe, ger_IdPV FROM faturamentonfe " +
            $"WHERE Id_Empresa = @company AND ger_Vendedor = @seller{match} " +
            "ORDER BY CAST(ide_nNF AS UNSIGNED) DESC LIMIT 200",
            r => new[]
            {
                r.Text("Id"), r.Text("dest_xNome"), Day(r.Text("ide_dEmi")), r.Text("ide_nNF"), r.Text("IdNFe"),
                r.Text("ger_IdPV") == "" ? "0" : r.Text("ger_IdPV"),
            },
            [Company, ("@seller", sellerId), .. words]);
    }

    public IReadOnlyList<string[]> InvoiceItems(string accessKey) => database.Query(
        "SELECT * FROM faturamentonfeitens WHERE Id_Empresa = @company AND IdNFe = @key ORDER BY Id LIMIT 50",
        r => new[]
        {
            r.Text("Id"), r.Text("det_cProd"), r.Text("det_xProd"), r.Text("det_NCM"),
            r.Text("ICMS_origem") + r.Text("ICMS_CST"), r.Text("det_CFOP"), r.Text("det_uCom"),
            Money(r.Text("det_qCom")), Money(r.Text("det_vUnCom")), Money(r.Text("det_vProd")), Money(r.Text("ICMS_vBC")),
            Money(r.Text("ICMS_vICMS")), Money(r.Text("IPI_vIPI")), r.Text("ICMS_pICMS"), r.Text("IPI_pIPI"),
        },
        Company, ("@key", accessKey));

    public IReadOnlyList<string[]> InvoicedProducts(int sellerId, string words)
    {
        var (match, parameters) = Words("i.det_xProd", words);
        return database.Query(
            "SELECT n.IdNFe, CAST(n.ide_dEmi AS CHAR) AS ide_dEmi, n.ide_nNF, n.dest_xNome, i.det_xProd " +
            "FROM faturamentonfe n JOIN clientes c ON c.Id = n.dest_idDest " +
            "JOIN faturamentonfeitens i ON i.IdNFe = n.IdNFe AND i.Id_Empresa = n.Id_Empresa " +
            $"WHERE n.Id_Empresa = @company AND c.Vendedor = @seller{match} " +
            "ORDER BY CAST(n.ide_nNF AS UNSIGNED) LIMIT 50",
            r => new[]
            {
                r.Text("IdNFe"), Day(r.Text("ide_dEmi")), r.Text("ide_nNF"), r.Text("dest_xNome"), r.Text("det_xProd"),
            },
            [Company, ("@seller", sellerId), .. parameters]);
    }

    // Every word typed must appear, in any order.
    private static (string Sql, (string, object?)[] Parameters) Words(string column, string text)
    {
        var words = text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return (
            string.Concat(words.Select((_, i) => $" AND {column} LIKE @word{i}")),
            [.. words.Select((w, i) => ($"@word{i}", (object?)$"%{w}%"))]);
    }

    private static decimal Number(string value) => ProductRules.Number(value);

    private static string Money(string value) => Number(value).ToString("#,##0.00", Brazil);

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    private static string Day(string stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            : stored;
}
