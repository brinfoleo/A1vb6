using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Core.Reports;

namespace A1.Data;

public sealed class ReportRepository(Database database, Session session) : IReportRepository
{
    private const int Limit = 5000;
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private (string, object?) Company => ("@company", session.CompanyId);

    public Report Customers(string namePrefix, int seller = 0, string state = "")
    {
        var rows = Query(
            "SELECT * FROM clientes WHERE Id_Empresa = @company AND xNome LIKE @name" +
            (seller == 0 ? "" : " AND Vendedor = @seller") + (state == "" ? "" : " AND UF = @state") + " ORDER BY xNome",
            ("@name", namePrefix.Trim() + "%"), ("@seller", seller), ("@state", state));
        return new Report(
            [new("ID", 50), new("Nome", 250), new("CNPJ/CPF", 110), new("Município", 120), new("UF", 30), new("Telefone", 100), new("E-mail", 160)],
            [.. rows.Select(r => new[] { r["Id"], r["xNome"], r["Doc"], r["xMun"], r["UF"], r["Fone"], r["eMail"] })],
            [$"{rows.Count} cliente(s)"]);
    }

    public Report PreSales(
        DateOnly from, DateOnly to, string customer, InvoiceLink link = InvoiceLink.Any, int firstNumber = 0, int lastNumber = 0)
    {
        const string invoice =
            "FROM faturamentonfe n WHERE n.Id_Empresa = p.Id_Empresa AND n.ger_idPV = p.Id";
        var numbered = firstNumber > 0 || lastNumber > 0;
        var rows = Query(
            $"SELECT p.*, (SELECT MAX(CAST(n.ide_nNF AS UNSIGNED)) {invoice}) AS NF FROM faturamentopv p " +
            "WHERE p.Id_Empresa = @company AND IFNULL(p.Cliente,'') LIKE @name AND " +
            (numbered ? "p.Id BETWEEN @first AND @last" : "p.Emissao BETWEEN @from AND @to") +
            link switch
            {
                InvoiceLink.Invoiced => $" AND EXISTS (SELECT 1 {invoice})",
                InvoiceLink.NotInvoiced => $" AND NOT EXISTS (SELECT 1 {invoice})",
                _ => "",
            } +
            " ORDER BY p.Emissao, p.Id",
            ("@from", Iso(from)), ("@to", Iso(to)), ("@name", "%" + customer.Trim() + "%"),
            ("@first", firstNumber), ("@last", lastNumber == 0 ? int.MaxValue : lastNumber));
        return new Report(
            [new("PV", 60), new("Emissão", 75), new("Cliente", 300), new("NF", 60), new("Itens", 40), new("Mercadoria", 100, true), new("Total", 100, true)],
            [.. rows.Select(r => new[] { r["Id"], Day(r["Emissao"]), r["Cliente"], r["NF"], r["Itens"], Money(r["VlMercadoria"]), Money(r["VlTotalPV"]) })],
            [$"{rows.Count} pré-venda(s)    Total: R$ {Sum(rows, "VlTotalPV")}"]);
    }

    public Report Invoices(DateOnly from, DateOnly to, string recipient)
    {
        var rows = Query(
            "SELECT ide_nNF, ide_Serie, ide_dEmi, dest_xNome, ide_natOp, total_vProd, total_vICMS, total_vNF, " +
            "canc_nProt, canc_xJust, inut_xJust FROM faturamentonfe WHERE Id_Empresa = @company " +
            "AND ide_dEmi BETWEEN @from AND @to AND IFNULL(dest_xNome,'') LIKE @name ORDER BY ide_dEmi, ide_nNF",
            ("@from", Iso(from)), ("@to", Iso(to)), ("@name", "%" + recipient.Trim() + "%"));
        static string Status(NfeRow r) =>
            r["inut_xJust"] != "" ? "Inutilizada" : r["canc_nProt"] != "" || r["canc_xJust"] != "" ? "Cancelada" : "";
        var valid = rows.Where(r => Status(r) == "").ToList();
        return new Report(
            [new("NF", 70), new("Série", 35), new("Emissão", 75), new("Destinatário", 260), new("Operação", 90),
                new("Produtos", 85, true), new("ICMS", 75, true), new("Total", 90, true), new("Situação", 70)],
            [.. rows.Select(r => new[]
            {
                r["ide_nNF"], r["ide_Serie"], Day(r["ide_dEmi"]), r["dest_xNome"], r["ide_natOp"], Money(r["total_vProd"]),
                Money(r["total_vICMS"]), Money(r["total_vNF"]), Status(r),
            })],
            [$"{valid.Count} nota(s) válida(s)    Produtos: R$ {Sum(valid, "total_vProd")}    " +
                $"ICMS: R$ {Sum(valid, "total_vICMS")}    Total: R$ {Sum(valid, "total_vNF")}"]);
    }

    public Report IncomeStatement(DateOnly from, DateOnly to)
    {
        var chart = Query("SELECT * FROM financeiroplanocontas WHERE Id_Empresa = @company")
            .Select(r => (Code: r["Codigo"], Description: r["Descricao"], Total: r["totalizador"] == "1"));
        var values = database.Query(
                "SELECT planoContasCodigo, SUM(VlDuplicata) AS total FROM financeirocontasprcadastro " +
                "WHERE Id_Empresa = @company AND Vencimento BETWEEN @from AND @to GROUP BY planoContasCodigo",
                NfeRepository.ReadRow, Company, ("@from", Iso(from)), ("@to", Iso(to)))
            .GroupBy(r => r["planoContasCodigo"].Trim())
            .ToDictionary(g => g.Key, g => g.Sum(r => Number(r["total"])));
        var lines = IncomeRules.Lines(chart, values);
        return new Report(
            [new("Código", 80), new("Descrição", 400), new("Valor", 120, true), new("%", 70, true)],
            [.. lines.Select(l => new[] { l.Code, l.Description, l.Value.ToString("#,##0.00", Brazil), l.Share.ToString("0.##", Brazil) + "%" })],
            [$"Sem plano de contas: R$ {values.GetValueOrDefault("").ToString("#,##0.00", Brazil)}"]);
    }

    private List<NfeRow> Query(string sql, params (string Name, object? Value)[] parameters) =>
        database.Query($"{sql} LIMIT {Limit}", NfeRepository.ReadRow, [Company, .. parameters]);

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    private static string Day(string value) => DateOnly.TryParse(value, CultureInfo.InvariantCulture, out var day)
        ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : "";

    private static decimal Number(string value) => decimal.TryParse(
        value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    private static string Money(string value) => Number(value).ToString("#,##0.00", Brazil);

    private static string Sum(IEnumerable<NfeRow> rows, string column) =>
        rows.Sum(r => Number(r[column])).ToString("#,##0.00", Brazil);
}
