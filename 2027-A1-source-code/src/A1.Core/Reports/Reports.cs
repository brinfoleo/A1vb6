namespace A1.Core.Reports;

public sealed record ReportColumn(string Title, int Width, bool Money = false);

public sealed record Report(
    IReadOnlyList<ReportColumn> Columns, IReadOnlyList<string[]> Rows, IReadOnlyList<string> Totals);

public interface IReportRepository
{
    Report Customers(string namePrefix);

    Report PreSales(DateOnly from, DateOnly to, string customer);

    Report Invoices(DateOnly from, DateOnly to, string recipient);

    /// <summary>
    /// The income statement of VB6 formFinanceiroDRE: titles due in the period by chart of accounts code.
    /// </summary>
    Report IncomeStatement(DateOnly from, DateOnly to);
}

public static class IncomeRules
{
    /// <summary>
    /// A totalling account adds up itself and everything under it; the others show their own value and their
    /// share of the last total above them.
    /// </summary>
    public static IReadOnlyList<(string Code, string Description, bool Total, decimal Value, decimal Share)> Lines(
        IEnumerable<(string Code, string Description, bool Total)> chart, IReadOnlyDictionary<string, decimal> byCode)
    {
        var lines = new List<(string, string, bool, decimal, decimal)>();
        var group = 0M;
        foreach (var account in chart.OrderBy(a => a.Code, StringComparer.Ordinal))
        {
            var value = account.Total
                ? byCode.Where(v => v.Key == account.Code || v.Key.StartsWith(account.Code + ".", StringComparison.Ordinal))
                    .Sum(v => v.Value)
                : byCode.GetValueOrDefault(account.Code);
            if (account.Total)
            {
                group = value;
            }

            var share = account.Total ? (value > 0 ? 100 : 0)
                : group == 0 ? 0 : Math.Round(value * 100 / group, 2, MidpointRounding.AwayFromZero);
            lines.Add((account.Code, account.Description, account.Total, value, share));
        }

        return lines;
    }
}
