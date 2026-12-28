using A1.Core.Finance;

namespace A1.Core.Tests;

public class LedgerTests
{
    [Fact]
    public void Entries_are_grouped_by_day_document_type_and_side()
    {
        var grouped = LedgerRules.Group(
            [
                new("05/01/2027", "1", "A", true, "10.00", "10.00", 1, 2),
                new("05/01/2027", "2", "B", true, "5.50", "15.50", 2, 2),
                new("05/01/2027", "3", "C", false, "4.00", "11.50", 3, 2),
            ],
            new Dictionary<int, string> { [2] = "BOLETO" });

        Assert.Equal(
            [
                new LedgerEntry("05/01/2027", "", "BOLETO", true, "15.50", "", 1, 2),
                new LedgerEntry("05/01/2027", "", "BOLETO", false, "4.00", "", 3, 2),
            ],
            grouped);
    }

    [Fact]
    public void Balances_run_from_nothing()
    {
        Assert.Equal([10m, 6m, 7.5m], LedgerRules.Balances([(true, 10m), (false, 4m), (true, 1.5m)]));
    }
}
