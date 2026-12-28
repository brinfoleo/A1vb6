using A1.Core.Payroll;
using Xunit;

namespace A1.Core.Tests;

public class CommissionTests
{
    [Fact]
    public void Item_commission_is_rounded_to_the_cent() =>
        Assert.Equal(0.13m, CommissionRules.ItemValue(4.50m, 2.857m));

    [Fact]
    public void Invoice_commission_is_the_sum_of_its_items() => Assert.Equal(
        3.50m,
        new CommissionInvoice("key", "1", "", "", 100m,
            [new CommissionItem(1, "", 50m, 3m, 1.50m), new CommissionItem(2, "", 50m, 4m, 2.00m)]).Commission);
}
