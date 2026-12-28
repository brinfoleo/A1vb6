using A1.Core.Invoicing;
using A1.Core.Sales;

namespace A1.Core.Tests;

/// <summary>IBS and CBS foreseen on a pre-sale, with the base the invoice will use.</summary>
public class PreSaleTaxReformTests
{
    private static readonly NfeRow Company = new(new Dictionary<string, string?>
    {
        ["PISAliquota"] = "0,65",
        ["COFINSAliquota"] = "3.00",
    });

    private static readonly PreSaleItem Item = new() { Subtotal = 6000m, IpiValue = 300m, IcmsRate = 18m, Cst = "00" };

    [Fact]
    public void TheBaseLeavesOutIcmsPisAndCofins() => Assert.Equal(
        new IbsCbsAmounts(4701m, 4.70m, 0m, 42.31m),
        PreSaleRules.TaxReform(Item, MaterialUse.Industrialisation, Company));

    [Fact]
    public void ForConsumptionIcmsAlsoFallsOnTheIpi() => Assert.Equal(
        4647m, PreSaleRules.TaxReform(Item, MaterialUse.Consumption, Company).Base);

    [Theory]
    [InlineData("60")]
    [InlineData("41")]
    [InlineData("101")]
    public void WithoutOwnIcmsNothingIsLeftOutForIt(string cst) => Assert.Equal(
        5781m, PreSaleRules.TaxReform(Item with { Cst = cst }, null, Company).Base);
}
