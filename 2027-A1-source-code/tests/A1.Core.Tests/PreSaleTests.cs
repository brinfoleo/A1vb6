using A1.Core.Sales;

namespace A1.Core.Tests;

public class PreSaleTests
{
    private static readonly PreSaleItem Line = new()
    {
        Quantity = 3, UnitPrice = 10.00m, IpiRate = 10, IcmsRate = 20, FcpRate = 2, Discount = 1,
        SubstitutionValue = 4,
    };

    [Fact]
    public void IndustrialisationTaxesTheSubtotal()
    {
        var amounts = PreSaleRules.Item(Line, MaterialUse.Industrialisation, 2);

        Assert.Equal((30m, 3m, 6m, 0.6m, 36m),
            (amounts.Subtotal, amounts.Ipi, amounts.Icms, amounts.Fcp, amounts.Total));
    }

    [Fact]
    public void ConsumptionAlsoTaxesTheIpiLessTheDiscount() =>
        Assert.Equal(6.40m, PreSaleRules.Item(Line, MaterialUse.Consumption, 2).Icms);

    [Fact]
    public void LinesOutsideTheTotalStillAddTheirSubstitutionTax()
    {
        var counted = Line with { Subtotal = 30, IpiValue = 3 };
        var outside = counted with { CountsInTotal = false };

        var totals = PreSaleRules.Totals([counted, outside], freight: 5, insurance: 2, other: 1, decimals: 2);

        Assert.Equal((30m, 3m, 1m, 8m, 48m),
            (totals.Goods, totals.Ipi, totals.Discount, totals.Substitution, totals.Total));
    }

    [Theory]
    [InlineData(33.333, 33.333, 33.334, 200, "66.67,66.67,66.66")]
    [InlineData(33.333, 33.333, 33.333, 100, "33.34,33.33,33.33")]
    public void RoundingDifferencesAreAbsorbed(double first, double second, double third, int total, string expected)
    {
        List<InstalmentTerm> terms = [new(30, (decimal)first), new(60, (decimal)second), new(90, (decimal)third)];

        var result = PreSaleRules.Instalments(terms, new DateOnly(2026, 1, 1), total, 2);

        Assert.Equal(total, result.Sum(i => i.Value));
        Assert.Equal(expected, string.Join(",", result.Select(i => PreSaleRules.Stored(i.Value, 2))));
        Assert.Equal(new DateOnly(2026, 1, 31), result[0].DueDate);
    }

    [Theory]
    [InlineData("SP", null, "00", 12)]
    [InlineData("RJ", null, "00", 20)]
    [InlineData("SP", 7, "00", 7)]
    [InlineData("SP", 7, "60", 0)]
    public void IcmsRateDependsOnStateNcmAndCst(string customer, int? ncmRate, string cst, int expected) =>
        Assert.Equal(expected, PreSaleRules.IcmsRate(new StateRates(12, 20, 2), customer, "RJ", ncmRate, cst));

    [Theory]
    [InlineData("006 - SOMEONE", 6)]
    [InlineData("0012", 12)]
    [InlineData("SOMEONE", null)]
    public void EmployeeCodeIsTheLeadingDigits(string text, int? expected) =>
        Assert.Equal(expected, PreSaleRules.EmployeeCode(text));

    private static Dictionary<string, string> Employee(string signature) =>
        new() { ["xNome"] = "FULL NAME", ["Assinatura"] = signature, ["Cargo"] = "001 - SELLER" };

    [Fact]
    public void SellerSignsEvenWhenRegisteredInAnotherCompany() =>
        Assert.Equal(("SIGNATURE", "SELLER"),
            PreSaleRules.Seller("0006", (_, anyCompany) => anyCompany ? Employee("SIGNATURE") : null));

    [Fact]
    public void SellerWithoutSignatureSignsWithTheName() =>
        Assert.Equal(("FULL NAME", "SELLER"), PreSaleRules.Seller("6", (_, _) => Employee("")));

    [Theory]
    [InlineData("0006", "")]
    [InlineData("006 - SOMEONE", "")]
    [InlineData("SOMEONE", "SOMEONE")]
    public void UnknownSellerNeverPrintsTheCode(string salesRep, string expected) =>
        Assert.Equal((expected, ""), PreSaleRules.Seller(salesRep, (_, _) => null));
}
