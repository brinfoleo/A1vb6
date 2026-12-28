using A1.Core.Invoicing;

namespace A1.Core.Tests;

/// <summary>The IBS and CBS percentages of the company register.</summary>
public class IbsCbsRatesTests
{
    private static NfeRow Company(string state, string city, string cbs) => new(new Dictionary<string, string?>
    {
        [IbsCbsRates.StateColumn] = state,
        [IbsCbsRates.CityColumn] = city,
        [IbsCbsRates.CbsColumn] = cbs,
    });

    [Fact]
    public void ACompanyWithoutRatesKeepsThoseOf2026() =>
        Assert.Equal(new IbsCbsRates(0.10m, 0m, 0.90m), IbsCbsRates.From(new NfeRow(new Dictionary<string, string?>())));

    [Theory]
    [InlineData("0,05", "0.05", "10,4")]
    [InlineData("0.05", "0,05", "10.4")]
    public void RegisteredRatesAreReadWithEitherSeparator(string state, string city, string cbs) =>
        Assert.Equal(new IbsCbsRates(0.05m, 0.05m, 10.4m), IbsCbsRates.From(Company(state, city, cbs)));

    [Fact]
    public void ARegisteredZeroIsNotReplaced() =>
        Assert.Equal(new IbsCbsRates(0m, 0m, 0m), IbsCbsRates.From(Company("0", "0,00", "0")));

    [Fact]
    public void AmountsFollowTheRates() => Assert.Equal(
        new IbsCbsAmounts(1000m, 0.50m, 0.50m, 104m),
        IbsCbs.Calculate(1000m, 0m, 0m, 0m, new IbsCbsRates(0.05m, 0.05m, 10.4m)));
}
