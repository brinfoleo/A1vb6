using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Core.Tests;

public class CoreTests
{
    [Theory]
    [InlineData("11144477735", true)]
    [InlineData("11222333000181", true)]
    [InlineData("11144477734", false)]
    [InlineData("11222333000180", false)]
    [InlineData("11111111111", false)]
    [InlineData("123", false)]
    [InlineData("", false)]
    public void TaxIdCheckDigits(string taxId, bool expected) => Assert.Equal(expected, TaxId.IsValid(taxId));

    [Fact]
    public void InsertedTextIsUpperCaseWithoutAccents() =>
        Assert.Equal("JOAO D'AVILA, N.o 1", LegacyText.ForInsert("João d'Ávila; nº 1"));

    [Fact]
    public void UpdatedTextKeepsCaseAndReplacesApostrophes() =>
        Assert.Equal("João d´Ávila", LegacyText.ForUpdate("João d'Ávila"));

    [Theory]
    [InlineData("R$ 1.234,56", 1234.56)]
    [InlineData("1234,5", 1234.5)]
    [InlineData("10.50", 10.5)]
    [InlineData("", 0)]
    [InlineData("9,200", 9.2)]
    [InlineData("9.200", 9.2)]
    [InlineData("1,234.56", 1234.56)]
    [InlineData("1.234.567", 1234567)]
    [InlineData("-3,100", -3.1)]
    public void MoneyIsParsed(string text, double expected)
    {
        Assert.True(MoneyText.TryParse(text, out var value));
        Assert.Equal((decimal)expected, value);
    }

    [Theory]
    [InlineData("abc")]
    [InlineData("1,2,3")]
    [InlineData("12.34,5.6")]
    public void OtherTextIsNotANumber(string text) => Assert.False(MoneyText.TryParse(text, out _));

    [Fact]
    public void MoneyIsFormattedAsStored() => Assert.Equal("-R$ 1.234,50", MoneyText.Format(-1234.5m));

    [Fact]
    public void PermissionFlagsAreReadInOrder() =>
        Assert.Equal(new Permissions(true, false, true, false, true), Permissions.Parse("10101"));
}

public class RegisterValidationTests
{
    [Fact]
    public void CarrierNeedsAValidTaxId()
    {
        var carrier = new Carriers.Carrier { PersonType = "JURIDICA", TaxId = "123", Name = "X" };
        carrier.Address.State = "SP";
        Assert.NotNull(Carriers.CarrierValidator.Validate(carrier));
        carrier.TaxId = "11222333000181";
        Assert.Null(Carriers.CarrierValidator.Validate(carrier));
    }

    [Fact]
    public void SupplierNeedsStateAndCity()
    {
        var supplier = new Suppliers.Supplier();
        Assert.Equal("Selecione uma UF!", Suppliers.SupplierValidator.Validate(supplier));
        supplier.Address.State = "SP";
        Assert.Equal("Selecione um MUNICÍPIO!", Suppliers.SupplierValidator.Validate(supplier));
        supplier.Address.City = "CAMPINAS";
        Assert.Null(Suppliers.SupplierValidator.Validate(supplier));
    }
}

public sealed class ProductRulesTests
{
    [Fact]
    public void PriceAddsIpiOtherCostsAndMarkup()
    {
        var result = A1.Core.Stock.ProductRules.Price(new(100, 10, 0, 5, 20, 0, ManualIpi: false, ManualPrice: false));

        Assert.Equal(10m, result.IpiValue);
        Assert.Equal(138m, result.Price);
    }

    [Fact]
    public void TypedValuesAreKept()
    {
        var result = A1.Core.Stock.ProductRules.Price(new(100, 10, 7, 0, 20, 99, ManualIpi: true, ManualPrice: true));

        Assert.Equal(7m, result.IpiValue);
        Assert.Equal(99m, result.Price);
    }

    [Theory]
    [InlineData("R$ 1.234,56", 1234.56)]
    [InlineData("3,300", 3.3)]
    [InlineData("-.99", -0.99)]
    [InlineData("222.000", 222)]
    [InlineData("", 0)]
    public void ReadsTheStoredNumberFormats(string text, double expected) =>
        Assert.Equal((decimal)expected, A1.Core.Stock.ProductRules.Number(text));

    [Fact]
    public void ReferenceUsesGroupSubgroupAndInches()
    {
        var code = A1.Core.Stock.ProductRules.Reference("TUBO 1/2\" X 2\"", 3, 12, m => m == "1/2" ? 12.7m : 50.8m);

        Assert.Equal("000003000012001270005080", code);
    }
}

public sealed class FileLogTests
{
    [Fact]
    public void WritesContextMessageAndException()
    {
        var folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        var log = new FileLog(folder) { Context = () => "user=1" };

        log.Write("ERROR", "first\nsecond", new InvalidOperationException("boom"));

        var text = File.ReadAllText(log.CurrentFile);
        Assert.Contains("[ERROR] user=1 first second", text);
        Assert.Contains("boom", text);
        Directory.Delete(folder, recursive: true);
    }
}
