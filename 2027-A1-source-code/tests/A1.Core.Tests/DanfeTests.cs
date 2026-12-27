using A1.Core.Common;
using A1.Core.Invoicing;

namespace A1.Core.Tests;

public class DanfeTests
{
    [Fact]
    public void Symbols_of_set_c_have_the_weighted_check_symbol()
    {
        // 105 + 12*1 + 34*2 = 185; 185 mod 103 = 82.
        Assert.Equal([105, 12, 34, 82, 106], Code128.Symbols("1234"));
    }

    [Fact]
    public void Bars_of_an_access_key_have_the_expected_width()
    {
        var widths = Code128.Widths(new string('7', 44));

        // Start, 22 pairs and check symbol of 11 modules each, then the 13 of the stop symbol.
        Assert.Equal(24 * 11 + 13, widths.Sum());
        Assert.Equal(24 * 6 + 7, widths.Count);
    }

    [Fact]
    public void Every_symbol_has_its_own_pattern_of_eleven_modules()
    {
        var patterns = Enumerable.Range(0, 100)
            .Select(n => Code128.Widths(n.ToString("00")).Skip(6).Take(6).ToArray())
            .ToList();

        Assert.All(patterns, p => Assert.Equal(11, p.Sum()));
        // In Code 128 the three bars of a symbol always add up to an even number of modules.
        Assert.All(patterns, p => Assert.Equal(0, (p[0] + p[2] + p[4]) % 2));
        Assert.Equal(100, patterns.Select(p => string.Concat(p)).Distinct().Count());
    }

    [Fact]
    public void Status_query_file_names_the_invoice_and_the_environment()
    {
        var key = new string('3', 44);
        var context = new EventContext(Row(("IdNFe", key)), Row(("Ambiente", "2")), Row());

        var file = NfeEvents.Situation(context);

        Assert.Equal($"{key}-ped-sit.txt", file.Name);
        Assert.Equal(["versao|4.00", "tpAmb|2", "xServ|CONSULTAR", $"chNFe|{key}"], file.Lines);
    }

    private static NfeRow Row(params (string Column, string Value)[] cells) =>
        new(cells.ToDictionary(c => c.Column, c => (string?)c.Value));

    [Theory]
    [InlineData("0", "zero reais")]
    [InlineData("1", "um real")]
    [InlineData("0.01", "um centavo")]
    [InlineData("100", "cem reais")]
    [InlineData("101.50", "cento e um reais e cinquenta centavos")]
    [InlineData("1000", "mil reais")]
    [InlineData("1500", "mil e quinhentos reais")]
    [InlineData("1555.50", "mil quinhentos e cinquenta e cinco reais e cinquenta centavos")]
    [InlineData("2000000", "dois milhões de reais")]
    [InlineData("1002003", "um milhão dois mil e três reais")]
    public void Amounts_are_written_out(string amount, string words) => Assert.Equal(
        words, AmountInWords.Reais(decimal.Parse(amount, System.Globalization.CultureInfo.InvariantCulture)));
}
