using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Core.Reports;

namespace A1.Core.Tests;

public class FinanceTests
{
    [Theory]
    [InlineData("2026-12-25", "2026-12-27", 2)]
    [InlineData("2026-12-26", "2026-12-28", 0)] // due on a Saturday, paid on Monday
    [InlineData("2026-12-27", "2026-12-28", 0)] // due on a Sunday, paid on Monday
    public void LateDaysSkipAWeekendDueDate(string due, string paid, int days) =>
        Assert.Equal(days, TitleRules.Late(100, DateOnly.Parse(due), DateOnly.Parse(paid), "2", "0.1", 0, 0, 0).Days);

    [Fact]
    public void LateTitleAddsFineAndDailyInterest()
    {
        var late = TitleRules.Late(100, new DateOnly(2026, 12, 21), new DateOnly(2026, 12, 24), "2", "0,1", 0, 0, 0);

        Assert.Equal((2m, 0.3m, 102.30m), (late.Fine, late.Interest, late.Total));
    }

    [Theory]
    [InlineData("2025-02-21", 9999)]
    [InlineData("2025-02-22", 1000)]
    public void DueFactorStartsAgainAfter9999(string due, int factor) =>
        Assert.Equal(factor, BoletoRules.DueFactor(DateOnly.Parse(due)));

    [Theory]
    [InlineData("001")]
    [InlineData("237")]
    public void SlipCodesHaveTheStandardLengths(string bank)
    {
        var codes = BoletoRules.Codes(Slip(bank));

        Assert.Equal((44, 47), (codes.Barcode.Length, codes.DigitableLine.Length));
        Assert.StartsWith(bank + "9", codes.Barcode);
        Assert.EndsWith("0000012345", codes.DigitableLine);
    }

    [Fact]
    public void UnsupportedBankIsRefused() =>
        Assert.Throws<IssueException>(() => BoletoRules.Codes(Slip("341")));

    [Theory]
    [InlineData(31, false, "2026-02-01", "2026-02-28")]
    [InlineData(1, true, "2031-03-01", "2031-02-28")] // a Saturday, brought forward into February
    public void RecurringDueDateFitsTheMonth(int day, bool forward, string month, string due) =>
        Assert.Equal(DateOnly.Parse(due), RecurringRules.DueDate(day, forward, DateOnly.Parse(month)));

    [Fact]
    public void RecurringRunsOnlyInItsMonths()
    {
        Assert.True(RecurringRules.RunsIn("/01/03", 3));
        Assert.False(RecurringRules.RunsIn("/01/03", 2));
    }

    [Fact]
    public void TotallingAccountAddsUpWhatIsUnderIt()
    {
        var lines = IncomeRules.Lines(
            [("1", "Total", true), ("1.1", "A", false), ("1.2", "B", false), ("10", "Other", true)],
            new Dictionary<string, decimal> { ["1.1"] = 30, ["1.2"] = 70, ["10"] = 5 });

        Assert.Equal([100m, 30m, 70m, 5m], lines.Select(l => l.Value));
        Assert.Equal([100m, 30m, 70m, 100m], lines.Select(l => l.Share));
    }

    private static BoletoData Slip(string bank) => new(
        1234, bank, "Banco", new BoletoAccount("1234", "5", "123456", "7", "17", "19", "1234567", "1"),
        "Empresa", "11444777000161", new DateOnly(2026, 12, 1), new DateOnly(2026, 12, 31), 123.45m, 0, 0, 0, 0, 0,
        "1/1", "1", "2", "0.1", 0, "", "", "", new BoletoPayer("Cliente", "11444777000161", "", "", "", "", "", ""));
}

public class IbsCbsTests
{
    [Fact]
    public void BaseKeepsTheCentavosAndDeductsTheLinesOwnTaxes() =>
        Assert.Equal(new IbsCbsAmounts(787.65m, 0.79m, 0m, 7.09m), IbsCbs.Calculate(1000m, 180m, 5.75m, 26.60m, IbsCbsRates.Default));

    [Fact]
    public void BaseIsNeverNegative() =>
        Assert.Equal(new IbsCbsAmounts(0m, 0m, 0m, 0m), IbsCbs.Calculate(10m, 8m, 2m, 1m, IbsCbsRates.Default));
}

public class EntryInvoiceTests
{
    private const string Xml = """
        <NFe xmlns="http://www.portalfiscal.inf.br/nfe"><infNFe Id="NFe35991299999999999999550010000999991000000001" versao="4.00">
        <ide><nNF>999991</nNF><serie>1</serie><dhEmi>2026-12-27T10:00:00-03:00</dhEmi></ide>
        <emit><CNPJ>99999999999999</CNPJ><xNome>Fornecedor</xNome></emit>
        <det nItem="1"><prod><cProd>A1</cProd><qCom>2.0000</qCom><vUnCom>3.50</vUnCom></prod>
        <imposto><ICMS><ICMSSN101><orig>0</orig><CSOSN>101</CSOSN></ICMSSN101></ICMS></imposto></det>
        <total><ICMSTot><vNF>7.00</vNF></ICMSTot></total>
        <cobr><dup><nDup>001</nDup><dVenc>2027-01-26</dVenc><vDup>7.00</vDup></dup></cobr></infNFe></NFe>
        """;

    [Fact]
    public void SupplierXmlIsRead()
    {
        var invoice = EntryInvoice.Parse(Xml);

        Assert.Equal("35991299999999999999550010000999991000000001", invoice.AccessKey);
        Assert.Equal(new DateOnly(2026, 12, 27), invoice.Issued);
        Assert.Equal(("99999999999999", "7.00", "0.00"),
            (invoice["emit_CNPJ"], invoice["total_vNF"], invoice["total_vIPI"]));
        var item = Assert.Single(invoice.Items);
        Assert.Equal((2m, 3.5m, "101"), (item.StockQuantity, item.StockUnitValue, item.Columns["ICMS_CSOSN"]));
        Assert.Equal(7m, Assert.Single(invoice.Charges).Value);
    }

    [Theory]
    [InlineData("not xml")]
    [InlineData("<a/>")]
    public void OtherFilesAreRefused(string text) => Assert.Throws<IssueException>(() => EntryInvoice.Parse(text));
}
