using A1.Core.Invoicing;

namespace A1.Core.Tests;

public class NfeTextTests
{
    private static NfeRow Row(params (string, string?)[] values) =>
        new(values.ToDictionary(v => v.Item1, v => v.Item2, StringComparer.OrdinalIgnoreCase));

    private static IReadOnlyList<string> Lines(params (string, string?)[] item) => NfeText.Lines(new NfeDocument(
        Row(("ide_nNF", "000000012"), ("ide_dEmi", "2026-12-01"), ("ide_hEmi", "9:05:00"), ("impfatura", "1"),
            ("ide_indPag", "1"), ("Versao", "4.00"), ("idNFe", "123"), ("emit_CNPJ", "999"), ("total_vFCPUFDest", null)),
        [Row(item)],
        [Row(("cobr_TpDoc", "2"), ("cobr_nDup", "1"), ("cobr_dVenc", "2027-01-01"), ("cobr_vDup", "10.00"))],
        new NfeSettings("-02:00", "", "", ""),
        new Dictionary<string, string> { ["2"] = "15 - Boleto" }));

    [Fact]
    public void WritesTheSegmentsTheVb6RoutineWrites()
    {
        var lines = Lines(("ICMS_Origem", "0"), ("ICMS_CST", "60"), ("ICMS_vBCST", "1.00"), ("ICMS_vICMSST", "2.00"));

        Assert.Equal("A|4.00|NFe123|", lines[1]);
        Assert.StartsWith("B||||||12|2026-12-01T09:05:00-02:00|", lines[2]);
        Assert.Contains("N08|0|60|1.00|2.00|0.00|0.00|0.00|0.00|0.00|0.00|0.00|0.00|", lines);
        Assert.Contains("Y07|001|2027-01-01|10.00|", lines);
        Assert.Contains("YA|1|15||10.00|||||", lines);
        Assert.Equal("Z|||", lines[^1]);
    }

    [Theory]
    [InlineData(null, "H|1||")]
    [InlineData("", "H|1|")]
    [InlineData("LOTE 1", "H|1|LOTE 1|")]
    public void MissingAndEmptyExtraInformationDiffer(string? extra, string expected) =>
        Assert.Contains(expected, Lines(("det_InfAdProd", extra)));

    [Fact]
    public void TaxReformSegmentsKeepSixBarsBetweenRateAndValue()
    {
        var lines = Lines(("IBSCBS_pIBSUF", "0.10"), ("IBSCBS_vIBSUF", "2.70"), ("IBSCBS_pCBS", "0.90"), ("IBSCBS_vCBS", "24.27"));

        Assert.Contains("UB17|0.10||||||2.70|", lines);
        Assert.Contains("UB36|0.00||||||0.00|", lines);
        Assert.Contains("UB55|0.90||||||24.27|", lines);
    }

    [Fact]
    public void AMissingTotalLosesItsBarAsInVb6() =>
        Assert.StartsWith("W02|||0.00||0.000.00", Lines().Single(l => l.StartsWith("W02|")));
}
