using A1.Core.Invoicing;

namespace A1.Core.Tests;

public class NfeXmlTests
{
    private static NfeRow Row(params (string Column, string Value)[] cells) =>
        new(cells.ToDictionary(c => c.Column, c => (string?)c.Value, StringComparer.OrdinalIgnoreCase));

    private static NfeDocument Document() => new(
        Row(("Versao", "4.00"), ("idNFe", new string('1', 44)), ("ide_nNF", "000000012"), ("ide_dEmi", "2027-01-05"),
            ("ide_hEmi", "9:05:00"), ("ide_tpAmb", "1"), ("emit_CNPJ", "11222333000181"), ("emit_CRT", "3"),
            ("dest_Pessoa", "FISICA"), ("dest_CNPJ", "12345678901"), ("total_vNF", "100.00"), ("impfatura", "1"),
            ("transp_PesoB", "9,2")),
        [Row(("det_cProd", "7"), ("det_vProd", "100.00"), ("det_vDesc", "0.00"), ("det_cest", "1234567"),
            ("ICMS_Origem", "0"), ("ICMS_CST", "00"), ("ICMS_vBC", "100.00"), ("ICMS_pICMS", "20.00"),
            ("IBSCBS_CST", "000"), ("IBSCBS_pCBS", "10.40"), ("IBSCBS_vCBS", "10.40"))],
        [Row(("cobr_TpDoc", "2"), ("cobr_nDup", "1"), ("cobr_dVenc", "2027-02-01"), ("cobr_vDup", "100.00"))],
        new NfeSettings("-03:00", "", "", ""),
        new Dictionary<string, string> { ["2"] = "15 - Boleto" });

    [Fact]
    public void The_xml_carries_the_stored_invoice()
    {
        var xml = NfeXml.Build(Document()).ToString();

        Assert.Contains("<nNF>12</nNF>", xml);
        Assert.Contains("<dhEmi>2027-01-05T09:05:00-03:00</dhEmi>", xml);
        Assert.Contains("<CPF>12345678901</CPF>", xml);
        Assert.Contains("<CEST>1234567</CEST>", xml);
        Assert.Contains("<ICMS00>", xml);
        Assert.Contains("<tPag>15</tPag>", xml);
        // A comma typed by the user is a decimal separator, and a zero discount is left out.
        Assert.Contains("<pesoB>9.200</pesoB>", xml);
        Assert.DoesNotContain("<vDesc>0.00</vDesc></prod>", xml);
    }

    [Fact]
    public void The_danfe_reads_it_without_fiscal_value()
    {
        var danfe = Danfe.FromStored(Document());

        Assert.Equal("SEM VALOR FISCAL", danfe.Warning);
        Assert.Equal("100,00", danfe.NoteTotals[^1].Value);
        Assert.Equal("9,2", danfe.Transport.GrossWeight);
        Assert.Equal("001", danfe.Instalments[0].Number);
        Assert.Contains(("CBS", "10,40%"), danfe.Items[0].Rates);
    }
}
