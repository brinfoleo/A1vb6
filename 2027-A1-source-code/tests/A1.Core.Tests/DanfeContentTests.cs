using A1.Core.Invoicing;

namespace A1.Core.Tests;

public class DanfeContentTests
{
    private static string Xml(string items, string total = "", string environment = "1") => $"""
        <nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00">
          <NFe><infNFe Id="NFe{new string('1', 44)}" versao="4.00">
            <ide><natOp>VENDA</natOp><serie>1</serie><nNF>15</nNF><dhEmi>2027-01-05T23:30:00-03:00</dhEmi>
              <tpNF>1</tpNF><tpAmb>{environment}</tpAmb></ide>
            <emit><CNPJ>11222333000181</CNPJ><xNome>EMPRESA</xNome><CRT>3</CRT></emit>
            <dest><CPF>12345678901</CPF><xNome>CLIENTE</xNome></dest>
            {items}
            <total><ICMSTot><vBC>100.00</vBC><vFCP>0.00</vFCP><vProd>100.00</vProd><vNF>100.00</vNF></ICMSTot>{total}</total>
            <transp><modFrete>9</modFrete></transp>
          </infNFe></NFe>
          <protNFe><infProt><nProt>123</nProt><dhRecbto>2027-01-05T23:31:00-03:00</dhRecbto><cStat>100</cStat></infProt></protNFe>
        </nfeProc>
        """;

    private static string Item(string taxes) => $"""
        <det nItem="1"><prod><cProd>7</cProd><xProd>PEIXE</xProd><NCM>03021100</NCM><CFOP>5102</CFOP><uCom>KG</uCom>
          <qCom>2.5000</qCom><vUnCom>40.0000000000</vUnCom><vProd>100.00</vProd><uTrib>KG</uTrib></prod>
          <imposto>{taxes}</imposto></det>
        """;

    [Fact]
    public void Header_and_totals_come_from_the_authorised_xml()
    {
        var danfe = Danfe.FromXml(Xml(Item("")));

        Assert.Equal("15", danfe.Number);
        Assert.Equal("05/01/2027", danfe.IssueDate);
        Assert.Equal("11.222.333/0001-81", danfe.Issuer.TaxId);
        Assert.Equal("123.456.789-01", danfe.Recipient.TaxId);
        Assert.Equal("3 - REGIME NORMAL", danfe.Regime);
        Assert.Equal("100,00", danfe.NoteTotals[^1].Value);
        Assert.Equal("", danfe.Warning);
        // Boxes that do not apply are left out altogether.
        Assert.Empty(danfe.IcmsOptional);
        Assert.Empty(danfe.ReformOptional);
        Assert.Empty(danfe.Services);
        Assert.False(danfe.Transport.HasDetail);
        Assert.Equal(("40,00", "2,5"), (danfe.Items[0].UnitPrice, danfe.Items[0].Quantity));
    }

    [Fact]
    public void Value_of_the_invoice_is_vNFTot_when_informed()
    {
        var danfe = Danfe.FromXml(Xml(Item(""), "<vNFTot>101.00</vNFTot>"));

        Assert.Equal("101,00", danfe.NoteTotals[^1].Value);
    }

    [Theory]
    [InlineData("2", false, "SEM VALOR FISCAL")]
    [InlineData("1", true, "CANCELADA")]
    public void Homologation_and_cancellation_are_marked(string environment, bool cancelled, string warning)
    {
        Assert.Equal(warning, Danfe.FromXml(Xml(Item(""), environment: environment), cancelled).Warning);
    }

    [Fact]
    public void A_reduced_rate_is_printed_as_the_effective_rate()
    {
        var item = Danfe.FromXml(Xml(Item(
            "<IBSCBS><cClassTrib>200003</cClassTrib><gIBSCBS><vBC>100.00</vBC>" +
            "<gIBSUF><pIBSUF>0.0500</pIBSUF><gRed><pAliqEfet>0.0200</pAliqEfet></gRed><vIBSUF>0.02</vIBSUF></gIBSUF>" +
            "<gCBS><pCBS>10.4000</pCBS><vCBS>10.40</vCBS></gCBS></gIBSCBS></IBSCBS>"))).Items[0];

        Assert.Equal("200003", item.TaxClass);
        Assert.Equal([("IBS UF", "0,02%"), ("CBS", "10,40%")], item.Rates);
        Assert.Equal([("IBS/CBS", "100,00")], item.Bases);
    }

    [Fact]
    public void Single_phase_rates_are_values_for_each_unit_without_percent()
    {
        var item = Danfe.FromXml(Xml(Item(
            "<IBSCBS><gIBSCBSMono><gMonoPadrao><qBCMono>2.5000</qBCMono><adRemIBS>0.1000</adRemIBS>" +
            "<adRemCBS>0.2000</adRemCBS><vIBSMono>0.25</vIBSMono><vCBSMono>0.50</vCBSMono></gMonoPadrao>" +
            "</gIBSCBSMono></IBSCBS>"))).Items[0];

        Assert.Equal([("IBS MONO", "R$ 0,10/KG"), ("CBS MONO", "R$ 0,20/KG")], item.Rates);
        Assert.Equal([("MONO", "2,5")], item.Bases);
    }

    [Fact]
    public void A_stored_invoice_never_has_fiscal_value()
    {
        var header = Row(("idNFe", new string('1', 44)), ("nProt", "123"), ("ide_tpAmb", "1"), ("total_vNF", "1.234,50"));
        var item = Row(("IBSCBS_vIBSMun", "0.00"), ("IBSCBS_pIBSMun", "0.00"), ("det_vProd", "1234.50"));
        var danfe = Danfe.FromStored(new NfeDocument(
            header, [item], [], new NfeSettings("-03:00", "", "", ""), new Dictionary<string, string>()));

        Assert.Equal("SEM VALOR FISCAL", danfe.Warning);
        Assert.Equal("1.234,50", danfe.NoteTotals[^1].Value);
        Assert.Empty(danfe.Items[0].Rates);
    }

    [Fact]
    public void A_file_that_is_not_an_nfe_is_refused()
    {
        Assert.Throws<FormatException>(() => Danfe.FromXml("<outro/>"));
        Assert.Throws<FormatException>(() => Danfe.FromXml("not xml"));
    }

    private static NfeRow Row(params (string Column, string Value)[] cells) =>
        new(cells.ToDictionary(c => c.Column, c => (string?)c.Value, StringComparer.OrdinalIgnoreCase));
}
