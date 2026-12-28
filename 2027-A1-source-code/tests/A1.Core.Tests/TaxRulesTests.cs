using A1.Core.Invoicing;

namespace A1.Core.Tests;

public class TaxRulesTests
{
    private static NfeRow Row(params (string Column, string Value)[] cells) =>
        new(cells.ToDictionary(c => c.Column, c => (string?)c.Value, StringComparer.OrdinalIgnoreCase));

    [Theory]
    [InlineData("1", 100, 10.40)]
    [InlineData("0", -100, -10.40)]
    public void A_sale_that_is_not_outgoing_counts_as_negative(string type, double value, double cbs)
    {
        var line = TaxRules.Sale(Row(("ide_tpNF", type), ("total_vNF", "100.00"), ("total_CBSvCBS", "10.40")));

        Assert.Equal(((decimal)value, (decimal)cbs), (line.Figures.Invoice, line.Figures.Cbs));
    }

    [Fact]
    public void A_cancelled_sale_counts_as_zero()
    {
        var line = TaxRules.Sale(Row(("ide_tpNF", "1"), ("total_vNF", "100.00"), ("canc_nProt", "123")));

        Assert.Equal(default, line.Figures);
    }

    [Fact]
    public void A_purchase_takes_the_reform_taxes_from_its_xml()
    {
        const string xml =
            "<nfeProc xmlns=\"http://www.portalfiscal.inf.br/nfe\"><NFe><infNFe><total>" +
            "<ISTot><vIS>2.00</vIS></ISTot><IBSCBSTot><vBCIBSCBS>90.00</vBCIBSCBS><gIBS><gIBSUF><vIBSUF>0.05</vIBSUF>" +
            "</gIBSUF><gIBSMun><vIBSMun>0.04</vIBSMun></gIBSMun></gIBS><gCBS><vCBS>9.36</vCBS></gCBS></IBSCBSTot>" +
            "</total></infNFe></NFe></nfeProc>";

        var line = TaxRules.Purchase(Row(
            ("total_vICMS", "18.00"), ("total_vCredICMSSN", "1.00"), ("retICMSST", "1"), ("xmlNfe", xml)));

        Assert.Equal((19m, 18m), (line.Figures.Icms, line.Deduction.Icms));
        Assert.Equal(
            (90m, 0.05m, 0.04m, 9.36m, 2m),
            (line.Figures.ReformBase, line.Figures.IbsState, line.Figures.IbsCity, line.Figures.Cbs, line.Figures.Selective));
    }
}
