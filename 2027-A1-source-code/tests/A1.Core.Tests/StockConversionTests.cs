using A1.Core.Invoicing;

namespace A1.Core.Tests;

/// <summary>A product sold by the metre and stocked by the kilo.</summary>
public class StockConversionTests
{
    [Theory]
    [InlineData("9,2")]
    [InlineData("9,200")]
    [InlineData("9.2")]
    [InlineData("9.200")]
    public void TypedKilosAreReadWithEitherDecimalSeparator(string typed)
    {
        var item = Assert.Single(NfeIssueRules.Build(Source(), Request, new Typing(typed)).Items);

        Assert.Equal("9.200", item.StockQuantity);
        Assert.Equal("652.17", item.StockUnitPrice);
    }

    [Fact]
    public void TheIssuedInvoiceFollowsTheCompanyRates()
    {
        var source = Source(
            (IbsCbsRates.StateColumn, "0,05"), (IbsCbsRates.CityColumn, "0,05"), (IbsCbsRates.CbsColumn, "10,4"));

        var invoice = NfeIssueRules.Build(source, Request, new Typing("9,2"));

        var item = new NfeRow(invoice.Items[0].Fields.ToDictionary(f => f.Column, f => (string?)f.Value));
        Assert.Equal("0.05", item["IBSCBS_pIBSMun"]);
        Assert.Equal("3.00", item["IBSCBS_vIBSMun"]);
        Assert.Equal("6.00", item["IBSCBS_vIBS"]);
        Assert.Equal("10.40", item["IBSCBS_pCBS"]);
        Assert.Equal("624.00", item["IBSCBS_vCBS"]);
    }

    private static readonly IssueRequest Request =
        new(new DateOnly(2026, 12, 28), new DateOnly(2026, 12, 28), new DateTime(2026, 12, 28, 10, 0, 0), 1, "");

    private static NfeRow Row(params (string Column, string Value)[] values) =>
        new(values.ToDictionary(v => v.Column, v => (string?)v.Value, StringComparer.OrdinalIgnoreCase));

    private static IssueSource Source(params (string, string)[] company) => new()
    {
        PreSale = Row(("Id", "1"), ("VlMercadoria", "6000.00"), ("VlTotalPV", "6000.00")),
        PreSaleItems =
        [
            Row(("idProduto", "3301"), ("Referencia", "BC2"), ("Unidade", "MT"), ("Quantidade", "10"),
                ("ValorUnitario", "600.00"), ("vlItem", "6000.00"), ("CST", "00")),
        ],
        PreSaleCharges = [],
        Customer = Row(("UF", "RJ")),
        Company = Row([("UF", "RJ"), ("CNPJ", "11222333000181"), .. company]),
        InvoiceType = Row(("Serie", "1"), ("Modelo", "55")),
        CfopTable = [Row(("CFOP", "5102"), ("CST", "00"), ("Situacao", "0"), ("Id", "1"))],
        Config = Row(("cDecQtd", "3"), ("TipoEmissao", "1"), ("EstoqueDepositoPadrao", "1")),
        Products = new Dictionary<int, NfeRow> { [3301] = Row(("Unidade", "KG"), ("Deposito", "1"), ("ICMSCST", "00")) },
        Ncms = new Dictionary<string, NfeRow>(),
        NcmRates = new Dictionary<string, string>(),
        CompanyState = Row(("codUF", "33")),
        RecipientState = Row(("codUF", "33")),
        CompanyCityCode = "3304557",
        RecipientCityCode = "3304557",
        CountryCode = "1058",
        Terms = [Row(("Percentual", "100"), ("DiasCorridos", "30"))],
    };

    private sealed class Typing(string answer) : IIssueQuestions
    {
        public bool Confirm(string question) => !question.Contains("CST");

        public string? Ask(string question, string proposal) => answer;
    }
}
