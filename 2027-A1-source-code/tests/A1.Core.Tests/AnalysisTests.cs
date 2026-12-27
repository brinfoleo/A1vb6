using A1.Core.Invoicing;
using A1.Core.Reports;

namespace A1.Core.Tests;

public class AnalysisTests
{
    private static NfeRow Row(params (string Column, string Value)[] values) =>
        new(values.ToDictionary(v => v.Column, v => (string?)v.Value, StringComparer.OrdinalIgnoreCase));

    private static NfeRow Invoice(string date, string total, string cancellation = "") =>
        Row(("ide_dEmi", date), ("ide_tpNF", "1"), ("total_vNF", total), ("canc_nProt", cancellation));

    [Fact]
    public void Daily_sales_take_the_cancelled_notes_off_the_balance()
    {
        var report = AnalysisRules.ByPeriod(
            [Invoice("2026-03-02", "100.00"), Invoice("2026-03-02", "50.50", "135"), Invoice("2026-03-03", "10.00")], false);

        Assert.Equal(["02/03/2026", "SEGUNDA-FEIRA", "150,50", "50,50", "100,00"], report.Rows[0]);
        Assert.Equal("Total: R$ 110,00", report.Totals[0]);
    }

    [Fact]
    public void Monthly_sales_add_up_the_days_of_a_month()
    {
        var report = AnalysisRules.ByPeriod(
            [Invoice("2026-03-02", "1.00"), Invoice("2026-03-31", "2.00"), Invoice("2026-04-01", "4.00")], true);

        Assert.Equal(["03/2026", "04/2026"], report.Rows.Select(r => r[0]));
        Assert.Equal("3,00", report.Rows[0][3]);
    }

    [Fact]
    public void Markup_is_sale_over_cost_and_100_without_a_cost()
    {
        var report = AnalysisRules.Profitability(
        [
            Row(("Quantidade", "2.000"), ("Custo", "10.00"), ("ValorUnitario", "15.00"), ("idProduto", "7")),
            Row(("Quantidade", "1.000"), ("Custo", ""), ("ValorUnitario", "5.00"), ("idProduto", "8")),
        ]);

        Assert.Equal(["150,000%", "100,000%"], report.Rows.Select(r => r[7]));
    }

    [Fact]
    public void Movement_joins_what_came_in_with_what_went_out()
    {
        var report = AnalysisRules.Movement(
            [Row(("grupo", "COBRE"), ("subgrupo", "BARRA"), ("Estoque_Qtd", "5.000"))],
            [Row(("grupo", "COBRE"), ("subgrupo", "TUBO"), ("Estoque_Qtd", "2.000"))],
            subgroups: false, decimals: 2);

        Assert.Equal(["COBRE", "5,00", "2,00"], Assert.Single(report.Rows));
    }

    [Fact]
    public void Stock_take_counts_a_negative_balance_as_zero()
    {
        var report = AnalysisRules.StockTake(
        [
            Row(("Id", "1"), ("grupo", "G"), ("subgrupo", "S"), ("Saldo", "3.000"), ("Custo", "2.00")),
            Row(("Id", "2"), ("grupo", "G"), ("subgrupo", "S"), ("Saldo", "-4.000"), ("Custo", "9.00")),
        ], decimals: 2);

        Assert.Equal("Valor Total: R$ 6,00", report.Totals[1]);
        Assert.Contains(report.Rows, r => r[1] == "Total de S G" && r[5] == "6,00");
    }

    [Fact]
    public void Balance_over_a_period_comes_from_the_last_movement_up_to_each_date()
    {
        var report = AnalysisRules.OverPeriod(
            [Row(("Id", "1"), ("Saldo", "99.000")), Row(("Id", "2"), ("Saldo", "7.000"))],
            [
                Row(("idProduto", "1"), ("DataMov", "2026-01-10"), ("Saldo", "5.000")),
                Row(("idProduto", "1"), ("DataMov", "2026-02-10"), ("Saldo", "8.000")),
                Row(("idProduto", "1"), ("DataMov", "2026-03-10"), ("Saldo", "1.000")),
            ],
            new DateOnly(2026, 1, 31), new DateOnly(2026, 2, 28), summarised: false, decimals: 0);

        Assert.Equal(["5", "8", "3"], report.Rows[0][3..]);
        Assert.Equal(["7", "7", "0"], report.Rows[1][3..]);
    }
}
