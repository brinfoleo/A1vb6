using A1.Core.Stock;
using F = A1.Core.Stock.MovementField;

namespace A1.Core.Tests;

public class MovementValuesTests
{
    [Fact]
    public void Total_is_divided_by_the_quantity()
    {
        Assert.Equal(new(3, 33.33m, 100), new MovementValues(3, 0, 100).After(F.Total, F.UnitValue));
        // A suggested cost gives way to the typed total.
        Assert.Equal(new(4, 25, 100), new MovementValues(4, 10, 100).After(F.Total, F.UnitValue));
    }

    [Fact]
    public void Unit_value_is_multiplied_by_the_quantity()
    {
        Assert.Equal(new(3, 2.5m, 7.5m), new MovementValues(3, 2.5m, 100).After(F.UnitValue, F.Total));
    }

    [Fact]
    public void A_new_quantity_keeps_the_money_figure_typed_last()
    {
        Assert.Equal(new(5, 20, 100), new MovementValues(5, 25, 100).After(F.Quantity, F.Total));
        Assert.Equal(new(5, 25, 125), new MovementValues(5, 25, 100).After(F.Quantity, F.UnitValue));
    }

    [Fact]
    public void Quantity_comes_from_the_total_when_it_is_missing()
    {
        Assert.Equal(new(8, 12.5m, 100), new MovementValues(0, 12.5m, 100).After(F.Total, F.UnitValue));
        Assert.Equal(new(8, 12.5m, 100), new MovementValues(0, 12.5m, 100).After(F.UnitValue, F.Total));
    }
}
