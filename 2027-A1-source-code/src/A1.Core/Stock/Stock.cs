using A1.Core.Customers;

namespace A1.Core.Stock;

public sealed record StockProduct(
    int Id, string Reference, string Description, string Unit, decimal Balance, decimal Cost, decimal Price);

public sealed record StockFilter(string Text, string Column, int GroupId, int SubgroupId, int Limit);

public sealed record KardexLine(
    string Date, string Document, string Movement, string Quantity, string Balance, string UnitValue, string Total,
    string Name, string Notes);

/// <summary>A manual movement (VB6 formEstoqueManutencao).</summary>
public sealed record StockMovement(
    int ProductId, int MovementTypeId, DateOnly Date, string Document, string Name, string TaxId, decimal Quantity,
    decimal UnitValue, string Notes)
{
    /// <summary>The invoice that caused the movement, and who it is with.</summary>
    public string AccessKey { get; init; } = "";

    public int NameId { get; init; }

    /// <summary>The total as typed; null when it is simply quantity times unit value.</summary>
    public decimal? Total { get; init; }
}

public enum MovementField
{
    Quantity,
    UnitValue,
    Total,
}

public readonly record struct MovementValues(decimal Quantity, decimal UnitValue, decimal Total)
{
    /// <summary>
    /// Works out the figures the user did not type. <paramref name="priceGiven"/> is the money figure typed last,
    /// unit value or total: it is the one kept when the quantity changes.
    /// </summary>
    public MovementValues After(MovementField edited, MovementField priceGiven)
    {
        static decimal Round(decimal value, int decimals) => Math.Round(value, decimals, MidpointRounding.AwayFromZero);

        var fromTotal = edited == MovementField.Total
            || edited == MovementField.Quantity && Total > 0 && (priceGiven == MovementField.Total || UnitValue == 0);
        if (fromTotal)
        {
            return Quantity > 0 ? this with { UnitValue = Round(Total / Quantity, 2) }
                : UnitValue > 0 ? this with { Quantity = Round(Total / UnitValue, 3) }
                : this;
        }

        return Quantity == 0 && Total > 0 && edited == MovementField.UnitValue && priceGiven == MovementField.Total
            && UnitValue > 0
            ? this with { Quantity = Round(Total / UnitValue, 3) }
            : this with { Total = Round(Quantity * UnitValue, 2) };
    }
}

public interface IStockRepository
{
    IReadOnlyList<StockProduct> Products(StockFilter filter);

    StockProduct? Find(int id);

    IReadOnlyList<KardexLine> Kardex(int productId, DateOnly from, DateOnly to);

    IReadOnlyList<LookupItem> MovementTypes();

    IReadOnlyList<LookupItem> Groups();

    IReadOnlyList<LookupItem> Subgroups();

    /// <summary>Applies the movement to the product and to the components of a kit, and returns the new balance.</summary>
    decimal Move(StockMovement movement);
}
