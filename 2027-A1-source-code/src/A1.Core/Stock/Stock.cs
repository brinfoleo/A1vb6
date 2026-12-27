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
