namespace A1.Core.Stock;

/// <summary>Stock settings of the company.</summary>
public sealed record StockSettings(int DefaultWarehouse, int QuantityDecimals, string FileFolder);

/// <summary>An invoice line that moved the product.</summary>
public sealed record ProductMovement(string Invoice, string IssueDate, string Party, string UnitPrice, string Quantity);

public sealed record ProductFile(int Id, string Description, string FileName);

/// <summary>A tax situation code (CST). The table letter says which tax it belongs to.</summary>
public sealed record TaxCode(string Code, string Description);

public interface IProductRepository
{
    StockSettings Settings();

    bool IsSimplesNacional();

    IReadOnlyList<TaxCode> TaxCodes(string table);

    IReadOnlyList<string> Units();

    /// <summary>The description of an NCM code with its IPI and CEST, or null when it is not registered.</summary>
    (string Description, string Ipi, string Cest)? FindNcm(string ncm);

    decimal Millimetres(string inches);

    string Description(int productId);

    bool IsKit(int productId);

    IReadOnlyList<ProductMovement> LastEntries(int productId);

    IReadOnlyList<ProductMovement> LastExits(int productId);

    IReadOnlyList<ProductFile> Files(int productId);

    /// <summary>
    /// Adds <paramref name="quantity"/> (negative to remove) to the balance and records it in the Kardex.
    /// The components of a kit move with it.
    /// </summary>
    void Move(int productId, int warehouse, decimal quantity, decimal unitCost, string note);

    /// <summary>Removes the Kardex, kit and file rows of a deleted product.</summary>
    void DeleteDependents(int productId);
}
