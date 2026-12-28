using A1.Core.Common;

namespace A1.Core.Registers;

/// <summary>A row of a simple register: column name to stored text.</summary>
public sealed class Row : Dictionary<string, string>
{
    public Row() : base(StringComparer.OrdinalIgnoreCase) { }

    public int Id { get; set; }

    /// <summary>The value of a column, empty when it has none.</summary>
    public string Get(string column) => TryGetValue(column, out var value) ? value : "";
}

/// <summary>
/// A table edited by a register screen. <paramref name="SharedRead"/> marks the tables the VB6
/// application reads without filtering by company, and <paramref name="DefaultWarehouseOnly"/> limits what is
/// looked up to the default warehouse. <paramref name="SearchOnly"/> names the columns the search screen shows,
/// when it must not show them all.
/// </summary>
public sealed record TableDefinition(string Name, IReadOnlyList<string> Columns, bool SharedRead = false, bool HasUserColumn = true,
    bool DefaultWarehouseOnly = false, IReadOnlyList<string>? SearchOnly = null);

/// <summary>A line table that belongs to a register, such as the instalments of a payment term.</summary>
public sealed record ChildTableDefinition(string Name, string ParentColumn, IReadOnlyList<string> Columns);

public interface ITableRepository : IRecordRepository<Row>
{
    IReadOnlyList<Row> List(string orderBy, int limit = 0);

    IReadOnlyList<Row> Children(ChildTableDefinition child, int parentId);

    /// <summary>Replaces all the lines of a record.</summary>
    void SaveChildren(ChildTableDefinition child, int parentId, IEnumerable<Row> lines);
}
