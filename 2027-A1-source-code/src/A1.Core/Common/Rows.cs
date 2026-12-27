namespace A1.Core.Common;

/// <summary>A column of a row being edited. <paramref name="Raw"/> keeps the text exactly as typed.</summary>
public sealed record ColumnValue(string Column, string Value, bool Raw = false);

/// <summary>
/// Plain access to the rows of a table. Table and column names come from the program, never from the user.
/// </summary>
public interface IRowStore
{
    /// <summary>All rows of the company, or of the whole table when <paramref name="shared"/>.</summary>
    IReadOnlyList<IReadOnlyDictionary<string, string>> Rows(
        string table, string orderBy = "Id", bool shared = false, int parentId = 0, string parentColumn = "");

    IReadOnlyDictionary<string, string>? Get(string table, int id, bool shared = false);

    /// <summary>Inserts when <paramref name="id"/> is zero; otherwise updates the given columns only.</summary>
    int Save(string table, int id, IReadOnlyList<ColumnValue> values, bool shared = false);

    void Delete(string table, int id, bool shared = false);
}
