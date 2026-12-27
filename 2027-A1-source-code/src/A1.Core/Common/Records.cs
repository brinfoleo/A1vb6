namespace A1.Core.Common;

/// <summary>The rows found by the search window: column names and displayed values.</summary>
public sealed record SearchResult(IReadOnlyList<string> Columns, IReadOnlyList<IReadOnlyList<string>> Rows);

public enum SearchMode
{
    AnyPart,
    StartsWith,
}

/// <summary>Storage operations common to the register screens.</summary>
public interface IRecordRepository<T>
{
    T? FindById(int id);

    int? FindIdByTaxId(string taxId);

    /// <summary>Saves a new record and returns its identifier.</summary>
    int Insert(T record);

    void Update(T record);

    void Delete(int id);

    SearchResult Search(string? column, string text, SearchMode mode);
}
