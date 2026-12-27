namespace A1.Core.Invoicing;

/// <summary>A stored row as text. A NULL column is null, which the VB6 export treats differently from "".</summary>
public sealed class NfeRow(IReadOnlyDictionary<string, string?> values)
{
    public string? Raw(string column) => values.GetValueOrDefault(column);

    /// <summary>All the columns, with null read as empty.</summary>
    public IReadOnlyDictionary<string, string> Columns =>
        values.ToDictionary(v => v.Key, v => v.Value ?? "", StringComparer.OrdinalIgnoreCase);

    public string this[string column] => values.GetValueOrDefault(column) ?? "";
}

public sealed record NfeSettings(string TimeZone, string ContingencyDate, string ContingencyTime, string ContingencyReason);

/// <summary>Everything that goes into the text file of one invoice.</summary>
public sealed record NfeDocument(
    NfeRow Header, IReadOnlyList<NfeRow> Items, IReadOnlyList<NfeRow> Charges, NfeSettings Settings,
    IReadOnlyDictionary<string, string> PaymentMeans);

public sealed record NfeSummary(
    int Id, string Number, string Series, string IssueDate, string Recipient, string Total, string Status,
    string AccessKey, bool Production);

public interface INfeRepository
{
    IReadOnlyList<NfeSummary> Latest(string number, int limit);

    /// <summary>Null when the invoice, its items or its charges are missing.</summary>
    NfeDocument? Load(string accessKey);
}
