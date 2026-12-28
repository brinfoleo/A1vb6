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
    int Id, string Number, string AccessKey, string Protocol, DateOnly? IssueDate, string Recipient, string Status,
    string User, bool Production, bool Sent, bool AwaitsReturn);

public enum NfeListBy
{
    IssueDate,
    Number,
    Recipient,
}

/// <summary>The filter of the VB6 invoice manager.</summary>
public sealed record NfeListFilter(
    NfeListBy By, DateOnly From, DateOnly To, string FirstNumber, string LastNumber, string Recipient, bool SentOnly);

/// <summary>An address a customer can be written to, and what it is for.</summary>
public sealed record MailAddress(string Label, string Address);

public interface INfeRepository
{
    IReadOnlyList<NfeSummary> List(NfeListFilter filter);

    /// <summary>The recipients of the stored invoices whose name starts with <paramref name="prefix"/>.</summary>
    IReadOnlyList<string> Recipients(string prefix);

    /// <summary>One line for each time the invoice was sent by e-mail.</summary>
    IReadOnlyList<string> EmailLog(string accessKey);

    /// <summary>The addresses of a customer: invoice, sales, finance and contact.</summary>
    IReadOnlyList<MailAddress> MailAddresses(int customerId);

    void LogEmail(string accessKey, int customerId, string status);

    /// <summary>The receivable titles the invoice created.</summary>
    IReadOnlyList<int> TitleIds(string accessKey);

    /// <summary>The newest invoice with this number, and who sold it; null when there is none.</summary>
    (string AccessKey, int SellerId)? FindByNumber(int number);

    /// <summary>
    /// Null when the invoice or its items are missing, or its charges when <paramref name="needsCharges"/> is set.
    /// </summary>
    NfeDocument? Load(string accessKey, bool needsCharges = true);
}
