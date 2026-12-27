using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Core.Invoicing;

/// <summary>Everything read from the database to build one invoice from a pre-sale.</summary>
public sealed record IssueSource
{
    public required NfeRow PreSale { get; init; }
    public required IReadOnlyList<NfeRow> PreSaleItems { get; init; }
    public required IReadOnlyList<NfeRow> PreSaleCharges { get; init; }
    public required NfeRow Customer { get; init; }
    public required NfeRow Company { get; init; }
    public required NfeRow InvoiceType { get; init; }
    public required IReadOnlyList<NfeRow> CfopTable { get; init; }
    public required NfeRow Config { get; init; }
    public required IReadOnlyDictionary<int, NfeRow> Products { get; init; }

    /// <summary>NCM records by code.</summary>
    public required IReadOnlyDictionary<string, NfeRow> Ncms { get; init; }

    /// <summary>ICMS rates that an NCM has of its own in the recipient's state, by NCM code.</summary>
    public required IReadOnlyDictionary<string, string> NcmRates { get; init; }

    public required NfeRow CompanyState { get; init; }
    public required NfeRow RecipientState { get; init; }
    public required string CompanyCityCode { get; init; }
    public required string RecipientCityCode { get; init; }
    public string DeliveryCityCode { get; init; } = "";
    public required string CountryCode { get; init; }
    public required IReadOnlyList<NfeRow> Terms { get; init; }
    public NfeRow? Carrier { get; init; }
    public NfeRow? Account { get; init; }
    public NfeRow? SalesRep { get; init; }
}

/// <summary>What the operator types on the issue screen.</summary>
public sealed record IssueRequest(
    DateOnly IssueDate, DateOnly ExitDate, DateTime Now, int Number, string Notes, string ReferenceKey = "");

/// <summary>The decisions VB6 takes with message boxes while building the invoice.</summary>
public interface IIssueQuestions
{
    bool Confirm(string question);

    /// <summary>Null when the operator gives up.</summary>
    string? Ask(string question, string proposal);
}

public enum FieldKind
{
    Text,
    Number,
    Date,
}

public sealed record Field(string Column, string Value, FieldKind Kind = FieldKind.Text);

/// <summary>One invoice line and the stock it takes out.</summary>
public sealed record DraftItem(
    IReadOnlyList<Field> Fields, int ProductId, string StockQuantity, string StockUnitPrice, string Total,
    string StockNote);

public sealed record DraftCharge(IReadOnlyList<Field> Fields, DateOnly DueDate, string Number, string Original, string Value);

public sealed record IssueDraft(
    string AccessKey, string Number, IReadOnlyList<Field> Header, IReadOnlyList<DraftItem> Items,
    IReadOnlyList<DraftCharge> Charges, IReadOnlyList<string> Log)
{
    public string this[string column] =>
        Header.FirstOrDefault(f => f.Column.Equals(column, StringComparison.OrdinalIgnoreCase))?.Value ?? "";
}

/// <summary>A reason why the invoice cannot be issued, written for the operator.</summary>
public sealed class IssueException(string message) : Exception(message);

public interface INfeIssueRepository
{
    IReadOnlyList<LookupItem> InvoiceTypes();

    /// <summary>The settings of the company, or null while none are stored.</summary>
    NfeRow? Config();

    NfeRow? InvoiceType(int id);

    NfeRow? PreSale(int id);

    NfeRow? Customer(int id);

    IssueSource Source(int preSaleId, int typeId);

    bool NumberExists(string series, string number);

    int NextNumber(NfeRow invoiceType);

    bool IsAlreadyInvoiced(int preSaleId);

    /// <summary>Stores the invoice with its stock movements and receivables, all or nothing.</summary>
    void Save(IssueDraft draft, IssueSource source);
}
