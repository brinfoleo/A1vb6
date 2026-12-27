using A1.Core.Common;

namespace A1.Core.Customers;

public sealed record InvoiceSummary(
    int Id, DateOnly? IssuedOn, string Series, string Number, string AccessKey, string Total, string Status);

public interface ICustomerRepository : IRecordRepository<Customer>
{
    IReadOnlyList<InvoiceSummary> ListInvoices(int customerId, int sinceYear);
}

/// <summary>An entry of a drop-down list; the combo box shows <see cref="Text"/>.</summary>
public sealed record LookupItem(int Id, string Text)
{
    public override string ToString() => Text;
}

public interface ILookupRepository
{
    IReadOnlyList<string> States();

    IReadOnlyList<string> Cities(string state);

    /// <summary>State and city of the company, used to fill in a new customer.</summary>
    (string State, string City) CompanyLocation();

    IReadOnlyList<LookupItem> Carriers(string namePrefix);

    IReadOnlyList<LookupItem> CostCentres();

    IReadOnlyList<LookupItem> PaymentTerms();

    IReadOnlyList<LookupItem> DocumentTypes();

    IReadOnlyList<LookupItem> Accounts();

    IReadOnlyList<LookupItem> SalesReps();

    LookupItem? Find(LookupKind kind, int id);
}

public enum LookupKind
{
    Carrier,
    CostCentre,
    PaymentTerms,
    DocumentType,
    Account,
    SalesRep,
}
