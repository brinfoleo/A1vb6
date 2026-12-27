using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Core.Sales;

public sealed record PreSaleSettings(
    int MoneyDecimals, int QuantityDecimals, int DefaultWarehouse, bool SeeOtherReps, bool InvoicesAllowChanges);

public sealed record Seller(string UserName, bool IsSuperUser);

public sealed record ProductForSale(
    int Id, string Reference, string Description, string Unit, string Ncm, string Cst, decimal Price, decimal IpiRate);

public sealed record LastSale(string IssueDate, string Description, string Quantity, string Unit, string UnitPrice);

public sealed record CompanyHeader(
    string Name, string TaxId, string StateRegistration, string Address, string Phone, string State);

public interface IPreSaleRepository
{
    PreSale? Find(int id);

    /// <summary>Stores the header, the lines and the instalments together, and returns the number.</summary>
    int Save(PreSale preSale);

    void Delete(int id);

    SearchResult Search(string? column, string text, SearchMode mode);

    /// <summary>True when an invoice was issued from this pre-sale.</summary>
    bool HasInvoice(int id);

    PreSaleSettings Settings();

    Seller Seller();

    CompanyHeader Company();

    IReadOnlyList<LookupItem> Customers(string namePrefix);

    IReadOnlyList<InstalmentTerm> Terms(int paymentTermsId);

    ProductForSale? Product(int id);

    IReadOnlyList<LookupItem> Products(string descriptionPrefix, int warehouse);

    SearchResult SearchProducts(string? column, string text, SearchMode mode);

    StateRates? Rates(string state);

    decimal? NcmRate(string ncm, string state);

    LastSale? LastSale(int customerId, int productId);
}
