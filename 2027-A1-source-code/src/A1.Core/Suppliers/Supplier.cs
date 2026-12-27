using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Core.Suppliers;

public sealed class Supplier
{
    public int Id { get; set; }
    public string TaxId { get; set; } = "";
    public string Name { get; set; } = "";
    public string TradeName { get; set; } = "";
    public string PersonType { get; set; } = "";
    public string Status { get; set; } = "";

    public Address Address { get; set; } = new();
    public string Email { get; set; } = "";
    public string Phone { get; set; } = "";

    public bool HasDifferentDeliveryAddress { get; set; }
    public Address DeliveryAddress { get; set; } = new();
    public bool HasDifferentBillingAddress { get; set; }
    public Address BillingAddress { get; set; } = new();

    // Unlike customers, the legacy table keeps the drop-down text, for example "000001 - NAME".
    public string Carrier { get; set; } = "";
    public string Account { get; set; } = "";
    public string PaymentTerms { get; set; } = "";
    public string DocumentType { get; set; } = "";
    public string CreditLimit { get; set; } = "";

    public string Website { get; set; } = "";
    public string SalesEmail { get; set; } = "";
    public string FinanceEmail { get; set; } = "";
    public string InvoiceEmail { get; set; } = "";

    public string Notes { get; set; } = "";
    public bool IsSimplesNacional { get; set; }
    public bool IsMicroEnterprise { get; set; }
    public string StateRegistration { get; set; } = "";
    public string SubstitutionStateRegistration { get; set; } = "";
    public string MunicipalRegistration { get; set; } = "";
    public string Cnae { get; set; } = "";
}

public sealed record PurchaseInvoice(
    int Id, string AccessKey, DateOnly? IssuedOn, string Series, string Number, string Total);

public interface ISupplierRepository : IRecordRepository<Supplier>
{
    /// <summary>Incoming invoices issued by the supplier's CNPJ or CPF.</summary>
    IReadOnlyList<PurchaseInvoice> ListInvoices(string supplierTaxId, int sinceYear);
}

public static class SupplierValidator
{
    /// <summary>The VB6 screen requires only the state and the city.</summary>
    public static string? Validate(Supplier supplier)
    {
        if (string.IsNullOrWhiteSpace(supplier.Address.State))
        {
            return "Selecione uma UF!";
        }

        return string.IsNullOrWhiteSpace(supplier.Address.City) ? "Selecione um MUNICÍPIO!" : null;
    }
}
