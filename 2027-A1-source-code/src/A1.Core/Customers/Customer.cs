namespace A1.Core.Customers;

public sealed class Address
{
    public string Street { get; set; } = "";
    public string Number { get; set; } = "";
    public string Complement { get; set; } = "";
    public string District { get; set; } = "";
    public string State { get; set; } = "";
    public string City { get; set; } = "";
    public string Postcode { get; set; } = "";
}

public sealed class Customer
{
    /// <summary>Zero while the customer has not been saved.</summary>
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
    public string DeliveryTaxId { get; set; } = "";
    public Address DeliveryAddress { get; set; } = new();

    // Zero means "not chosen" in the lookups below.
    public int CarrierId { get; set; }
    public int CostCentreId { get; set; }
    public int PaymentTermsId { get; set; }
    public int DocumentTypeId { get; set; }
    public int AccountId { get; set; }
    public int SalesRepId { get; set; }

    public string CreditLimit { get; set; } = "";
    public string InvoiceNotes { get; set; } = "";
    public string PaymentSlipNotes { get; set; } = "";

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
    public string Suframa { get; set; } = "";
}
