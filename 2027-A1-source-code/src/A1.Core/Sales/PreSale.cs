namespace A1.Core.Sales;

/// <summary>What the material will be used for; it decides the base on which ICMS is calculated.</summary>
public enum MaterialUse
{
    Industrialisation = 0,
    Consumption = 1,
}

/// <summary>A line of a pre-sale.</summary>
public sealed record PreSaleItem
{
    public int ProductId { get; init; }
    public string Reference { get; init; } = "";
    public string Description { get; init; } = "";
    public string Ncm { get; init; } = "";
    public string Cst { get; init; } = "";
    public string Unit { get; init; } = "";
    public decimal Quantity { get; init; }
    public decimal UnitPrice { get; init; }
    public decimal Subtotal { get; init; }
    public decimal IpiValue { get; init; }
    public decimal Discount { get; init; }
    public decimal Total { get; init; }
    public decimal IpiRate { get; init; }
    public decimal IcmsRate { get; init; }
    public decimal SubstitutionBase { get; init; }
    public decimal SubstitutionValue { get; init; }
    public decimal FcpRate { get; init; }
    public string OrderNumber { get; init; } = "";
    public string OrderLine { get; init; } = "";
    public string Notes { get; init; } = "";
    public string InvoiceDescription { get; init; } = "";
    public bool CountsInTotal { get; init; } = true;
}

/// <summary>A payment due date; <see cref="Number"/> starts at zero, as stored by the VB6 system.</summary>
public sealed record Instalment(int Number, DateOnly DueDate, decimal Value);

/// <summary>A quotation or an order, stored in faturamentopv and its two child tables.</summary>
public sealed class PreSale
{
    public int Id { get; set; }

    /// <summary>1 for a quotation, 2 for an order, 0 for old records without a status.</summary>
    public int Status { get; set; } = 1;

    public DateOnly IssueDate { get; set; }
    public int CustomerId { get; set; }
    public string CustomerName { get; set; } = "";
    public string Phone { get; set; } = "";
    public string TaxId { get; set; } = "";
    public string State { get; set; } = "";
    public MaterialUse? MaterialUse { get; set; }
    public int CarrierId { get; set; }

    /// <summary>The employee code kept in the first characters of the user name.</summary>
    public string SalesRep { get; set; } = "";

    public int PaymentTermsId { get; set; }
    public int DocumentTypeId { get; set; }
    public string DeliveryTime { get; set; } = "";
    public string CustomerReference { get; set; } = "";
    public string Notes { get; set; } = "";
    public string ValidityDays { get; set; } = "";
    public bool Delivered { get; set; }
    public bool FreightPaidByRecipient { get; set; } = true;
    public string VolumeQuantity { get; set; } = "";
    public string VolumeKind { get; set; } = "";
    public string VolumeBrand { get; set; } = "";
    public string VolumeNumber { get; set; } = "";
    public string NetWeight { get; set; } = "";
    public string GrossWeight { get; set; } = "";
    public decimal Freight { get; set; }
    public decimal Insurance { get; set; }
    public decimal OtherCosts { get; set; }
    public PreSaleTotals Totals { get; set; } = new(0, 0, 0, 0, 0);
    public List<PreSaleItem> Items { get; } = [];
    public List<Instalment> Instalments { get; } = [];
}
