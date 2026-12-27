using A1.Core.Customers;
using MySqlConnector;

namespace A1.Data;

/// <summary>Mapping between <see cref="Customer"/> and the columns of the "clientes" table.</summary>
internal static class CustomerColumns
{
    public static Customer Read(MySqlDataReader row) => new()
    {
        Id = row.Number("Id"),
        TaxId = row.Text("Doc"),
        Name = row.Text("xNome"),
        TradeName = row.Text("Fant"),
        PersonType = row.Text("Pessoa"),
        Status = row.Text("Status"),
        Address = new Address
        {
            Street = row.Text("xLgr"),
            Number = row.Text("Nro"),
            Complement = row.Text("xCpl"),
            District = row.Text("xBairro"),
            State = row.Text("UF"),
            City = row.Text("xMun"),
            Postcode = row.Text("CEP"),
        },
        Email = row.Text("eMail"),
        Phone = row.Text("Fone"),
        HasDifferentDeliveryAddress = row.Number("Entrega") != 0,
        DeliveryTaxId = row.Text("EntregaDoc"),
        DeliveryAddress = new Address
        {
            Street = row.Text("EntregaLgr"),
            Number = row.Text("EntregaNro"),
            Complement = row.Text("EntregaCpl"),
            District = row.Text("EntregaBairro"),
            State = row.Text("EntregaUF"),
            City = row.Text("EntregaMun"),
            Postcode = row.Text("EntregaCEP"),
        },
        CarrierId = row.Number("Transportadora"),
        CostCentreId = row.Number("CentroCustos"),
        PaymentTermsId = row.Number("CondicoesPagamento"),
        DocumentTypeId = row.Number("TipoDocumento"),
        AccountId = row.Number("PlanoContas"),
        SalesRepId = row.Number("Vendedor"),
        CreditLimit = row.Text("LimiteCredito"),
        InvoiceNotes = row.Text("ObsNFe"),
        PaymentSlipNotes = row.Text("obsBoleto"),
        Website = row.Text("WebSite"),
        SalesEmail = row.Text("EmailCom"),
        FinanceEmail = row.Text("EmailFin"),
        InvoiceEmail = row.Text("EmailNFe"),
        Notes = row.Text("Obs"),
        IsSimplesNacional = row.Number("SimplesNacional") != 0,
        IsMicroEnterprise = row.Number("ME") != 0,
        StateRegistration = row.Text("IE"),
        SubstitutionStateRegistration = row.Text("IEST"),
        MunicipalRegistration = row.Text("IM"),
        Cnae = row.Text("CNAE"),
        Suframa = row.Text("SUFRAMA"),
    };

    /// <summary>Column values to store. Empty text becomes NULL, as in the VB6 application.</summary>
    public static (string Column, object? Value)[] Write(Customer c, Func<string, string> format)
    {
        object? Text(string value) => string.IsNullOrWhiteSpace(value) ? null : format(value);
        static int Flag(bool value) => value ? 1 : 0;

        return
        [
            ("Doc", Text(c.TaxId)),
            ("xNome", Text(c.Name)),
            ("Fant", Text(c.TradeName)),
            ("Pessoa", Text(c.PersonType)),
            ("Status", Text(c.Status)),
            ("xLgr", Text(c.Address.Street)),
            ("Nro", Text(c.Address.Number)),
            ("xCpl", Text(c.Address.Complement)),
            ("xBairro", Text(c.Address.District)),
            ("UF", Text(c.Address.State)),
            ("xMun", Text(c.Address.City)),
            ("CEP", Text(c.Address.Postcode)),
            ("eMail", Text(c.Email)),
            ("Fone", Text(c.Phone)),
            ("Entrega", Flag(c.HasDifferentDeliveryAddress)),
            ("EntregaDoc", Text(c.DeliveryTaxId)),
            ("EntregaLgr", Text(c.DeliveryAddress.Street)),
            ("EntregaNro", Text(c.DeliveryAddress.Number)),
            ("EntregaCpl", Text(c.DeliveryAddress.Complement)),
            ("EntregaBairro", Text(c.DeliveryAddress.District)),
            ("EntregaUF", Text(c.DeliveryAddress.State)),
            ("EntregaMun", Text(c.DeliveryAddress.City)),
            ("EntregaCEP", Text(c.DeliveryAddress.Postcode)),
            ("Transportadora", c.CarrierId),
            ("CentroCustos", c.CostCentreId),
            ("CondicoesPagamento", c.PaymentTermsId),
            ("TipoDocumento", c.DocumentTypeId),
            ("PlanoContas", c.AccountId),
            ("LimiteCredito", Text(c.CreditLimit)),
            ("ObsNFe", Text(c.InvoiceNotes)),
            ("obsBoleto", Text(c.PaymentSlipNotes)),
            ("WebSite", Text(c.Website)),
            ("EmailCom", Text(c.SalesEmail)),
            ("EmailFin", Text(c.FinanceEmail)),
            ("EmailNFe", Text(c.InvoiceEmail)),
            ("Obs", Text(c.Notes)),
            ("SimplesNacional", Flag(c.IsSimplesNacional)),
            ("ME", Flag(c.IsMicroEnterprise)),
            ("Vendedor", c.SalesRepId),
            ("IE", Text(c.StateRegistration)),
            ("IEST", Text(c.SubstitutionStateRegistration)),
            ("IM", Text(c.MunicipalRegistration)),
            ("CNAE", Text(c.Cnae)),
            ("SUFRAMA", Text(c.Suframa)),
        ];
    }
}
