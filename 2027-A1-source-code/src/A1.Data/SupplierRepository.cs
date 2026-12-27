using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Suppliers;
using MySqlConnector;

namespace A1.Data;

public sealed class SupplierRepository(Database database, Session session)
    : RecordRepository<Supplier>(database, session), ISupplierRepository
{
    protected override string Table => "fornecedores";

    protected override string TaxIdColumn => "Doc";

    protected override string[] SearchColumns =>
        ["Id", "xNome", "Fant", "Doc", "Lgr", "Nro", "Cpl", "Bairro", "Mun", "UF", "Fone"];

    protected override int IdOf(Supplier record) => record.Id;

    public IReadOnlyList<PurchaseInvoice> ListInvoices(string supplierTaxId, int sinceYear) => Database.Query(
        """
        SELECT Id, IdNFe, ide_dEmi, ide_serie, ide_nNF, total_vNF
        FROM faturamentonfeentrada
        WHERE Id_Empresa = @company AND emit_CNPJ = @taxId AND YEAR(ide_dEmi) >= @year
        """,
        row => new PurchaseInvoice(
            row.Number("Id"), row.Text("IdNFe"), row.Date("ide_dEmi"),
            row.Text("ide_serie"), row.Text("ide_nNF"), row.Text("total_vNF")),
        ("@company", Session.CompanyId), ("@taxId", supplierTaxId), ("@year", sinceYear));

    protected override Supplier Read(MySqlDataReader row) => new()
    {
        Id = row.Number("Id"),
        TaxId = row.Text("Doc"),
        Name = row.Text("xNome"),
        TradeName = row.Text("Fant"),
        PersonType = row.Text("Pessoa"),
        Status = row.Text("Status"),
        Address = ReadAddress(row, "", "Lgr"),
        Email = row.Text("Mail"),
        Phone = row.Text("Fone"),
        HasDifferentDeliveryAddress = row.Number("Entrega") != 0,
        DeliveryAddress = ReadAddress(row, "Entrega", "EntregaLgr"),
        HasDifferentBillingAddress = row.Number("Cobranca") != 0,
        BillingAddress = ReadAddress(row, "Cobranca", "CobrancaLgr"),
        Carrier = row.Text("Transportadora"),
        Account = row.Text("PlanoContas"),
        PaymentTerms = row.Text("CondicoesPagamento"),
        DocumentType = row.Text("TipoDocumento"),
        CreditLimit = row.Text("LimiteCredito"),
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
    };

    private static Address ReadAddress(MySqlDataReader row, string prefix, string streetColumn) => new()
    {
        Street = row.Text(streetColumn),
        Number = row.Text(prefix + "Nro"),
        Complement = row.Text(prefix + "Cpl"),
        District = row.Text(prefix + "Bairro"),
        State = row.Text(prefix + "UF"),
        City = row.Text(prefix + "Mun"),
        Postcode = row.Text(prefix + "CEP"),
    };

    protected override (string Column, object? Value)[] Write(Supplier s, Func<string, string> format)
    {
        object? Text(string value) => string.IsNullOrWhiteSpace(value) ? null : format(value);
        static string Flag(bool value) => value ? "1" : "0";
        (string, object?)[] AddressColumns(Address a, string prefix, string streetColumn) =>
        [
            (streetColumn, Text(a.Street)),
            (prefix + "Nro", Text(a.Number)),
            (prefix + "Cpl", Text(a.Complement)),
            (prefix + "Bairro", Text(a.District)),
            (prefix + "UF", Text(a.State)),
            (prefix + "Mun", Text(a.City)),
            (prefix + "CEP", Text(a.Postcode)),
        ];

        return
        [
            ("Doc", Text(s.TaxId)),
            ("xNome", Text(s.Name)),
            ("Fant", Text(s.TradeName)),
            ("Pessoa", Text(s.PersonType)),
            ("Status", Text(s.Status)),
            .. AddressColumns(s.Address, "", "Lgr"),
            ("Mail", Text(s.Email)),
            ("Fone", Text(s.Phone)),
            ("Entrega", Flag(s.HasDifferentDeliveryAddress)),
            .. AddressColumns(s.DeliveryAddress, "Entrega", "EntregaLgr"),
            ("Cobranca", Flag(s.HasDifferentBillingAddress)),
            .. AddressColumns(s.BillingAddress, "Cobranca", "CobrancaLgr"),
            ("Transportadora", Text(s.Carrier)),
            ("PlanoContas", Text(s.Account)),
            ("CondicoesPagamento", Text(s.PaymentTerms)),
            ("TipoDocumento", Text(s.DocumentType)),
            ("LimiteCredito", Text(s.CreditLimit)),
            ("WebSite", Text(s.Website)),
            ("EmailCom", Text(s.SalesEmail)),
            ("EmailFin", Text(s.FinanceEmail)),
            ("EmailNFe", Text(s.InvoiceEmail)),
            ("Obs", Text(s.Notes)),
            ("SimplesNacional", Flag(s.IsSimplesNacional)),
            ("ME", Flag(s.IsMicroEnterprise)),
            ("IE", Text(s.StateRegistration)),
            ("IEST", Text(s.SubstitutionStateRegistration)),
            ("IM", Text(s.MunicipalRegistration)),
            ("CNAE", Text(s.Cnae)),
        ];
    }
}
