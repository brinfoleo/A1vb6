using A1.Core.Carriers;
using A1.Core.Common;
using A1.Core.Customers;
using MySqlConnector;

namespace A1.Data;

public sealed class CarrierRepository(Database database, Session session)
    : RecordRepository<Carrier>(database, session), ICarrierRepository
{
    protected override string Table => "transportadoras";

    protected override string TaxIdColumn => "CNPJ";

    protected override string[] SearchColumns =>
        ["Id", "xNome", "Fant", "CNPJ", "xEnder", "Bairro", "Mun", "UF", "Fone"];

    protected override int IdOf(Carrier record) => record.Id;

    protected override Carrier Read(MySqlDataReader row) => new()
    {
        Id = row.Number("Id"),
        PersonType = row.Text("Pessoa"),
        TaxId = row.Text("CNPJ"),
        StateRegistration = row.Text("IE"),
        Name = row.Text("xNome"),
        TradeName = row.Text("Fant"),
        Address = new Address
        {
            Street = row.Text("xEnder"),
            District = row.Text("Bairro"),
            State = row.Text("UF"),
            City = row.Text("Mun"),
            Postcode = row.Text("CEP"),
        },
        Email = row.Text("Mail"),
        Phone = row.Text("Fone"),
        Notes = row.Text("Obs"),
    };

    protected override (string Column, object? Value)[] Write(Carrier c, Func<string, string> format)
    {
        object? Text(string value) => string.IsNullOrWhiteSpace(value) ? null : format(value);

        return
        [
            ("Pessoa", Text(c.PersonType)),
            ("CNPJ", Text(c.TaxId)),
            ("IE", Text(c.StateRegistration)),
            ("xNome", Text(c.Name)),
            ("Fant", Text(c.TradeName)),
            ("xEnder", Text(c.Address.Street)),
            ("Bairro", Text(c.Address.District)),
            ("UF", Text(c.Address.State)),
            ("Mun", Text(c.Address.City)),
            ("CEP", Text(c.Address.Postcode)),
            ("Mail", Text(c.Email)),
            ("Fone", Text(c.Phone)),
            ("Obs", Text(c.Notes)),
        ];
    }
}
