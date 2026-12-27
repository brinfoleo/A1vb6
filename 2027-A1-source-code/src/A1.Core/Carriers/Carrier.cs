using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Core.Carriers;

public sealed class Carrier
{
    public int Id { get; set; }
    public string PersonType { get; set; } = "";
    public string TaxId { get; set; } = "";
    public string StateRegistration { get; set; } = "";
    public string Name { get; set; } = "";
    public string TradeName { get; set; } = "";
    /// <summary>Carriers have no number or complement; those parts of the address stay empty.</summary>
    public Address Address { get; set; } = new();
    public string Email { get; set; } = "";
    public string Phone { get; set; } = "";
    public string Notes { get; set; } = "";
}

public interface ICarrierRepository : IRecordRepository<Carrier>;

public static class CarrierValidator
{
    /// <summary>Returns the message for the first broken rule, or null when the carrier can be saved.</summary>
    public static string? Validate(Carrier carrier)
    {
        if (string.IsNullOrWhiteSpace(carrier.PersonType))
        {
            return "Selecione a pessoa FISICA ou JURIDICA!";
        }

        if (string.IsNullOrWhiteSpace(carrier.TaxId))
        {
            return "Digite um CNPJ ou CPF válido!";
        }

        if (string.IsNullOrWhiteSpace(carrier.Name))
        {
            return "Digite um Nome ou Razão Social válido!";
        }

        if (string.IsNullOrWhiteSpace(carrier.Address.State))
        {
            return "O campo UF está com valor inválido. Favor verificar!";
        }

        return TaxId.IsValid(carrier.TaxId.Trim()) ? null : "O campo CNPJ está com valor inválido. Favor verificar!";
    }
}
