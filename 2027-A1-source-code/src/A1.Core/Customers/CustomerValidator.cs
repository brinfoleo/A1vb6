namespace A1.Core.Customers;

public static class CustomerValidator
{
    /// <summary>Returns the message for the first broken rule, or null when the customer can be saved.</summary>
    public static string? Validate(Customer customer, ICustomerRepository repository)
    {
        var taxId = customer.TaxId.Trim();
        if (taxId == TaxId.Consumer)
        {
            var existing = repository.FindIdByTaxId(taxId);
            if (existing is not null && existing != customer.Id)
            {
                return "Cliente já cadastrado!";
            }
        }
        else if (!TaxId.IsValid(taxId))
        {
            return "O campo CNPJ/CPF está com valor inválido. Favor verificar!";
        }

        if (customer.Address.State.Length == 0)
        {
            return "O campo UF está inválido. Favor verificar!";
        }

        if (customer.PersonType.Length == 0)
        {
            return "O campo PESSOA está com valor inválido. Favor verificar!";
        }

        if (!string.IsNullOrWhiteSpace(customer.Address.Street) && string.IsNullOrWhiteSpace(customer.Address.Number))
        {
            return "O campo NÚMERO está com valor inválido. Favor verificar!";
        }

        if (string.IsNullOrWhiteSpace(customer.Name))
        {
            return "O campo NOME/RAZÃO SOCIAL está com valor inválido. Favor verificar!";
        }

        return null;
    }
}
