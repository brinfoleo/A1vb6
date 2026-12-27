namespace A1.Core.Customers;

/// <summary>Check digit validation for the Brazilian CPF (11 digits) and CNPJ (14 digits).</summary>
public static class TaxId
{
    /// <summary>Number the business uses for an anonymous consumer.</summary>
    public const string Consumer = "99999999999999";

    public const string ConsumerName = "*** CONSUMIDOR ***";

    public static bool IsValid(string taxId)
    {
        if (!taxId.All(char.IsAsciiDigit) || taxId.Distinct().Count() <= 1)
        {
            return false;
        }

        return taxId.Length switch
        {
            11 => CheckDigit(taxId, 9, 11) == taxId[9] - '0' && CheckDigit(taxId, 10, 11) == taxId[10] - '0',
            14 => CheckDigit(taxId, 12, 9) == taxId[12] - '0' && CheckDigit(taxId, 13, 9) == taxId[13] - '0',
            _ => false,
        };
    }

    private static int CheckDigit(string digits, int length, int maxWeight)
    {
        var sum = 0;
        var weight = 2;
        for (var i = length - 1; i >= 0; i--)
        {
            sum += (digits[i] - '0') * weight;
            weight = weight == maxWeight ? 2 : weight + 1;
        }

        var remainder = sum % 11;
        return remainder < 2 ? 0 : 11 - remainder;
    }
}
