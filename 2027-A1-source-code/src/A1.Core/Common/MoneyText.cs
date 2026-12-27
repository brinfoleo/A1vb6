using System.Globalization;

namespace A1.Core.Common;

/// <summary>Money as the VB6 application displays and stores it, for example "R$ 1.234,56".</summary>
public static class MoneyText
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public static bool TryParse(string text, out decimal value)
    {
        var digits = text.Replace("R$", "").Trim();
        if (digits.Length == 0)
        {
            value = 0;
            return true;
        }

        // A lone dot is a decimal separator, as typed on a numeric keypad.
        var culture = digits.Contains(',') ? Brazil : CultureInfo.InvariantCulture;
        return decimal.TryParse(
            digits,
            NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands | NumberStyles.AllowLeadingSign,
            culture,
            out value);
    }

    public static string Format(decimal value) =>
        (value < 0 ? "-" : "") + "R$ " + Math.Abs(value).ToString("#,##0.00", Brazil);
}
