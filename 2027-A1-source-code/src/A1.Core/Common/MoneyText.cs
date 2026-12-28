using System.Globalization;
using System.Text.RegularExpressions;

namespace A1.Core.Common;

/// <summary>Money as the VB6 application displays and stores it, for example "R$ 1.234,56".</summary>
public static class MoneyText
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    /// <summary>
    /// Reads a number written the Brazilian way ("9,2", "1.234,56") or the English way ("9.2", "1,234.56"),
    /// whatever the culture of the computer. A lone separator, of either kind, marks the decimals.
    /// </summary>
    public static bool TryParse(string text, out decimal value)
    {
        value = 0;
        var digits = text.Replace("R$", "").Replace("%", "").Trim();
        if (digits.Length == 0)
        {
            return true;
        }

        var last = Math.Max(digits.LastIndexOf(','), digits.LastIndexOf('.'));
        // A separator that appears more than once can only be grouping thousands.
        if (last >= 0 && digits.IndexOf(digits[last]) != last)
        {
            last = -1;
        }

        var whole = last < 0 ? digits : digits[..last];
        var fraction = last < 0 ? "" : "." + digits[(last + 1)..];
        return WholePart.IsMatch(whole) && decimal.TryParse(
            whole.Replace(".", "").Replace(",", "") + fraction,
            NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign,
            CultureInfo.InvariantCulture,
            out value);
    }

    // Digits, either plain or in groups of three split by one kind of separator.
    private static readonly Regex WholePart = new(@"^[+-]?(\d*|\d{1,3}([.,])\d{3}(\2\d{3})*)$");

    public static string Format(decimal value) =>
        (value < 0 ? "-" : "") + "R$ " + Math.Abs(value).ToString("#,##0.00", Brazil);
}
