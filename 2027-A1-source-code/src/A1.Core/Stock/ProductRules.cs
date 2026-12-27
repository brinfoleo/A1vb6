using System.Globalization;
using A1.Core.Common;

namespace A1.Core.Stock;

/// <summary>The figures of the price tab. A "manual" value is typed by the user instead of computed.</summary>
public sealed record PriceInput(
    decimal Cost, decimal IpiRate, decimal IpiValue, decimal Other, decimal Markup, decimal Price,
    bool ManualIpi, bool ManualPrice);

public sealed record PriceResult(decimal IpiValue, decimal Price);

public static class ProductRules
{
    /// <summary>IPI value and list price, computed as the VB6 product screen does.</summary>
    public static PriceResult Price(PriceInput input)
    {
        var cost = Round(input.Cost);
        var ipi = input.ManualIpi ? Round(input.IpiValue) : Round(Round(input.IpiRate) * cost / 100);
        var replacement = cost + ipi + Round(input.Other);
        var price = input.ManualPrice
            ? input.Price
            : replacement + Round(Round(input.Markup) * replacement / 100);
        return new PriceResult(ipi, price);
    }

    /// <summary>Reads a stored number, with or without "R$", with a comma or a dot. Zero if unreadable.</summary>
    public static decimal Number(string text) => MoneyText.TryParse(text, out var value) ? value : 0;

    /// <summary>A quantity or amount as the Kardex stores it, for example "12.500".</summary>
    public static string Stored(decimal value, int decimals) =>
        value.ToString("F" + decimals.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);

    /// <summary>
    /// The reference built from group, subgroup and the measures in inches found in the description.
    /// <paramref name="millimetres"/> converts a measure such as "1/2" and returns zero if unknown.
    /// </summary>
    public static string Reference(string description, int group, int subgroup, Func<string, decimal> millimetres)
    {
        var text = description.ToLowerInvariant();
        var code = $"{group:000000}{subgroup:000000}";
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] != '"')
            {
                continue;
            }

            var measure = text[..i][(text[..i].LastIndexOf(' ') + 1)..].Replace("\"", "").Trim();
            var converted = Stored(Round(millimetres(measure)), 2).Replace(".", "");
            code += converted.PadLeft(6, '0');
        }

        return code;
    }

    private static decimal Round(decimal value) => Math.Round(value, 2, MidpointRounding.AwayFromZero);
}
