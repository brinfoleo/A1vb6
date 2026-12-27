using A1.Core.Sales;

namespace A1.Core.Invoicing;

/// <summary>Base and amounts of IBS (state share) and CBS.</summary>
public readonly record struct IbsCbsAmounts(decimal Base, decimal State, decimal Cbs);

/// <summary>
/// The single place where IBS and CBS are calculated. A change of rate or rule under the tax reform
/// (LC 214/2025) belongs here.
/// </summary>
public static class IbsCbs
{
    public const decimal StateRate = 0.10m;
    public const decimal CbsRate = 0.90m;

    /// <summary>
    /// Amounts of one invoice line: the base is the line value less its own ICMS, PIS and COFINS, never below
    /// zero, centavos included. Totals are the sum of the lines.
    /// </summary>
    public static IbsCbsAmounts Calculate(decimal value, decimal icms, decimal pis, decimal cofins)
    {
        var basis = Math.Max(0, PreSaleRules.Round(value - icms - pis - cofins, 2));
        return new(basis, PreSaleRules.Round(basis * StateRate / 100, 2), PreSaleRules.Round(basis * CbsRate / 100, 2));
    }
}
