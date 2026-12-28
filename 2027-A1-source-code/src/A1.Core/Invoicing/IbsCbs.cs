using A1.Core.Sales;
using A1.Core.Stock;

namespace A1.Core.Invoicing;

/// <summary>Base and amounts of IBS (state and municipal shares) and CBS.</summary>
public readonly record struct IbsCbsAmounts(decimal Base, decimal State, decimal City, decimal Cbs);

/// <summary>The percentages of the company register.</summary>
public readonly record struct IbsCbsRates(decimal State, decimal City, decimal Cbs)
{
    public const string StateColumn = "IBSUFAliquota";
    public const string CityColumn = "IBSMunAliquota";
    public const string CbsColumn = "CBSAliquota";

    /// <summary>Those of 2026, for a company that has none registered.</summary>
    public static IbsCbsRates Default => new(0.10m, 0m, 0.90m);

    public static IbsCbsRates From(NfeRow company)
    {
        decimal Rate(string column, decimal otherwise) =>
            company[column].Trim() == "" ? otherwise : ProductRules.Number(company[column]);

        return new(Rate(StateColumn, Default.State), Rate(CityColumn, Default.City), Rate(CbsColumn, Default.Cbs));
    }
}

/// <summary>
/// The single place where IBS and CBS are calculated. A change of rate or rule under the tax reform
/// (LC 214/2025) belongs here.
/// </summary>
public static class IbsCbs
{
    /// <summary>
    /// Amounts of one invoice line: the base is the line value less its own ICMS, PIS and COFINS, never below
    /// zero, centavos included. Totals are the sum of the lines.
    /// </summary>
    public static IbsCbsAmounts Calculate(decimal value, decimal icms, decimal pis, decimal cofins, IbsCbsRates rates)
    {
        var basis = Math.Max(0, PreSaleRules.Round(value - icms - pis - cofins, 2));
        decimal Share(decimal rate) => PreSaleRules.Round(basis * rate / 100, 2);
        return new(basis, Share(rates.State), Share(rates.City), Share(rates.Cbs));
    }
}
