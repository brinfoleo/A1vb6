using A1.Core.Stock;
using A1.Core.Invoicing;
using System.Globalization;

namespace A1.Core.Sales;

public sealed record PreSaleTotals(decimal Goods, decimal Ipi, decimal Discount, decimal Substitution, decimal Total);

/// <summary>Amounts worked out for one line. ICMS and FCP are shown on screen only.</summary>
public sealed record ItemAmounts(decimal Subtotal, decimal Ipi, decimal Icms, decimal Fcp, decimal Total);

/// <summary>One line of a payment condition: days after issue and share of the total.</summary>
public sealed record InstalmentTerm(int Days, decimal Percentage);

public sealed record StateRates(decimal Interstate, decimal Internal, decimal Fcp);

/// <summary>The calculations of the VB6 formFaturamentoPV and formFaturamentoPVItem.</summary>
public static class PreSaleRules
{
    public static decimal Round(decimal value, int decimals) =>
        Math.Round(value, decimals, MidpointRounding.AwayFromZero);

    public static ItemAmounts Item(PreSaleItem item, MaterialUse? use, int decimals)
    {
        var subtotal = Round(item.Quantity * item.UnitPrice, decimals);
        var ipi = Round(subtotal * item.IpiRate / 100, decimals);
        // For consumption, ICMS is also charged on the IPI (less the discount).
        var taxed = use == MaterialUse.Consumption ? subtotal + ipi - item.Discount : subtotal;
        return new ItemAmounts(
            subtotal,
            ipi,
            Round(taxed * item.IcmsRate / 100, decimals),
            Round(taxed * item.FcpRate / 100, decimals),
            subtotal + ipi + item.SubstitutionValue - item.Discount);
    }

    /// <summary>
    /// IBS and CBS foreseen for one line, with the base of the invoice. The invoice type, chosen later, may change
    /// PIS, COFINS or ICMS, so the amounts of the NF-e are the final ones.
    /// </summary>
    public static IbsCbsAmounts TaxReform(PreSaleItem item, MaterialUse? use, NfeRow company)
    {
        var cst = item.Cst.Trim();
        // No ICMS of its own: exempt, already substituted, or Simples Nacional (three digits).
        var icmsRate = cst is "30" or "40" or "41" or "50" or "60" || cst.Length == 3 ? 0 : item.IcmsRate;
        var icmsBase = use == MaterialUse.Consumption ? item.Subtotal + item.IpiValue : item.Subtotal;
        decimal Share(decimal value, decimal rate) => Round(value * rate / 100, 2);

        return IbsCbs.Calculate(
            item.Subtotal, Share(icmsBase, icmsRate),
            Share(item.Subtotal, ProductRules.Number(company["PISAliquota"])),
            Share(item.Subtotal, ProductRules.Number(company["COFINSAliquota"])),
            IbsCbsRates.From(company));
    }

    public static PreSaleTotals Totals(
        IReadOnlyCollection<PreSaleItem> items, decimal freight, decimal insurance, decimal other, int decimals)
    {
        var counted = items.Where(i => i.CountsInTotal).ToList();
        var goods = counted.Sum(i => Round(i.Subtotal, decimals));
        var ipi = counted.Sum(i => Round(i.IpiValue, decimals));
        var discount = counted.Sum(i => Round(i.Discount, decimals));
        // As in VB6, ICMS-ST is added for every line, counted or not.
        var substitution = items.Sum(i => Round(i.SubstitutionValue, decimals));
        return new PreSaleTotals(
            goods, ipi, discount, substitution,
            Round(goods + ipi + freight + insurance + other + substitution - discount, 2));
    }

    /// <summary>Splits the total by the payment condition; rounding differences are absorbed.</summary>
    public static List<Instalment> Instalments(
        IReadOnlyList<InstalmentTerm> terms, DateOnly issued, decimal total, int decimals)
    {
        var result = terms
            .Select((t, i) => new Instalment(i, issued.AddDays(t.Days), Round(t.Percentage * total / 100, decimals)))
            .ToList();
        if (result.Count == 0)
        {
            return result;
        }

        var difference = total - result.Sum(i => i.Value);
        // A shortfall goes on the first instalment, an excess comes off the last one.
        var target = difference > 0 ? 0 : result.Count - 1;
        result[target] = result[target] with { Value = result[target].Value + difference };
        return result;
    }

    /// <summary>The ICMS rate proposed for a product sold to a customer in another or the same state.</summary>
    public static decimal IcmsRate(
        StateRates? rates, string customerState, string companyState, decimal? ncmRate, string cst)
    {
        if (rates is null || cst.Trim() == "60")
        {
            return 0;
        }

        var sameState = string.Equals(customerState.Trim(), companyState.Trim(), StringComparison.OrdinalIgnoreCase);
        return ncmRate ?? (sameState ? rates.Internal : rates.Interstate);
    }

    /// <summary>Weight proposed by "auto sum": the quantities added up, with three decimals.</summary>
    public static string SummedWeight(IEnumerable<PreSaleItem> items) =>
        Round(items.Sum(i => i.Quantity), 3).ToString("0.000", CultureInfo.InvariantCulture);

    /// <summary>The number stored in the VB6 text columns: a dot and a fixed count of decimals.</summary>
    public static string Stored(decimal value, int decimals) =>
        Round(value, decimals).ToString("F" + decimals, CultureInfo.InvariantCulture);

    /// <summary>The leading digits of a user name, which hold the employee code, or null.</summary>
    public static int? EmployeeCode(string text)
    {
        var digits = new string([.. text.Trim().TakeWhile(char.IsAsciiDigit)]);
        return int.TryParse(digits, out var code) ? code : null;
    }

    /// <summary>
    /// Signature and job title printed for the seller. <paramref name="find"/> reads an employee by code, in the
    /// current company or in any of them. The code itself is never printed.
    /// </summary>
    public static (string Name, string Role) Seller(
        string salesRep, Func<int, bool, IReadOnlyDictionary<string, string>?> find)
    {
        var code = EmployeeCode(salesRep);
        var employee = code is { } id ? find(id, false) ?? find(id, true) : null;
        if (employee is null)
        {
            return (code is null ? salesRep : "", "");
        }

        string Value(string column) => employee.TryGetValue(column, out var value) ? value : "";
        var name = Value("Assinatura") is var signature && !string.IsNullOrWhiteSpace(signature)
            ? signature
            : Value("xNome");
        return (name, Value("Cargo").TrimStart("0123456789 -".ToCharArray()).Trim());
    }
}
