using System.Globalization;
using A1.Core.Invoicing;

namespace A1.Desktop.Taxes;

/// <summary>The money columns shared by the screen and the printed report of the tax manager.</summary>
internal static class TaxColumns
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    // Title, width in the grid, width on paper (mm; 0 = not printed, as VB6 leaves out the FCP) and the figure.
    public static readonly (string Title, int Grid, float Paper, Func<TaxFigures, decimal> Value)[] All =
    [
        ("Valor NF", 85, 23, f => f.Invoice),
        ("BC ICMS", 85, 21, f => f.IcmsBase),
        ("ICMS", 70, 18, f => f.Icms),
        ("BC ICMS ST", 75, 18, f => f.StBase),
        ("ICMS ST", 65, 16, f => f.St),
        ("IPI", 65, 15, f => f.Ipi),
        ("PIS", 65, 15, f => f.Pis),
        ("COFINS", 70, 16, f => f.Cofins),
        ("FCP", 60, 0, f => f.Fcp),
        ("BC IBS/CBS", 85, 21, f => f.ReformBase),
        ("IBS UF", 65, 15, f => f.IbsState),
        ("IBS Mun.", 65, 15, f => f.IbsCity),
        ("CBS", 70, 17, f => f.Cbs),
        ("IS", 60, 14, f => f.Selective),
    ];

    public static string Money(decimal value) => value.ToString("#,##0.00", Brazil);

    public static string Day(DateOnly? day) => day?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) ?? "";
}
