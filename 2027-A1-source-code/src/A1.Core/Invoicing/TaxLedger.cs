using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using A1.Core.Stock;

namespace A1.Core.Invoicing;

/// <summary>The figures of one invoice in the tax manager, or a sum of them.</summary>
public readonly record struct TaxFigures(
    decimal Invoice, decimal IcmsBase, decimal Icms, decimal StBase, decimal St, decimal Ipi, decimal Pis,
    decimal Cofins, decimal Fcp, decimal ReformBase, decimal IbsState, decimal IbsCity, decimal Cbs, decimal Selective)
{
    public static TaxFigures operator +(TaxFigures a, TaxFigures b) => new(
        a.Invoice + b.Invoice, a.IcmsBase + b.IcmsBase, a.Icms + b.Icms, a.StBase + b.StBase, a.St + b.St,
        a.Ipi + b.Ipi, a.Pis + b.Pis, a.Cofins + b.Cofins, a.Fcp + b.Fcp, a.ReformBase + b.ReformBase,
        a.IbsState + b.IbsState, a.IbsCity + b.IbsCity, a.Cbs + b.Cbs, a.Selective + b.Selective);

    public static TaxFigures operator -(TaxFigures a) => new(
        -a.Invoice, -a.IcmsBase, -a.Icms, -a.StBase, -a.St, -a.Ipi, -a.Pis, -a.Cofins, -a.Fcp, -a.ReformBase,
        -a.IbsState, -a.IbsCity, -a.Cbs, -a.Selective);

    public static TaxFigures operator -(TaxFigures a, TaxFigures b) => a + -b;

    public static TaxFigures Sum(IEnumerable<TaxFigures> figures) => figures.Aggregate(default(TaxFigures), (a, b) => a + b);
}

/// <summary>One line of the tax manager. <see cref="Deduction"/> is what the printed report takes away.</summary>
public sealed record TaxLine(
    int Id, DateOnly? Issued, string Type, string Series, string Number, string State, TaxFigures Figures,
    TaxFigures Deduction);

public interface ITaxRepository
{
    /// <summary>Our own invoices that count for tax, by number (VB6 MntSQLListSaida).</summary>
    IReadOnlyList<TaxLine> Sales(DateOnly from, DateOnly to);

    /// <summary>Supplier invoices that count for tax, by date (VB6 MntSQLListEntrada).</summary>
    IReadOnlyList<TaxLine> Purchases(DateOnly from, DateOnly to);
}

/// <summary>The rules of VB6 formTributacaoGerenciador, with the taxes of the reform (LC 214/2025) added.</summary>
public static class TaxRules
{
    /// <summary>
    /// A cancelled invoice counts as zero; one that is not an outgoing one (tpNF other than 1) counts as negative.
    /// </summary>
    public static TaxLine Sale(NfeRow row)
    {
        var figures = Common(row) with
        {
            Icms = Number(row, "total_vICMS"),
            Fcp = Number(row, "total_vFCP"),
            ReformBase = Number(row, "total_vBCIBSCBS"),
            IbsState = Number(row, "total_IBSUFvIBSUF"),
            IbsCity = Number(row, "total_IBSMunvIBSMun"),
            Cbs = Number(row, "total_CBSvCBS"),
        };
        figures = row.Raw("canc_nProt") is not null ? default
            : row["ide_tpNF"].Trim() == "1" ? figures
            : -figures;
        return Line(row, "dest_UF", figures, default);
    }

    /// <summary>
    /// The ICMS of a purchase includes the Simples Nacional credit; with retICMSST the ICMS is deducted. The taxes
    /// of the reform are read from the stored XML, and are zero for a note that has none.
    /// </summary>
    public static TaxLine Purchase(NfeRow row)
    {
        var icms = Number(row, "total_vICMS");
        var figures = WithReform(
            Common(row) with { Icms = icms + Number(row, "total_vCredICMSSN") }, row["xmlNfe"]);
        return Line(row, "emit_UF", figures, row["retICMSST"] == "1" ? new TaxFigures { Icms = icms } : default);
    }

    private static TaxFigures WithReform(TaxFigures figures, string xml)
    {
        if (xml.Trim() == "")
        {
            return figures;
        }

        XElement? total;
        try
        {
            total = XDocument.Parse(xml).Descendants().FirstOrDefault(e => e.Name.LocalName == "total");
        }
        catch (XmlException)
        {
            return figures;
        }

        decimal Value(string path)
        {
            var element = total;
            foreach (var name in path.Split('/'))
            {
                element = element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);
            }

            return decimal.TryParse(element?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
                ? value : 0;
        }

        return figures with
        {
            ReformBase = Value("IBSCBSTot/vBCIBSCBS"),
            IbsState = Value("IBSCBSTot/gIBS/gIBSUF/vIBSUF"),
            IbsCity = Value("IBSCBSTot/gIBS/gIBSMun/vIBSMun"),
            Cbs = Value("IBSCBSTot/gCBS/vCBS"),
            Selective = Value("ISTot/vIS"),
        };
    }

    private static TaxFigures Common(NfeRow row) => new()
    {
        Invoice = Number(row, "total_vNF"),
        IcmsBase = Number(row, "total_vBC"),
        StBase = Number(row, "total_vBCST"),
        St = Number(row, "total_vICMSST"),
        Ipi = Number(row, "total_vIPI"),
        Pis = Number(row, "total_vPIS"),
        Cofins = Number(row, "total_vCOFINS"),
    };

    private static TaxLine Line(NfeRow row, string state, TaxFigures figures, TaxFigures deduction) => new(
        (int)Number(row, "Id"),
        DateOnly.TryParse(row["ide_dEmi"], CultureInfo.InvariantCulture, out var day) ? day : null,
        row["ide_tpNF"], row["ide_serie"], row["ide_nNF"], row[state], figures, deduction);

    private static decimal Number(NfeRow row, string column) => ProductRules.Number(row[column]);
}
