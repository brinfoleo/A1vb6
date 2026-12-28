using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;

namespace A1.Data;

/// <summary>The invoices of the tax manager. "MovFisco" marks those that count for tax.</summary>
public sealed class TaxRepository(Database database, Session session) : ITaxRepository
{
    public IReadOnlyList<TaxLine> Sales(DateOnly from, DateOnly to) =>
        Read("faturamentonfe", "CAST(ide_nNF AS UNSIGNED)", from, to).Select(TaxRules.Sale).ToList();

    public IReadOnlyList<TaxLine> Purchases(DateOnly from, DateOnly to) =>
        Read("faturamentonfeentrada", "ide_dEmi, ide_nNF", from, to).Select(TaxRules.Purchase).ToList();

    // All the columns: not every database has the newer ones, and a missing one then reads as empty.
    private List<NfeRow> Read(string table, string order, DateOnly from, DateOnly to) => database.Query(
        $"SELECT * FROM {table} WHERE Id_Empresa = @company AND MovFisco = 1 " +
        $"AND ide_dEmi BETWEEN @from AND @to ORDER BY {order}",
        NfeRepository.ReadRow, ("@company", session.CompanyId),
        ("@from", from.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
        ("@to", to.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
}
