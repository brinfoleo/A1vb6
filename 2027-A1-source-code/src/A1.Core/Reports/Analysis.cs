using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Stock;

namespace A1.Core.Reports;

/// <summary>The options of VB6 formFaturamentoAnalise, in the order of that screen.</summary>
public enum InvoicingAnalysis
{
    DailySales, MonthlySales, SalesList, DailyPurchases, MonthlyPurchases, PurchaseList, PurchasesByGroup,
    SalesBySeller, SalesByCustomer, MovementBySubgroup, SellerByMonth, Profitability, MovementByGroup,
}

/// <summary>The options of VB6 formEstoqueAnalise, in the order of that screen.</summary>
public enum StockAnalysis
{
    Balance, BalanceWithPrices, Negative, StockTake, ByGroup, Period,
}

/// <param name="Group">Zero for every group.</param>
/// <param name="Subgroup">Zero for every subgroup.</param>
/// <param name="Order">The column that sorts the list: "Id", "Referencia", "Descricao" or empty.</param>
public sealed record StockFilter(int Group, int Subgroup, string Order, DateOnly From, DateOnly To, bool Summarised);

public interface IAnalysisRepository
{
    /// <param name="seller">Zero for every seller.</param>
    Report Invoicing(InvoicingAnalysis kind, DateOnly from, DateOnly to, int seller);

    Report Stock(StockAnalysis kind, StockFilter filter);

    IReadOnlyList<LookupItem> Groups();

    IReadOnlyList<LookupItem> Subgroups();
}

/// <summary>The sums of the VB6 analysis reports, worked out from the rows read from the database.</summary>
public static class AnalysisRules
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    /// <summary>Invoiced, cancelled or returned, and balance for each day or month.</summary>
    public static Report ByPeriod(IReadOnlyList<NfeRow> invoices, bool monthly)
    {
        var rows = invoices
            .GroupBy(i => Date(i["ide_dEmi"]) is var day && monthly ? new DateOnly(day.Year, day.Month, 1) : Date(i["ide_dEmi"]))
            .OrderBy(g => g.Key)
            .Select(g =>
            {
                var total = g.Sum(i => Number(i["total_vNF"]));
                var cancelled = g.Where(i => i["canc_nProt"] != "" || i["ide_tpNF"] != "1").Sum(i => Number(i["total_vNF"]));
                return (Day: g.Key, Total: total, Cancelled: cancelled);
            })
            .ToList();
        List<ReportColumn> columns = monthly
            ? [new("Mês", 80)]
            : [new("Data", 80), new("Dia da semana", 120)];
        columns.AddRange([new("Faturamento", 120, true), new("Cancelamento/Devolução", 150, true), new("Saldo", 120, true)]);
        return new Report(
            columns,
            [.. rows.Select(r =>
            {
                string[] when = monthly
                    ? [r.Day.ToString("MM/yyyy", CultureInfo.InvariantCulture)]
                    : [Day(r.Day), Brazil.DateTimeFormat.GetDayName(r.Day.DayOfWeek).ToUpper(Brazil)];
                return (string[])[.. when, Money(r.Total), Money(r.Cancelled), Money(r.Total - r.Cancelled)];
            })],
            [$"Total: R$ {Money(rows.Sum(r => r.Total - r.Cancelled))}"]);
    }

    /// <summary>One line per invoice. Purchases add up only the notes of type 1, as VB6 does.</summary>
    public static Report InvoiceList(IReadOnlyList<NfeRow> invoices, bool purchases)
    {
        var counted = invoices.Where(i => !purchases || i["ide_tpNF"] == "1").ToList();
        return new Report(
            [new("Emissão", 80), new("Tipo", 40), new("Num.Nota", 80), new("Nome / Razão Social", 360),
                new("Valor do Produto", 120, true), new("Valor Total", 120, true)],
            [.. invoices.Select(i => new[]
            {
                Day(Date(i["ide_dEmi"])), i["ide_tpNF"], i["ide_nNF"], i[purchases ? "emit_xNome" : "dest_xNome"],
                Money(Number(i["total_vProd"])), Money(Number(i["total_vNF"])),
            })],
            [$"Total dos Produtos: R$ {Money(counted.Sum(i => Number(i["total_vProd"])))}",
                $"Total das Notas: R$ {Money(counted.Sum(i => Number(i["total_vNF"])))}"]);
    }

    /// <summary>Products and IPI invoiced by each seller, from invoices that carry the seller's name in "xNome".</summary>
    public static Report BySeller(IReadOnlyList<NfeRow> invoices)
    {
        var rows = invoices.GroupBy(i => i["ger_Vendedor"])
            .Select(g => (Name: g.First()["xNome"], Products: g.Sum(i => Number(i["total_vProd"])),
                Count: g.Count(), Ipi: g.Sum(i => Number(i["total_vIPI"]))))
            .OrderBy(r => r.Name, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        return new Report(
            [new("Nome", 320), new("Valor do Produto", 130, true), new("Num. de Notas Fiscais", 130, true), new("Valor do IPI", 120, true)],
            [.. rows.Select(r => new[] { r.Name, Money(r.Products), r.Count.ToString(Brazil), Money(r.Ipi) })],
            [$"Total: R$ {Money(rows.Sum(r => r.Products))}", $"IPI: R$ {Money(rows.Sum(r => r.Ipi))}"]);
    }

    /// <summary>What each customer was invoiced, the largest first.</summary>
    public static Report ByCustomer(IReadOnlyList<NfeRow> invoices)
    {
        var rows = invoices.GroupBy(i => i["dest_idDest"])
            .Select(g => (Name: $"{g.Key} - {g.First()["dest_xNome"]}", Value: g.Sum(i => Number(i["total_vNF"])),
                Count: g.Count(), Ipi: g.Sum(i => Number(i["total_vIPI"]))))
            .OrderByDescending(r => r.Value)
            .ToList();
        return new Report(
            [new("Nome", 360), new("Valor da NF", 130, true), new("Num. de Notas Fiscais", 130, true), new("Valor do IPI", 120, true)],
            [.. rows.Select(r => new[] { r.Name, Money(r.Value), r.Count.ToString(Brazil), Money(r.Ipi) })],
            [$"Total: R$ {Money(rows.Sum(r => r.Value))}"]);
    }

    /// <summary>Invoiced products and commission of one seller, month by month, from the invoice lines.</summary>
    public static Report SellerByMonth(IReadOnlyList<NfeRow> lines)
    {
        var rows = lines.GroupBy(l => Date(l["ide_dEmi"]) is var day ? new DateOnly(day.Year, day.Month, 1) : default)
            .OrderBy(g => g.Key)
            .Select(g => (Month: g.Key, Value: g.Sum(l => Number(l["det_vProd"])), Commission: g.Sum(l => Number(l["comissao_vComissao"]))))
            .ToList();
        return new Report(
            [new("Mês", 100), new("Valor do Produto", 140, true), new("Valor Comissão", 140, true)],
            [.. rows.Select(r => new[] { r.Month.ToString("MM/yyyy", CultureInfo.InvariantCulture), Money(r.Value), Money(r.Commission) })],
            [$"Total: R$ {Money(rows.Sum(r => r.Value))}", $"Comissão: R$ {Money(rows.Sum(r => r.Commission))}"]);
    }

    /// <summary>Cost, sale value and markup of each sale recorded in the Kardex.</summary>
    public static Report Profitability(IReadOnlyList<NfeRow> movements)
    {
        var rows = movements.Select(m =>
        {
            var quantity = Number(m["Quantidade"]);
            var cost = quantity * Number(m["Custo"]);
            var sale = quantity * Number(m["ValorUnitario"]);
            // With no cost recorded VB6 shows 100%.
            var markup = sale == 0 ? 0 : sale / (cost == 0 ? sale : cost) * 100;
            return (Row: m, Cost: cost, Sale: sale, Markup: markup);
        }).ToList();
        return new Report(
            [new("Data", 75), new("Nota Fiscal", 75), new("Cliente", 220), new("Produto", 260), new("Unid", 40),
                new("Compra", 90, true), new("Venda", 90, true), new("Markup", 70, true)],
            [.. rows.Select(r => new[]
            {
                Day(Date(r.Row["DataMov"])), r.Row["Documento"], r.Row["Nome"],
                $"{Whole(r.Row["idProduto"]):000000}-{r.Row["Descricao"]}", r.Row["Unidade"], Money(r.Cost), Money(r.Sale),
                r.Markup.ToString("0.000", Brazil) + "%",
            })],
            [$"Compra: R$ {Money(rows.Sum(r => r.Cost))}", $"Venda: R$ {Money(rows.Sum(r => r.Sale))}"]);
    }

    /// <summary>Quantity that came in and went out, by group or by group and subgroup.</summary>
    public static Report Movement(IReadOnlyList<NfeRow> entries, IReadOnlyList<NfeRow> exits, bool subgroups, int decimals)
    {
        (string, string) Key(NfeRow r) => (r["grupo"], subgroups ? r["subgrupo"] : "");
        var incoming = entries.GroupBy(Key).ToDictionary(g => g.Key, g => g.Sum(r => Number(r["Estoque_Qtd"])));
        var outgoing = exits.GroupBy(Key).ToDictionary(g => g.Key, g => g.Sum(r => Number(r["Estoque_Qtd"])));
        var keys = incoming.Keys.Union(outgoing.Keys)
            .OrderBy(k => k.Item1, StringComparer.CurrentCultureIgnoreCase)
            .ThenBy(k => k.Item2, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        List<ReportColumn> columns = [new("Grupo", 250)];
        if (subgroups)
        {
            columns.Add(new("Sub Grupo", 250));
        }

        columns.AddRange([new("Entrada", 120, true), new("Saída", 120, true)]);
        return new Report(
            columns,
            [.. keys.Select(k =>
            {
                string[] names = subgroups ? [k.Item1, k.Item2] : [k.Item1];
                return (string[])[.. names, Quantity(incoming.GetValueOrDefault(k), decimals), Quantity(outgoing.GetValueOrDefault(k), decimals)];
            })],
            [$"Entrada: {Quantity(incoming.Values.Sum(), decimals)}", $"Saída: {Quantity(outgoing.Values.Sum(), decimals)}"]);
    }

    /// <summary>Quantity and value bought of each group and subgroup, from the lines of the purchase invoices.</summary>
    public static Report PurchasesByGroup(IReadOnlyList<NfeRow> lines, int decimals)
    {
        var rows = lines.GroupBy(l => (Group: l["grupo"], Subgroup: l["subgrupo"]))
            .Select(g => (g.Key.Group, g.Key.Subgroup, Quantity: g.Sum(l => Number(l["Estoque_Qtd"])),
                Value: g.Sum(l => Math.Round(Number(l["Estoque_Qtd"]) * Number(l["Estoque_vUnit"]), 2))))
            .OrderBy(r => r.Group, StringComparer.CurrentCultureIgnoreCase)
            .ThenBy(r => r.Subgroup, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        return new Report(
            [new("Grupo", 250), new("Sub Grupo", 250), new("Quantidade", 120, true), new("Valor", 130, true)],
            [.. rows.Select(r => new[] { r.Group, r.Subgroup, Quantity(r.Quantity, decimals), Money(r.Value) })],
            [$"Total: R$ {Money(rows.Sum(r => r.Value))}"]);
    }

    /// <summary>The stock listings; <paramref name="prices"/> adds the cost and list price columns.</summary>
    public static Report Balance(IReadOnlyList<NfeRow> products, bool prices, int decimals)
    {
        List<ReportColumn> columns = [new("ID", 60), new("Descrição", 420), new("Unidade", 70), new("Saldo em Estoque", 120, true)];
        if (prices)
        {
            columns.AddRange([new("Custo", 110, true), new("Tabela", 110, true)]);
        }

        return new Report(
            columns,
            [.. products.Select(p =>
            {
                List<string> row = [p["Id"], p["Descricao"], p["Unidade"], Quantity(Number(p["Saldo"]), decimals)];
                if (prices)
                {
                    row.AddRange([Money(Number(p["Custo"])), Money(Number(p["Preco"]))]);
                }

                return row.ToArray();
            })],
            [$"{products.Count} produto(s)"]);
    }

    /// <summary>The products of a group with their stock-take mark; negative balances are left out of the total.</summary>
    public static Report ByGroup(IReadOnlyList<NfeRow> products, int decimals) => new(
        [new("ID", 60), new("Descrição", 420), new("Unidade", 70), new("Saldo em Estoque", 120, true), new("Balanço", 70)],
        [.. products.Select(p => new[]
        {
            p["Id"], p["Descricao"], p["Unidade"], Quantity(Number(p["Saldo"]), decimals),
            p["IncluirBalanco"] is "1" or "-1" or "True" ? "Sim" : "Não",
        })],
        [$"Total: {Quantity(products.Sum(p => Math.Max(0, Number(p["Saldo"]))), decimals)}"]);

    /// <summary>
    /// Stock valued at cost, by subgroup and group, each with its total, followed by the totals of the groups.
    /// Negative balances count as zero.
    /// </summary>
    public static Report StockTake(IReadOnlyList<NfeRow> products, int decimals)
    {
        var groups = products
            .GroupBy(p => $"{p["subgrupo"]} {p["grupo"]}".Trim())
            .OrderBy(g => g.Key, StringComparer.CurrentCultureIgnoreCase)
            .Select(g => (Name: g.Key, Lines: g.Select(p =>
            {
                var balance = Math.Max(0, Number(p["Saldo"]));
                var cost = Number(p["Custo"]);
                return (Product: p, Balance: balance, Cost: cost, Value: Math.Round(balance * cost, 2));
            }).ToList()))
            .ToList();
        var rows = new List<string[]>();
        foreach (var (name, lines) in groups)
        {
            rows.Add(["", name, "", "", "", ""]);
            rows.AddRange(lines.Select(l => new[]
            {
                l.Product["Id"], l.Product["Descricao"], l.Product["Unidade"], Quantity(l.Balance, decimals), Money(l.Cost), Money(l.Value),
            }));
            rows.Add(["", $"Total de {name}", "", Quantity(lines.Sum(l => l.Balance), decimals), "", Money(lines.Sum(l => l.Value))]);
        }

        rows.Add(["", "TOTAL POR GRUPOS", "", "", "", ""]);
        rows.AddRange(groups.Select(g => new[]
        {
            "", g.Name, "", Quantity(g.Lines.Sum(l => l.Balance), decimals), "", Money(g.Lines.Sum(l => l.Value)),
        }));
        return new Report(
            [new("ID", 60), new("Descrição", 420), new("Unidade", 70), new("Saldo", 110, true), new("Custo", 100, true), new("Total", 120, true)],
            rows,
            [$"Quantidade Total: {Quantity(groups.Sum(g => g.Lines.Sum(l => l.Balance)), decimals)}",
                $"Valor Total: R$ {Money(groups.Sum(g => g.Lines.Sum(l => l.Value)))}"]);
    }

    /// <summary>
    /// The balance of each product on two dates, from the Kardex, and the difference. <paramref name="movements"/>
    /// must be in date order. <paramref name="summarised"/> adds up each group and subgroup.
    /// </summary>
    public static Report OverPeriod(
        IReadOnlyList<NfeRow> products, IReadOnlyList<NfeRow> movements, DateOnly from, DateOnly to, bool summarised,
        int decimals)
    {
        var history = movements.ToLookup(m => m["idProduto"]);
        var lines = products.Select(p =>
        {
            var own = history[p["Id"]].ToList();
            var start = own.LastOrDefault(m => Date(m["DataMov"]) <= from);
            var end = own.LastOrDefault(m => Date(m["DataMov"]) <= to);
            // A product the Kardex has never moved keeps its present balance.
            var last = end is not null ? Number(end["Saldo"]) : own.Count == 0 ? Number(p["Saldo"]) : 0;
            var first = start is not null ? Number(start["Saldo"]) : own.Count == 0 ? Number(p["Saldo"]) : 0;
            return (Product: p, Start: first, End: last);
        }).ToList();

        var rows = summarised
            ? lines.GroupBy(l => (Group: l.Product["grupo"], Subgroup: l.Product["subgrupo"]))
                .OrderBy(g => g.Key.Group, StringComparer.CurrentCultureIgnoreCase)
                .ThenBy(g => g.Key.Subgroup, StringComparer.CurrentCultureIgnoreCase)
                .Select(g => (Id: "", Name: $"{g.Key.Group} / {g.Key.Subgroup}", Unit: g.First().Product["Unidade"],
                    Start: g.Sum(l => l.Start), End: g.Sum(l => l.End)))
                .ToList()
            : [.. lines.Select(l => (Id: l.Product["Id"], Name: l.Product["Descricao"], Unit: l.Product["Unidade"], l.Start, l.End))];
        return new Report(
            [new("ID", 60), new("Descrição", 420), new("Unidade", 70), new($"Saldo em {Day(from)}", 120, true),
                new($"Saldo em {Day(to)}", 120, true), new("Movimento", 100, true)],
            [.. rows.Select(r => new[]
            {
                r.Id, r.Name, r.Unit, Quantity(r.Start, decimals), Quantity(r.End, decimals), Quantity(r.End - r.Start, decimals),
            })],
            [$"Saldo inicial: {Quantity(rows.Sum(r => r.Start), decimals)}", $"Saldo final: {Quantity(rows.Sum(r => r.End), decimals)}",
                $"Movimento: {Quantity(rows.Sum(r => r.End - r.Start), decimals)}"]);
    }

    private static decimal Number(string stored) => ProductRules.Number(stored);

    private static int Whole(string stored) => int.TryParse(stored, out var number) ? number : 0;

    private static DateOnly Date(string stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var date) ? DateOnly.FromDateTime(date) : default;

    private static string Day(DateOnly date) => date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

    private static string Money(decimal value) => value.ToString("#,##0.00", Brazil);

    private static string Quantity(decimal value, int decimals) => value.ToString("N" + decimals.ToString(CultureInfo.InvariantCulture), Brazil);
}
