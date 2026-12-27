using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Reports;
using A1.Desktop.Common;

namespace A1.Desktop.Reports;

/// <summary>The listings with filters of their own: VB6 formClientesRelatorio and formFaturamentoPVRelatorios.</summary>
internal static class ListingReports
{
    public static Form Customers(Services services)
    {
        var seller = Grids.Combo(Point.Empty, 260);
        seller.Items.Add(new LookupItem(0, "Todos"));
        seller.Items.AddRange([.. services.SalesDesk.Sellers()]);
        seller.SelectedIndex = 0;
        var state = Grids.Combo(Point.Empty, 60);
        state.Items.AddRange(["", "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB",
            "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO"]);
        state.SelectedIndex = 0;
        return new ReportForm(
            "Clientes - Listagem", services.Permissions.For("formClientes"), false, true,
            (_, _, name) => services.Reports.Customers(name, Grids.Id(seller), state.Text),
            filters: [Grids.Caption("Vendedor:", 0, 0), seller, Grids.Caption("UF:", 0, 0), state]);
    }

    public static Form PreSales(Services services)
    {
        var link = Grids.Combo(Point.Empty, 190);
        link.Items.AddRange(["Todas", "COM nota fiscal vinculada", "SEM nota fiscal vinculada"]);
        link.SelectedIndex = 0;
        var first = new TextBox { Width = 70 };
        var last = new TextBox { Width = 70 };
        static int Number(TextBox box) => int.TryParse(box.Text.Trim(), out var number) ? number : 0;
        return new ReportForm(
            "Pré-Vendas - Relatório", services.Permissions.For("formFaturamentoPV"), true, true,
            (from, to, name) => services.Reports.PreSales(
                from, to, name, (InvoiceLink)Math.Max(0, link.SelectedIndex), Number(first), Number(last)),
            filters:
            [
                Grids.Caption("Nota fiscal:", 0, 0), link, Grids.Caption("Num. PV de:", 0, 0), first,
                Grids.Caption("até:", 0, 0), last,
            ]);
    }
}
