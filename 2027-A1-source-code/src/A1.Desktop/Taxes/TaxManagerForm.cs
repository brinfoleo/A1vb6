using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Taxes;

/// <summary>"Gerenciador de Tributos" (VB6 formTributacaoGerenciador).</summary>
internal sealed class TaxManagerForm : Form
{
    public TaxManagerForm(Services services)
    {
        var permissions = services.Permissions.For("formTributacaoGerenciador");
        Text = "Tributos";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(1100, 560);
        WindowState = FormWindowState.Maximized;

        var all = new RadioButton { Text = "Todos", Location = new Point(10, 10), AutoSize = true, Checked = true };
        var purchases = new RadioButton { Text = "Entrada", Location = new Point(75, 10), AutoSize = true };
        var sales = new RadioButton { Text = "Saida", Location = new Point(150, 10), AutoSize = true };
        var from = new DateTimePicker { Location = new Point(360, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(495, 8), Width = 100, Format = DateTimePickerFormat.Short };

        var grid = Grids.Create(
            new Point(8, 40), new Size(1084, 480),
            [
                ("ID", 45), ("Data", 70), ("Tipo", 35), ("Série", 40), ("Num.Nota", 75), ("UF", 30),
                .. TaxColumns.All.Select(c => (c.Title, c.Grid)),
            ]);
        foreach (var column in grid.Columns.Cast<DataGridViewColumn>().Skip(6))
        {
            column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        }

        foreach (DataGridViewColumn column in grid.Columns)
        {
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
        }

        (DateOnly From, DateOnly To) Period() =>
            (DateOnly.FromDateTime(from.Value), DateOnly.FromDateTime(to.Value));

        // The lines of one side in its colour, followed by their totals, as VB6.
        void List(IReadOnlyList<TaxLine> lines, Color colour)
        {
            if (lines.Count == 0)
            {
                return;
            }

            foreach (var line in lines)
            {
                grid.Rows.Add(
                [
                    line.Id, TaxColumns.Day(line.Issued), line.Type, line.Series, line.Number, line.State,
                    .. TaxColumns.All.Select(c => TaxColumns.Money(c.Value(line.Figures))),
                ]);
            }

            var total = TaxFigures.Sum(lines.Select(l => l.Figures));
            var row = grid.Rows.Add(
            [
                "", "", "", "", "TOTAL", "",
                .. TaxColumns.All.Select(c => "R$ " + TaxColumns.Money(c.Value(total))),
            ]);
            grid.Rows[row].DefaultCellStyle.ForeColor = colour;
            grid.Rows[row].DefaultCellStyle.Font = new Font(Font, FontStyle.Bold);
        }

        void Reload()
        {
            var (first, last) = Period();
            grid.Rows.Clear();
            if (all.Checked || sales.Checked)
            {
                List(services.Taxes.Sales(first, last), Color.Red);
            }

            if (all.Checked || purchases.Checked)
            {
                List(services.Taxes.Purchases(first, last), Color.Blue);
            }

            if (grid.Rows.Count == 0)
            {
                Messages.Info("Nenhuma nota fiscal no período.");
            }
        }

        void Print(string title, bool outgoing)
        {
            if (!permissions.Print)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            var (first, last) = Period();
            var lines = outgoing ? services.Taxes.Sales(first, last) : services.Taxes.Purchases(first, last);
            if (lines.Count == 0)
            {
                Messages.Info("Nenhuma nota fiscal no período.");
                return;
            }

            var company = services.Rows.Get("empresas", services.CompanyId, shared: true);
            using var document = TaxReportPrinter.Document(
                title, $"Período: {TaxColumns.Day(first)} até {TaxColumns.Day(last)}",
                company?.GetValueOrDefault("Nome") ?? "", company?.GetValueOrDefault("fLogotipo") ?? "", lines);
            Common.Preview.Show(this, document, 1100, 750);
        }

        var legend = Grids.Caption("Vermelho: Débito (Notas Fiscais de Venda)", 8, 534);
        legend.ForeColor = Color.Red;
        var credit = Grids.Caption("Azul: Crédito (Notas Fiscais de Compra)", 260, 534);
        credit.ForeColor = Color.Blue;
        legend.Anchor = credit.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;

        Controls.AddRange(
        [
            all, purchases, sales, Grids.Caption("Período de Emissão:", 230, 12), from, Grids.Caption("até", 468, 12), to,
            Grids.Button("&Atualizar", 610, 6, Reload),
            Grids.Button("Imprimir &Saída", 716, 6, () => Print("Registro de SAÍDA", outgoing: true), 120),
            Grids.Button("Imprimir &Entrada", 842, 6, () => Print("Registro de ENTRADA", outgoing: false), 120),
            Grids.Button("Exportar &CSV", 968, 6, () => Grids.Export(this, grid, "tributos")),
            grid, legend, credit,
        ]);
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
            }
        };
    }
}
