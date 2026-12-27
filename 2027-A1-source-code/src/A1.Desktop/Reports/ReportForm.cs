using A1.Core.Common;
using A1.Core.Reports;
using A1.Desktop.Common;

namespace A1.Desktop.Reports;

/// <summary>A report on screen: its filters, the lines, printing and export.</summary>
internal sealed class ReportForm : Form
{
    public ReportForm(
        string title, Permissions permissions, bool period, bool text, Func<DateOnly, DateOnly, string, Report> load,
        bool loadAtOnce = false, Control[]? filters = null)
    {
        Text = title;
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(964, 540);

        var from = new DateTimePicker { Location = new Point(40, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(170, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var today = DateTime.Today;
        from.Value = new DateTime(today.Year, today.Month, 1);
        var filter = new TextBox { Location = new Point(330, 8), Width = 240 };
        // Filters of one report only go on a second row.
        var top = filters is null ? 40 : 72;
        var grid = Grids.Create(new Point(8, top), new Size(948, 480 - top));
        var totals = new Label
        {
            Location = new Point(8, 486), AutoSize = true, Font = new Font("Microsoft Sans Serif", 9F, FontStyle.Bold),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
        };

        void Reload()
        {
            UseWaitCursor = true;
            try
            {
                var report = load(DateOnly.FromDateTime(from.Value), DateOnly.FromDateTime(to.Value), filter.Text);
                grid.Columns.Clear();
                foreach (var column in report.Columns)
                {
                    var added = grid.Columns[grid.Columns.Add(column.Title, column.Title)];
                    added.Width = column.Width;
                    added.SortMode = DataGridViewColumnSortMode.NotSortable;
                    if (column.Money)
                    {
                        added.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    }
                }

                foreach (var row in report.Rows)
                {
                    grid.Rows.Add(row.Cast<object>().ToArray());
                }

                totals.Text = string.Join("    ", report.Totals);
            }
            finally
            {
                UseWaitCursor = false;
            }
        }

        var search = Grids.Button("&Atualizar", 586, 6, Reload);
        search.Visible = !loadAtOnce;
        AcceptButton = search;
        if (period)
        {
            Controls.AddRange([Grids.Caption("De:", 10, 11), from, Grids.Caption("até", 146, 11), to]);
        }

        if (text)
        {
            Controls.AddRange([Grids.Caption("Nome:", 286, 11), filter]);
        }

        var print = Grids.Button("&Imprimir", 8, 508, () =>
        {
            if (!permissions.Print)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            var period1 = period ? $" - {from.Value:dd/MM/yyyy} a {to.Value:dd/MM/yyyy}" : "";
            Grids.Print(this, grid, title + period1, totals.Text);
        });
        var export = Grids.Button("Exportar &CSV", 114, 508, () => Grids.Export(this, grid, "relatorio"));
        print.Anchor = export.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
        Controls.AddRange([search, grid, totals, print, export]);
        var x = 10;
        foreach (var control in filters ?? [])
        {
            control.Location = new Point(x, control is Label ? 43 : 40);
            x += control.PreferredSize.Width > control.Width && control is Label ? control.PreferredSize.Width + 4 : control.Width + 12;
            Controls.Add(control);
        }
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
            }
            else if (loadAtOnce)
            {
                Reload();
            }
        };
    }
}
