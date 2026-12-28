using System.Globalization;
using A1.Core.Common;
using A1.Core.Stock;
using A1.Desktop.Common;

namespace A1.Desktop.Stock;

/// <summary>The movements of a product (VB6 formEstoqueKardex).</summary>
internal sealed class KardexForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    // Old rows hold "3,100" and newer ones "3.100": both are shown the Brazilian way.
    private static string Display(string stored, string format) =>
        MoneyText.TryParse(stored, out var value) ? value.ToString(format, Brazil) : stored;

    public KardexForm(Services services, StockProduct? initial = null)
    {
        var stock = services.Stock;
        var permissions = services.Permissions.For("formEstoqueKardex");
        Text = "Estoque - Kardex";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(964, 520);
        StartPosition = FormStartPosition.CenterParent;

        var product = initial;
        var description = new TextBox { Location = new Point(60, 8), Width = 420, ReadOnly = true };
        var from = new DateTimePicker { Location = new Point(626, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(756, 8), Width = 100, Format = DateTimePickerFormat.Short };
        from.Value = DateTime.Today.AddYears(-1);
        var balance = new Label
        {
            Location = new Point(760, 492), AutoSize = true, Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
            Font = new Font("Microsoft Sans Serif", 9F, FontStyle.Bold),
        };
        var grid = Grids.Create(
            new Point(8, 40), new Size(948, 440),
            ("Data", 70), ("Documento", 80), ("Movimento", 90), ("Quantidade", 75), ("Saldo", 75), ("Vl. Unit.", 70),
            ("Vl. Total", 80), ("Nome", 190), ("Obs", 200));

        void Reload()
        {
            grid.Rows.Clear();
            if (product is null)
            {
                return;
            }

            product = stock.Find(product.Id) ?? product;
            description.Text = $"{product.Id} - {product.Reference} {product.Description}";
            balance.Text = $"Saldo atual: {product.Balance.ToString("#,##0.000", Brazil)} {product.Unit}";
            foreach (var line in stock.Kardex(product.Id, DateOnly.FromDateTime(from.Value), DateOnly.FromDateTime(to.Value)))
            {
                grid.Rows.Add(
                    line.Date, line.Document, line.Movement, Display(line.Quantity, "#,##0.000"),
                    Display(line.Balance, "#,##0.000"), Display(line.UnitValue, "#,##0.00##"),
                    Display(line.Total, "#,##0.00"), line.Name, line.Notes);
            }
        }

        void Pick()
        {
            using var picker = new StockManagerForm(services, picking: true);
            if (picker.ShowDialog(this) == DialogResult.OK)
            {
                product = picker.Chosen;
                Reload();
            }
        }

        Controls.AddRange(
        [
            Grids.Caption("Produto:", 8, 11), description, Grids.Button("...", 486, 6, Pick, 30),
            Grids.Caption("Início:", 586, 11), from, Grids.Caption("até", 732, 11), to,
            Grids.Button("&Atualizar", 864, 6, Reload, 90), grid, balance,
        ]);
        var print = Grids.Button("&Imprimir", 8, 488, () =>
        {
            if (permissions.Print)
            {
                Grids.Print(this, grid, $"Kardex - {description.Text}", balance.Text);
            }
            else
            {
                Messages.Error("Acesso NEGADO!");
            }
        });
        var export = Grids.Button("Exportar &CSV", 114, 488, () => Grids.Export(this, grid, "kardex"));
        print.Anchor = export.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
        Controls.AddRange([print, export]);
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Reload();
        };
    }
}
