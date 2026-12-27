using System.Globalization;
using A1.Core.Stock;
using A1.Desktop.Common;

namespace A1.Desktop.Stock;

/// <summary>
/// The stock manager (VB6 formEstoqueGerenciador). Also used to pick a product for the kardex and movements.
/// </summary>
internal sealed class StockManagerForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");
    private readonly DataGridView _grid = Grids.Create(
        new Point(8, 40), new Size(868, 440),
        ("ID", 70), ("Referência", 110), ("Descrição", 370), ("Un.", 40), ("Saldo", 80), ("Custo", 90), ("Preço", 90));

    public StockManagerForm(Services services, bool picking = false)
    {
        var stock = services.Stock;
        var permissions = services.Permissions.For("formEstoqueGerenciador");
        Text = picking ? "Consultar Produto" : "Estoque - Gerenciador";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(884, 520);
        StartPosition = FormStartPosition.CenterParent;

        var column = new ComboBox { Location = new Point(48, 8), Width = 90, DropDownStyle = ComboBoxStyle.DropDownList };
        column.Items.AddRange(["Descricao", "Referencia", "Preco"]);
        column.SelectedIndex = 0;
        var text = new TextBox { Location = new Point(144, 8), Width = 200 };
        var group = Grids.Combo(new Point(394, 8), 130);
        var subgroup = Grids.Combo(new Point(592, 8), 130);
        var count = new ComboBox { Location = new Point(726, 8), Width = 70, DropDownStyle = ComboBoxStyle.DropDownList };
        count.Items.AddRange(["100", "500", "1000", "Todos"]);
        count.SelectedIndex = 0;
        var total = new Label
        {
            Location = new Point(8, 492), AutoSize = true, Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
        };

        void Reload()
        {
            var found = stock.Products(new StockFilter(
                text.Text, column.Text, Grids.Id(group), Grids.Id(subgroup),
                int.TryParse(count.Text, out var limit) ? limit : 0));
            _grid.Rows.Clear();
            foreach (var product in found)
            {
                var index = _grid.Rows.Add(
                    product.Id.ToString("00000000", CultureInfo.InvariantCulture), product.Reference,
                    product.Description, product.Unit, product.Balance.ToString("#,##0.000", Brazil),
                    product.Cost.ToString("#,##0.00", Brazil), product.Price.ToString("#,##0.00", Brazil));
                _grid.Rows[index].Tag = product;
                if (product.Balance < 0)
                {
                    _grid.Rows[index].DefaultCellStyle.ForeColor = Color.Red;
                }
            }

            total.Text = $"Registros: {found.Count}";
        }

        var search = Grids.Button("&Atualizar", 802, 6, Reload, 74);
        AcceptButton = search;
        Controls.AddRange(
        [
            Grids.Caption("Filtro:", 8, 11), column, text, Grids.Caption("Grupo:", 352, 11), group,
            Grids.Caption("Subgrupo:", 530, 11), subgroup, count, search, _grid, total,
        ]);

        void Choose()
        {
            if (_grid.CurrentRow?.Tag is not StockProduct product)
            {
                return;
            }

            if (picking)
            {
                Chosen = product;
                DialogResult = DialogResult.OK;
            }
            else
            {
                using var kardex = new KardexForm(services, product);
                kardex.ShowDialog(this);
            }
        }

        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                Choose();
            }
        };
        var x = 120;
        foreach (var button in picking
            ? [Grids.Button("&Selecionar", x, 488, Choose)]
            : new[]
            {
                Grids.Button("&Kardex", x, 488, Choose),
                Grids.Button("&Imprimir", x + 106, 488, () =>
                {
                    if (permissions.Print)
                    {
                        Grids.Print(this, _grid, "Estoque - Posição", total.Text);
                    }
                    else
                    {
                        Messages.Error("Acesso NEGADO!");
                    }
                }),
                Grids.Button("Exportar &CSV", x + 212, 488, () => Grids.Export(this, _grid, "estoque")),
            })
        {
            button.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            Controls.Add(button);
        }

        Shown += (_, _) =>
        {
            if (!picking && !permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Grids.Fill(group, stock.Groups());
            Grids.Fill(subgroup, stock.Subgroups());
            Reload();
            text.Focus();
        };
    }

    public StockProduct? Chosen { get; private set; }
}
