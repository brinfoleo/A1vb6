using A1.Core.Common;
using A1.Core.Sales;
using A1.Desktop.Common;

namespace A1.Desktop.Sales;

/// <summary>The instalments of a pre-sale, migrated from the VB6 formFaturamentoPVPagamento.</summary>
internal sealed class InstalmentsForm : Form
{
    private readonly DataGridView _grid = new()
    {
        Location = new Point(8, 8), Size = new Size(344, 220), AllowUserToAddRows = false,
        AllowUserToDeleteRows = false, RowHeadersVisible = false,
    };

    public InstalmentsForm(IReadOnlyList<Instalment> instalments, decimal total, int decimals, bool editable)
    {
        Result = [.. instalments];
        Text = "Parcelas";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(360, 270);

        _grid.Columns.Add("number", "Parcela");
        _grid.Columns.Add("due", "Vencimento");
        _grid.Columns.Add("value", "Valor");
        _grid.Columns[0].ReadOnly = _grid.Columns[1].ReadOnly = true;
        _grid.Columns[2].ReadOnly = !editable;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        foreach (var i in instalments)
        {
            _grid.Rows.Add(i.Number + 1, i.DueDate.ToString("dd/MM/yyyy"), MoneyText.Format(i.Value));
        }

        var done = new Button { Text = "&Concluído", Location = new Point(152, 234), Size = new Size(96, 28) };
        var cancel = new Button
        {
            Text = "Cancelar", Location = new Point(256, 234), Size = new Size(96, 28), DialogResult = DialogResult.Cancel,
        };
        done.Click += (_, _) => Conclude(total, decimals, editable);
        CancelButton = cancel;
        Controls.AddRange([_grid, done, cancel]);
    }

    public List<Instalment> Result { get; private set; }

    private void Conclude(decimal total, int decimals, bool editable)
    {
        if (!editable)
        {
            DialogResult = DialogResult.Cancel;
            return;
        }

        _grid.EndEdit();
        var values = new List<Instalment>(Result.Count);
        for (var i = 0; i < Result.Count; i++)
        {
            if (!MoneyText.TryParse(Convert.ToString(_grid.Rows[i].Cells[2].Value) ?? "", out var value) || value <= 0)
            {
                Messages.Info("O valor da parcela não pode ser zerado!");
                return;
            }

            values.Add(Result[i] with { Value = PreSaleRules.Round(value, decimals) });
        }

        if (values.Sum(v => v.Value) != PreSaleRules.Round(total, decimals))
        {
            Messages.Info("Valor divergente do total da Pre-Venda!");
            return;
        }

        Result = values;
        DialogResult = DialogResult.OK;
    }
}
