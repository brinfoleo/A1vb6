using System.Globalization;
using A1.Core.Invoicing;
using A1.Core.Stock;
using A1.Desktop.Common;

namespace A1.Desktop.Stock;

/// <summary>Manual entries and withdrawals (VB6 formEstoqueManutencao).</summary>
internal sealed class StockMovementForm : Form
{
    public StockMovementForm(Services services)
    {
        var stock = services.Stock;
        var permissions = services.Permissions.For("formEstoqueManutencao");
        Text = "Estoque - Manutenção";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(560, 330);
        var brazil = CultureInfo.GetCultureInfo("pt-BR");

        StockProduct? product = null;
        var type = Grids.Combo(new Point(100, 8), 260);
        var date = new DateTimePicker { Location = new Point(440, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var description = new TextBox { Location = new Point(100, 36), Width = 404, ReadOnly = true };
        var before = new TextBox { Location = new Point(100, 62), Width = 100, ReadOnly = true };
        var after = new TextBox { Location = new Point(440, 62), Width = 100, ReadOnly = true };
        NumericUpDown Number(int x, int y, int decimals) => new()
        {
            Location = new Point(x, y), Width = 100, DecimalPlaces = decimals, Maximum = 999999999,
            ThousandsSeparator = true,
        };
        var quantity = Number(100, 90, 3);
        var unitValue = Number(280, 90, 2);
        var total = Number(440, 90, 2);
        // The money figure typed last, and a flag so that a calculated figure is not taken as typed.
        var priceGiven = MovementField.UnitValue;
        var calculating = false;
        var document = new TextBox { Location = new Point(100, 118), Width = 120, MaxLength = 30 };
        var taxId = new TextBox { Location = new Point(440, 118), Width = 100, MaxLength = 20 };
        var name = new TextBox { Location = new Point(100, 144), Width = 440, MaxLength = 100 };
        var notes = new TextBox { Location = new Point(100, 170), Size = new Size(440, 100), Multiline = true };

        bool Adding() => type.Text.Contains("[SOMAR", StringComparison.Ordinal);

        void Show(NumericUpDown box, decimal value) => box.Value = Math.Clamp(value, 0, box.Maximum);

        void Calculate(MovementField edited)
        {
            if (calculating)
            {
                return;
            }

            calculating = true;
            // Reading Value takes in what is still being typed.
            var values = new MovementValues(quantity.Value, unitValue.Value, total.Value).After(edited, priceGiven);
            Show(quantity, values.Quantity);
            Show(unitValue, values.UnitValue);
            Show(total, values.Total);
            if (edited != MovementField.Quantity)
            {
                priceGiven = edited;
            }

            calculating = false;
            Recalculate();
        }

        void Recalculate()
        {
            before.Text = product?.Balance.ToString("#,##0.000", brazil) ?? "";
            after.Text = product is null || Grids.Id(type) == 0
                ? ""
                : (product.Balance + (Adding() ? quantity.Value : -quantity.Value)).ToString("#,##0.000", brazil);
        }

        void Pick()
        {
            using var picker = new StockManagerForm(services, picking: true);
            if (picker.ShowDialog(this) == DialogResult.OK && picker.Chosen is { } chosen)
            {
                product = chosen;
                description.Text = $"{chosen.Id} - {chosen.Reference} {chosen.Description}";
                // A total already typed is kept; otherwise the cost of the product is suggested.
                if (priceGiven == MovementField.Total && total.Value > 0)
                {
                    Recalculate();
                }
                else
                {
                    Show(unitValue, Math.Round(chosen.Cost, 2));
                    Calculate(MovementField.UnitValue);
                }
            }
        }

        void Clear()
        {
            product = null;
            description.Clear();
            document.Clear();
            name.Clear();
            taxId.Clear();
            notes.Clear();
            calculating = true;
            quantity.Value = unitValue.Value = total.Value = 0;
            calculating = false;
            priceGiven = MovementField.UnitValue;
            type.SelectedIndex = 0;
            Recalculate();
        }

        void Save()
        {
            if (!permissions.Create)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            try
            {
                var balance = stock.Move(new StockMovement(
                    product?.Id ?? 0, Grids.Id(type), DateOnly.FromDateTime(date.Value), document.Text, name.Text,
                    taxId.Text, quantity.Value, unitValue.Value, notes.Text) { Total = total.Value });
                Messages.Info($"Registro gravado com sucesso!\nNovo saldo: {balance.ToString("#,##0.000", brazil)}");
                Clear();
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        }

        Label C(string text, int x, int y) => Grids.Caption(text, x, y);
        Controls.AddRange(
        [
            C("Movimento:", 10, 11), type, C("Data:", 390, 11), date, C("Produto:", 10, 39), description,
            Grids.Button("...", 510, 34, Pick, 30), C("Saldo:", 10, 65), before, C("Saldo final:", 370, 65), after,
            C("Quantidade:", 10, 93), quantity, C("Valor unit.:", 210, 93), unitValue, C("Total:", 390, 93), total,
            C("Documento:", 10, 121), document, C("CNPJ/CPF:", 370, 121), taxId, C("Nome:", 10, 147), name,
            C("Obs:", 10, 173), notes, Grids.Button("&Salvar", 334, 290, Save), Grids.Button("&Cancelar", 440, 290, Clear),
        ]);
        type.SelectedIndexChanged += (_, _) => Recalculate();
        quantity.ValueChanged += (_, _) => Calculate(MovementField.Quantity);
        unitValue.ValueChanged += (_, _) => Calculate(MovementField.UnitValue);
        total.ValueChanged += (_, _) => Calculate(MovementField.Total);
        // Tab goes from the quantity to the total, the usual way of typing a movement.
        total.TabIndex = quantity.TabIndex + 1;
        unitValue.TabIndex = total.TabIndex + 1;
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Grids.Fill(type, stock.MovementTypes());
        };
    }
}
