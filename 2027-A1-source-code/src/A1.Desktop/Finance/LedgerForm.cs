using System.Globalization;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>The cash book: entries of an account and manual posting (VB6 formFinanceiroContaExtrato/ContaMov).</summary>
internal sealed class LedgerForm : Form
{
    public LedgerForm(Services services)
    {
        var titles = services.Titles;
        var permissions = services.Permissions.For("formFinanceiroContaExtrato");
        var posting = services.Permissions.For("formFinanceiroContaExtrato");
        Text = "Extrato de Conta";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(840, 520);

        var account = Grids.Combo(new Point(60, 8), 260);
        var from = new DateTimePicker { Location = new Point(360, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(490, 8), Width = 100, Format = DateTimePickerFormat.Short };
        from.Value = DateTime.Today.AddDays(-30);
        var grid = Grids.Create(
            new Point(8, 40), new Size(824, 440),
            ("Data", 75), ("Documento", 100), ("Descrição", 350), ("Crédito", 90), ("Débito", 90), ("Saldo", 95));

        void Reload()
        {
            grid.Rows.Clear();
            var id = Grids.Id(account);
            if (id == 0)
            {
                return;
            }

            foreach (var entry in titles.Ledger(id, DateOnly.FromDateTime(from.Value), DateOnly.FromDateTime(to.Value)))
            {
                var row = grid.Rows.Add(
                    entry.Date, entry.Document, entry.Description, entry.Credit ? entry.Value : "",
                    entry.Credit ? "" : entry.Value, entry.Balance);
                grid.Rows[row].DefaultCellStyle.ForeColor = entry.Credit ? Color.Blue : Color.Red;
            }
        }

        void Post()
        {
            if (!posting.Create)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            if (Grids.Id(account) == 0)
            {
                Messages.Info("Selecione uma conta.");
                return;
            }

            using var dialog = new Form
            {
                Text = "Lançamento de Conta", ClientSize = new Size(400, 170), Font = Font,
                StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false, MinimizeBox = false,
            };
            var credit = new RadioButton { Text = "Crédito", Location = new Point(100, 8), AutoSize = true, Checked = true };
            var debit = new RadioButton { Text = "Débito", Location = new Point(180, 8), AutoSize = true };
            var date = new DateTimePicker { Location = new Point(100, 34), Width = 100, Format = DateTimePickerFormat.Short };
            var document = new TextBox { Location = new Point(100, 60), Width = 140, MaxLength = 30 };
            var description = new TextBox { Location = new Point(100, 86), Width = 290, MaxLength = 250 };
            var value = new NumericUpDown
            {
                Location = new Point(100, 112), Width = 120, DecimalPlaces = 2, Maximum = 999999999,
                ThousandsSeparator = true,
            };
            var ok = new Button { Text = "&Lançar", DialogResult = DialogResult.OK, Location = new Point(310, 134), Size = new Size(80, 28) };
            dialog.Controls.AddRange(
            [
                credit, debit, Grids.Caption("Data:", 10, 38), date, Grids.Caption("Documento:", 10, 63), document,
                Grids.Caption("Descrição:", 10, 89), description, Grids.Caption("Valor:", 10, 115), value, ok,
            ]);
            if (dialog.ShowDialog(this) != DialogResult.OK)
            {
                return;
            }

            try
            {
                titles.Post(Grids.Id(account), credit.Checked, DateOnly.FromDateTime(date.Value), document.Text,
                    description.Text, value.Value);
                to.Value = to.Value < date.Value ? date.Value : to.Value;
                Reload();
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        }

        Controls.AddRange(
        [
            Grids.Caption("Conta:", 8, 11), account, Grids.Caption("De:", 334, 11), from, Grids.Caption("até", 466, 11), to,
            Grids.Button("&Atualizar", 600, 6, Reload), grid, Grids.Button("&Lançamento...", 8, 486, Post, 110),
            Grids.Button("&Imprimir", 124, 486, () => Grids.Print(this, grid, $"Extrato - {account.Text}")),
            Grids.Button("Exportar &CSV", 230, 486, () => Grids.Export(this, grid, "extrato")),
        ]);
        account.SelectedIndexChanged += (_, _) => Reload();
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Grids.Fill(account, titles.Lists().Accounts);
        };
    }
}
