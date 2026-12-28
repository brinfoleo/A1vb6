using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>A manual entry on an account (VB6 formFinanceiroContaMov).</summary>
internal sealed class AccountEntryForm : Form
{
    public AccountEntryForm(Services services)
    {
        var titles = services.Titles;
        var permissions = services.Permissions.For("formFinanceiroContaExtrato");
        Text = "Movimento de Conta";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(420, 210);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;

        var account = Grids.Combo(new Point(100, 10), 300);
        var credit = new RadioButton { Text = "Crédito", Location = new Point(100, 40), AutoSize = true };
        var debit = new RadioButton { Text = "Débito", Location = new Point(190, 40), AutoSize = true };
        var document = new TextBox { Location = new Point(100, 68), Width = 140, MaxLength = 30 };
        var date = new DateTimePicker { Location = new Point(300, 68), Width = 100, Format = DateTimePickerFormat.Short };
        var description = new TextBox { Location = new Point(100, 96), Width = 300, MaxLength = 250 };
        var value = new NumericUpDown
        {
            Location = new Point(100, 124), Width = 120, DecimalPlaces = 2, Maximum = 999999999,
            ThousandsSeparator = true, TextAlign = HorizontalAlignment.Right,
        };
        credit.CheckedChanged += (_, _) => value.ForeColor = credit.Checked ? Color.Blue : Color.Red;

        void Clear()
        {
            account.SelectedIndex = -1;
            credit.Checked = debit.Checked = false;
            document.Text = description.Text = "";
            date.Value = DateTime.Today;
            value.Value = 0;
            value.ForeColor = SystemColors.WindowText;
        }

        void Save()
        {
            var problem = !permissions.Create ? "Acesso NEGADO!"
                : Grids.Id(account) == 0 ? "Selecione uma conta!"
                : !credit.Checked && !debit.Checked ? "Selecione opção: CRÉDITO ou DÉBITO"
                : value.Value <= 0 ? "Informe um VALOR valido!"
                : "";
            if (problem != "")
            {
                Messages.Info(problem);
                return;
            }

            try
            {
                titles.Post(Grids.Id(account), credit.Checked, DateOnly.FromDateTime(date.Value), document.Text,
                    description.Text, value.Value);
                Messages.Info("Registro gravado com sucesso!");
                Clear();
            }
            catch (IssueException failure)
            {
                Messages.Info(failure.Message);
            }
        }

        Controls.AddRange(
        [
            Grids.Caption("Conta:", 10, 13), account, credit, debit, Grids.Caption("Documento:", 10, 71), document,
            Grids.Caption("Data:", 260, 71), date, Grids.Caption("Descrição:", 10, 99), description,
            Grids.Caption("Valor:", 10, 127), value, Grids.Button("&Gravar", 300, 165, Save),
        ]);
        Shown += (_, _) =>
        {
            Grids.Fill(account, titles.Lists().Accounts);
            Clear();
        };
    }
}
