using System.Globalization;
using A1.Core.Invoicing;
using A1.Core.Payroll;
using A1.Desktop.Common;

namespace A1.Desktop.Payroll;

/// <summary>Credits and debits of an employee in a month (VB6 formRHFuncionarioFolhadePagamento).</summary>
internal sealed class PayrollForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public PayrollForm(Services services)
    {
        var payroll = services.Payroll;
        var permissions = services.Permissions.For("formRHFuncionarioFolhadePagamento");
        Text = "RH - Folha de Pagamento";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(640, 470);

        var employee = Grids.Combo(new Point(90, 8), 340);
        var month = new MaskedTextBox("00/0000")
        {
            Location = new Point(520, 8), Width = 70, Text = DateTime.Today.ToString("MM/yyyy", CultureInfo.InvariantCulture),
        };
        var grid = Grids.Create(
            new Point(8, 40), new Size(624, 290), ("Descrição", 390), ("Crédito", 100), ("Débito", 100));
        var description = new TextBox { Location = new Point(90, 370), Width = 300, MaxLength = 100 };
        var value = new NumericUpDown
        {
            Location = new Point(440, 370), Width = 100, DecimalPlaces = 2, Maximum = 9999999, ThousandsSeparator = true,
        };
        var kind = new ComboBox { Location = new Point(546, 370), Width = 86, DropDownStyle = ComboBoxStyle.DropDownList };
        kind.Items.AddRange(["Crédito", "Débito"]);
        kind.SelectedIndex = 0;
        var totals = new Label
        {
            Location = new Point(8, 340), AutoSize = true, Font = new Font("Microsoft Sans Serif", 9F, FontStyle.Bold),
        };
        var editing = 0;

        static string Money(decimal amount) => amount.ToString("#,##0.00", Brazil);
        string Period() => month.Text.Replace(" ", "");

        void Clear()
        {
            editing = 0;
            description.Clear();
            value.Value = 0;
            kind.SelectedIndex = 0;
        }

        void Reload()
        {
            Clear();
            grid.Rows.Clear();
            var id = Grids.Id(employee);
            var lines = id == 0 ? [] : payroll.Lines(id, Period());
            foreach (var line in lines)
            {
                var row = grid.Rows.Add(
                    line.Description, line.Credit ? Money(line.Value) : "", line.Credit ? "" : Money(line.Value));
                grid.Rows[row].Tag = line;
            }

            var credit = lines.Where(l => l.Credit).Sum(l => l.Value);
            var debit = lines.Where(l => !l.Credit).Sum(l => l.Value);
            totals.Text = $"Créditos: {Money(credit)}    Débitos: {Money(debit)}    Líquido: {Money(credit - debit)}";
        }

        void Guard(bool allowed, Action action)
        {
            if (!allowed)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            try
            {
                action();
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        }

        void Save() => Guard(editing == 0 ? permissions.Create : permissions.Edit, () =>
        {
            payroll.Save(
                Grids.Id(employee), Period(),
                new PayrollLine(editing, description.Text, value.Value, kind.SelectedIndex == 0));
            Reload();
        });

        void Delete() => Guard(permissions.Delete, () =>
        {
            if (grid.CurrentRow?.Tag is PayrollLine line && Messages.Confirm("Deseja realmente EXCLUIR esse registro?"))
            {
                payroll.Delete(line.Id);
                Reload();
            }
        });

        void Print() => Guard(permissions.Print, () => Grids.Print(
            this, grid, $"Folha de Pagamento - {employee.Text} - {Period()}", totals.Text, "",
            "Assinatura: ________________________________________"));

        Controls.AddRange(
        [
            Grids.Caption("Funcionário:", 8, 11), employee, Grids.Caption("Mês/Ano:", 452, 11), month, grid, totals,
            Grids.Caption("Descrição:", 8, 373), description, Grids.Caption("Valor:", 402, 373), value, kind,
            Grids.Button("&Gravar", 90, 410, Save), Grids.Button("&Novo", 196, 410, Clear),
            Grids.Button("E&xcluir", 302, 410, Delete), Grids.Button("&Imprimir", 408, 410, Print),
        ]);
        grid.CellClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && grid.Rows[e.RowIndex].Tag is PayrollLine line)
            {
                editing = line.Id;
                description.Text = line.Description;
                value.Value = Math.Clamp(line.Value, 0, value.Maximum);
                kind.SelectedIndex = line.Credit ? 0 : 1;
            }
        };
        employee.SelectedIndexChanged += (_, _) => Reload();
        month.Leave += (_, _) => Reload();
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Grids.Fill(employee, payroll.EmployeeNames());
        };
    }
}
