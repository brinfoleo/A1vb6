using System.Globalization;
using A1.Core.Invoicing;
using A1.Core.Payroll;
using A1.Desktop.Common;

namespace A1.Desktop.Payroll;

/// <summary>Commission of a seller, and its posting to the payroll (VB6 formRHFuncionarioComissao).</summary>
internal sealed class CommissionForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public CommissionForm(Services services)
    {
        var payroll = services.Payroll;
        var permissions = services.Permissions.For("formRHFuncionarioComissao");
        Text = "RH - Comissão";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(760, 500);

        var employee = Grids.Combo(new Point(90, 8), 320);
        var byDate = new RadioButton { Text = "Emissão de", Location = new Point(8, 36), AutoSize = true, Checked = true };
        var from = new DateTimePicker { Location = new Point(100, 36), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(226, 36), Width = 100, Format = DateTimePickerFormat.Short };
        var today = DateTime.Today;
        from.Value = new DateTime(today.Year, today.Month, 1);
        var byNumber = new RadioButton { Text = "NF de", Location = new Point(350, 36), AutoSize = true };
        var first = new NumericUpDown { Location = new Point(416, 36), Width = 80, Maximum = 999999999 };
        var last = new NumericUpDown { Location = new Point(522, 36), Width = 80, Maximum = 999999999 };
        var fiscal = new CheckBox { Text = "Mov. fiscal", Location = new Point(440, 9), AutoSize = true, Checked = true };
        var financial = new CheckBox { Text = "Mov. financeiro", Location = new Point(540, 9), AutoSize = true, Checked = true };
        var grid = Grids.Create(
            new Point(8, 68), new Size(744, 350),
            ("NF", 80), ("Emissão", 80), ("Cliente", 350), ("Produtos", 100), ("Comissão", 100));
        var totals = new Label
        {
            Location = new Point(8, 428), AutoSize = true, Font = new Font("Microsoft Sans Serif", 9F, FontStyle.Bold),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
        };
        var month = new MaskedTextBox("00/0000")
        {
            Location = new Point(200, 463), Width = 70, Text = today.ToString("MM/yyyy", CultureInfo.InvariantCulture),
        };
        var commission = 0M;
        IReadOnlyList<CommissionInvoice> found = [];

        static string Money(decimal amount) => amount.ToString("#,##0.00", Brazil);

        void Forget()
        {
            (commission, found) = (0, []);
            grid.Rows.Clear();
            totals.Text = "";
        }

        void Calculate()
        {
            Forget();
            if (Grids.Id(employee) == 0)
            {
                Messages.Info("Selecione um funcionário.");
                return;
            }

            UseWaitCursor = true;
            try
            {
                found = payroll.Commission(new CommissionFilter(
                    Grids.Id(employee), byNumber.Checked ? (int)first.Value : null,
                    byNumber.Checked ? (int)last.Value : null, DateOnly.FromDateTime(from.Value),
                    DateOnly.FromDateTime(to.Value), fiscal.Checked, financial.Checked));
            }
            finally
            {
                UseWaitCursor = false;
            }

            foreach (var invoice in found)
            {
                grid.Rows.Add(
                    invoice.Number, invoice.Date, invoice.Customer, Money(invoice.Products), Money(invoice.Commission));
            }

            commission = Math.Round(found.Sum(i => i.Commission), 2, MidpointRounding.AwayFromZero);
            totals.Text = $"{found.Count} nota(s)    Produtos: {Money(found.Sum(i => i.Products))}    " +
                $"Comissão: {Money(commission)}";
        }

        void Post()
        {
            if (!permissions.Create)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            if (commission <= 0 ||
                !Messages.Confirm($"Lançar {Money(commission)} de comissão na folha de {month.Text}?"))
            {
                return;
            }

            try
            {
                payroll.Save(
                    Grids.Id(employee), month.Text.Replace(" ", ""),
                    new PayrollLine(
                        0, $"COMISSAO {found.Count} NOTA(S) {found[0].Number} A {found[^1].Number}", commission, true),
                    DateTime.Now.ToString("yyMMddHHmmss", CultureInfo.InvariantCulture));
                Messages.Info("Comissão lançada.");
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        }

        var post = Grids.Button("&Lançar na folha", 8, 460, Post, 120);
        var print = Grids.Button("&Imprimir", 290, 460, () => Grids.Print(this, grid, $"Comissão - {employee.Text}", totals.Text));
        post.Anchor = print.Anchor = month.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
        Controls.AddRange(
        [
            Grids.Caption("Funcionário:", 8, 11), employee, fiscal, financial, byDate, from,
            Grids.Caption("até", 204, 39), to, byNumber, first, Grids.Caption("até", 500, 39), last,
            Grids.Button("&Calcular", 652, 33, Calculate), grid, totals, post,
            Grids.Caption("Mês:", 162, 466), month, print,
        ]);

        // A total belongs to one seller and period: changing either discards it.
        employee.SelectedIndexChanged += (_, _) => Forget();
        from.ValueChanged += (_, _) => Forget();
        to.ValueChanged += (_, _) => Forget();
        first.ValueChanged += (_, _) => Forget();
        last.ValueChanged += (_, _) => Forget();
        byDate.CheckedChanged += (_, _) => Forget();
        fiscal.CheckedChanged += (_, _) => Forget();
        financial.CheckedChanged += (_, _) => Forget();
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
