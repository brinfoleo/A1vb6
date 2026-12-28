using System.Globalization;
using A1.Core.Invoicing;
using A1.Core.Sales;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>"Consultar NFe" (VB6 formFaturamentoNFeConsulta): type the number, see the invoice on screen.</summary>
internal sealed class NfeQueryForm : Form
{
    public NfeQueryForm(Services services)
    {
        var permissions = services.Permissions.For("formFaturamentoNFeConsulta");
        Text = "Faturamento - Consulta NFe";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(300, 100);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;

        var number = new TextBox { Location = new Point(120, 18), Width = 120, MaxLength = 9 };
        number.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);

        void Find()
        {
            if (!int.TryParse(number.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var wanted))
            {
                return;
            }

            try
            {
                if (services.Invoices.FindByNumber(wanted) is not { } found)
                {
                    Messages.Info("Nota Fiscal não localizada!");
                    return;
                }

                // As VB6: without the setting, a seller only sees their own invoices.
                var user = services.PreSales.Seller();
                if (!user.IsSuperUser && !services.PreSales.Settings().SeeOtherReps
                    && PreSaleRules.EmployeeCode(user.UserName) != found.SellerId)
                {
                    var seller = services.Payroll.EmployeeNames().FirstOrDefault(e => e.Id == found.SellerId)?.Text;
                    Messages.Info($"Somente sera permitido visualizar os dados da NF-e pelo seu emissor ({seller})!");
                    return;
                }

                InvoiceActions.PrintDanfe(this, services, found.AccessKey, onScreen: true);
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        }

        var search = Grids.Button("&Consultar", 140, 55, Find);
        Controls.AddRange([Grids.Caption("Numero da NFe:", 20, 21), number, search]);
        AcceptButton = search;
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            number.Focus();
        };
    }
}
