using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>Disables unused invoice numbers (VB6 formFaturamentoNFeInutilizarNumero).</summary>
internal sealed class DisableNumbersForm : Form
{
    public DisableNumbersForm(Services services)
    {
        var permissions = services.Permissions.For("formFaturamentoNFeInutilizarNumero");
        Text = "Inutilizar Número de NF-e";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(440, 250);

        var type = new ComboBox
        {
            Location = new Point(96, 10), Width = 330, DropDownStyle = ComboBoxStyle.DropDownList,
            DisplayMember = nameof(LookupItem.Text),
        };
        var first = new NumericUpDown { Location = new Point(96, 38), Width = 110, Maximum = 999999999 };
        var last = new NumericUpDown { Location = new Point(316, 38), Width = 110, Maximum = 999999999 };
        var date = new DateTimePicker { Location = new Point(96, 66), Width = 110, Format = DateTimePickerFormat.Short };
        var reason = new TextBox { Location = new Point(96, 94), Size = new Size(330, 100), Multiline = true, MaxLength = 255 };
        var run = new Button { Text = "&Inutilizar", Location = new Point(316, 206), Size = new Size(110, 30) };
        Label Caption(string text, int x, int y) => new() { Text = text, Location = new Point(x, y), AutoSize = true };
        Controls.AddRange(
        [
            Caption("Tipo de NF:", 8, 13), type, Caption("Número inicial:", 8, 41), first,
            Caption("Número final:", 228, 41), last, Caption("Data:", 8, 69), date,
            Caption("Justificativa:", 8, 97), reason, run,
        ]);

        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            foreach (var item in services.Issue.InvoiceTypes())
            {
                type.Items.Add(item);
            }
        };
        run.Click += (_, _) =>
        {
            if (!permissions.Create)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            if (type.SelectedItem is not LookupItem chosen)
            {
                Messages.Info("Selecione o Tipo de Nota Fiscal!");
                return;
            }

            if (!Messages.Confirm(
                $"Após esta solicitação não haverá possibilidade de utilizar os números {first.Value} a {last.Value}. Continuar?"))
            {
                return;
            }

            try
            {
                var file = services.InvoiceEvents.Disable(
                    chosen.Id, (int)first.Value, (int)last.Value, DateOnly.FromDateTime(date.Value), reason.Text);
                Messages.Info("Números registrados. Salve o arquivo na pasta de envio do UniNFe.");
                Prompts.SaveText(this, file.Name, file.Lines);
                reason.Clear();
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        };
    }
}
