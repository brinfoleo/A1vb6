using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>The IBS and CBS percentages, which the VB6 screen does not have.</summary>
internal sealed partial class CompanyForm
{
    private TextBox[] _taxRates = [];

    // Call before MapFields, which maps the boxes to the columns named after them.
    private void AddTaxRates()
    {
        // The designer positions may have been scaled; the PIS box, 53 wide, gives the factor.
        var scale = txtPISAliquota.Width / 53f;
        TextBox Add(string column, string caption, int x, int y)
        {
            var label = new Label
            {
                Text = caption, TextAlign = ContentAlignment.TopRight,
                Location = new Point((int)(x * scale), (int)((y + 4) * scale)),
                Size = new Size((int)(112 * scale), (int)(15 * scale)),
            };
            var box = new TextBox
            {
                Name = "txt" + column, MaxLength = 7,
                Location = new Point((int)((x + 116) * scale), (int)(y * scale)), Size = txtPISAliquota.Size,
            };
            documentsGroup.Controls.AddRange([label, box]);
            return box;
        }

        _taxRates =
        [
            Add(IbsCbsRates.StateColumn, "IBS Estadual(%):", 166, 172),
            Add(IbsCbsRates.CityColumn, "IBS Municipal(%):", 166, 204),
            Add(IbsCbsRates.CbsColumn, "CBS(%):", 345, 172),
        ];
        DecimalOnly(_taxRates);
    }

    private void PrepareTaxRateColumns()
    {
        try
        {
            Services.CompanyRateColumns.Ensure();
        }
        catch (MySqlConnector.MySqlException e)
        {
            Unmap(_taxRates);
            foreach (var box in _taxRates)
            {
                box.Visible = false;
            }

            Messages.Info($"Não foi possível criar as colunas das alíquotas de IBS e CBS no banco de dados.\n{e.Message}");
        }
    }

    // A company with nothing registered shows the rates that are being used.
    private void ShowTaxRates(IReadOnlyDictionary<string, string> row)
    {
        var rates = IbsCbsRates.From(new NfeRow(row.ToDictionary(c => c.Key, c => (string?)c.Value, StringComparer.OrdinalIgnoreCase)));
        foreach (var (box, rate) in _taxRates.Zip(new[] { rates.State, rates.City, rates.Cbs }))
        {
            box.Text = rate.ToString("0.00##", System.Globalization.CultureInfo.GetCultureInfo("pt-BR"));
        }
    }

    private string? TaxRateProblem() => _taxRates.Any(box =>
        !MoneyText.TryParse(box.Text, out var rate) || rate is < 0 or > 100)
        ? "Alíquota de IBS ou CBS inválida." : null;
}
