using System.Drawing.Printing;
using System.Globalization;
using A1.Core.Finance;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>Draws a bank slip on A4: the payer's receipt, a control stub and the clearing slip.</summary>
internal static class BoletoPrinter
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    // The right edge of the slip on the 210 mm sheet, clear of what desktop printers cannot reach.
    private const float Right = 195;

    public static void Preview(IWin32Window owner, BoletoData data, BoletoCodes codes)
    {
        using var document = Document(data, codes);
        Common.Preview.Show(owner, document);
    }

    public static PrintDocument Document(BoletoData data, BoletoCodes codes) => Document([(data, codes)]);

    /// <summary>One print job with a sheet for each slip.</summary>
    public static PrintDocument Document(IReadOnlyList<(BoletoData Data, BoletoCodes Codes)> slips)
    {
        var document = new PrintDocument { DocumentName = "Boleto_" + slips[0].Data.Number.Replace('/', '-') };
        // Each slip needs a sheet of its own, even on a printer set to use both sides.
        document.PrinterSettings.Duplex = Duplex.Simplex;
        var next = 0;
        document.BeginPrint += (_, _) => next = 0;
        document.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
        document.OriginAtMargins = false;
        document.PrintPage += (_, e) =>
        {
            var graphics = e.Graphics!;
            graphics.PageUnit = GraphicsUnit.Millimeter;
            // A printer starts drawing at its own margin, not at the edge of the sheet; the preview starts at the edge.
            if (!document.PrintController.IsPreview)
            {
                // The margins are given in hundredths of an inch.
                graphics.TranslateTransform(-e.PageSettings.HardMarginX * 0.254F, -e.PageSettings.HardMarginY * 0.254F);
            }

            var (data, codes) = slips[next++];
            Draw(graphics, data, codes);
            e.HasMorePages = next < slips.Count;
        };
        return document;
    }

    /// <summary>Draws the page; all measures are in millimetres.</summary>
    public static void Draw(Graphics graphics, BoletoData data, BoletoCodes codes)
    {
        Section(graphics, data, codes, 8, "Recibo do Sacado", withBars: false);
        Cut(graphics, 96);
        Section(graphics, data, codes, 97, "Controle do Cedente", withBars: false);
        Cut(graphics, 185);
        Section(graphics, data, codes, 186, "Ficha de Compensação", withBars: true);
    }

    private static void Cut(Graphics graphics, float y)
    {
        using var pen = new Pen(Color.Gray, 0.1F) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash };
        graphics.DrawLine(pen, 10, y, Right, y);
    }

    private static void Section(
        Graphics graphics, BoletoData data, BoletoCodes codes, float top, string title, bool withBars)
    {
        using var label = new Font("Arial", 6);
        using var value = new Font("Arial", 8, FontStyle.Bold);
        using var large = new Font("Arial", 11, FontStyle.Bold);
        using var pen = new Pen(Color.Black, 0.2F);
        static string Money(decimal amount) => amount == 0 ? "" : amount.ToString("#,##0.00", Brazil);
        static string Day(DateOnly date) => date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

        void Box(float x, float y, float width, float height, string caption, string text, bool right = false)
        {
            graphics.DrawRectangle(pen, x, y, width, height);
            graphics.DrawString(caption, label, Brushes.Black, x + 0.5F, y + 0.3F);
            using var format = new StringFormat { Alignment = right ? StringAlignment.Far : StringAlignment.Near };
            graphics.DrawString(text, value, Brushes.Black, new RectangleF(x + 0.5F, y + 3, width - 1, height - 3), format);
        }

        graphics.DrawString(data.BankName, large, Brushes.Black, 10, top);
        graphics.DrawString(BoletoRules.BankHeading(data.BankCode), large, Brushes.Black, 58, top);
        // The digitable line ends at the right edge, in a smaller type if it would not fit.
        var line = BoletoRules.FormatLine(codes.DigitableLine);
        const float Space = Right - 80;
        var width = graphics.MeasureString(line, large).Width;
        using var fitted = new Font("Arial", width > Space ? 11 * Space / width : 11, FontStyle.Bold);
        using var toRight = new StringFormat { Alignment = StringAlignment.Far, FormatFlags = StringFormatFlags.NoWrap };
        graphics.DrawString(line, fitted, Brushes.Black, new RectangleF(80, top, Space, 6), toRight);

        var account = data.Account;
        var agency = account.Agency + (account.AgencyDigit == "" ? "" : "-" + account.AgencyDigit) + " / " +
            account.Account + (account.AccountDigit == "" ? "" : "-" + account.AccountDigit);
        var y = top + 6;
        const float Row = 7.5F;
        Box(10, y, 135, Row, "Local de pagamento", "QUALQUER BANCO ATÉ O VENCIMENTO");
        Box(145, y, 50, Row, "Vencimento", Day(data.Due), true);
        y += Row;
        Box(10, y, 135, Row, "Cedente", $"{data.CompanyName}   CNPJ {data.CompanyTaxId}");
        Box(145, y, 50, Row, "Agência / Código cedente", agency, true);
        y += Row;
        Box(10, y, 30, Row, "Data do documento", Day(data.Issued));
        Box(40, y, 40, Row, "Nº do documento", data.Number);
        Box(80, y, 20, Row, "Espécie doc.", "DM");
        Box(100, y, 15, Row, "Aceite", "N");
        Box(115, y, 30, Row, "Data do processamento", Day(DateOnly.FromDateTime(DateTime.Today)));
        Box(145, y, 50, Row, "Nosso número", codes.BankNumber, true);
        y += Row;
        Box(10, y, 40, Row, "Uso do banco", "");
        Box(50, y, 30, Row, "Carteira", $"{account.Wallet} {account.Variation}".Trim());
        Box(80, y, 20, Row, "Espécie", "R$");
        Box(100, y, 22.5F, Row, "Quantidade", "");
        Box(122.5F, y, 22.5F, Row, "Valor", "");
        Box(145, y, 50, Row, "(=) Valor do documento", Money(data.Value), true);
        y += Row;

        var interest = BoletoRules.Rate(data.Interest);
        var fine = BoletoRules.Rate(data.Fine);
        var instructions = string.Join("\n", new[]
        {
            fine == 0 ? "" : $"Multa: {data.Fine}% ou R$ {Money(Math.Round(data.Value * fine / 100, 2))}",
            interest == 0 ? "" : $"Mora diária: {data.Interest}% ou R$ {Money(Math.Round(data.Value * interest / 100, 2))}",
            data.ProtestDays == 0 ? "" : $"Dias para protesto: {data.ProtestDays}",
            data.Note1, data.Note2, data.Note3,
        }.Where(t => t.Trim() != ""));
        Box(10, y, 135, Row * 5, "Instruções", instructions);
        Box(145, y, 50, Row, "(-) Desconto / Abatimento", Money(data.Rebate), true);
        Box(145, y + Row, 50, Row, "(-) Outras deduções", Money(data.Deduction), true);
        Box(145, y + (Row * 2), 50, Row, "(+) Juros / Multa", Money(data.LateCharges), true);
        Box(145, y + (Row * 3), 50, Row, "(+) Outros acréscimos", Money(data.Addition), true);
        Box(145, y + (Row * 4), 50, Row, "(=) Valor cobrado", Money(data.Charged), true);
        y += Row * 5;

        var payer = data.Payer;
        Box(10, y, 185, 12, "Sacado",
            $"{payer.Name}   {payer.TaxId}\n{payer.Street} {payer.District} {payer.City}/{payer.State} {payer.PostCode}");
        y += 12;
        graphics.DrawString($"{title} - Autenticação mecânica", label, Brushes.Black, 145, y + 0.5F);

        if (withBars)
        {
            // 103 mm by 13 mm, the size FEBRABAN asks for.
            var widths = BoletoRules.Bars(codes.Barcode);
            var unit = 103F / widths.Sum();
            float x = 12;
            for (var i = 0; i < widths.Count; i++)
            {
                if (i % 2 == 0)
                {
                    graphics.FillRectangle(Brushes.Black, x, y + 4, widths[i] * unit, 13);
                }

                x += widths[i] * unit;
            }
        }
    }
}
