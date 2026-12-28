using System.Drawing.Printing;
using A1.Core.Invoicing;

namespace A1.Desktop.Taxes;

/// <summary>
/// The tax registers of VB6 (rptListaTributosSaida): one line for each invoice, then the nominal values, the
/// deductions and the final values. A4 landscape, measures in millimetres.
/// </summary>
internal static class TaxReportPrinter
{
    private const float RowHeight = 3.6F, Lead = 48;

    public static PrintDocument Document(
        string title, string period, string company, string logoPath, IReadOnlyList<TaxLine> lines)
    {
        var columns = TaxColumns.All.Where(c => c.Paper > 0).ToList();
        var nominal = TaxFigures.Sum(lines.Select(l => l.Figures));
        var deductions = TaxFigures.Sum(lines.Select(l => l.Deduction));
        var totals = new[] { ("Valores nominais", nominal), ("Deduções", deductions), ("Valor final", nominal - deductions) };

        var document = new PrintDocument { DocumentName = title, OriginAtMargins = false };
        document.DefaultPageSettings.Landscape = true;
        document.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
        int next = 0, page = 0;
        document.BeginPrint += (_, _) => (next, page) = (0, 0);
        document.PrintPage += (_, e) =>
        {
            var g = e.Graphics!;
            g.PageUnit = GraphicsUnit.Millimeter;
            // A printer starts drawing at its own margin, not at the edge of the sheet; the preview starts at the edge.
            if (!document.PrintController.IsPreview)
            {
                g.TranslateTransform(-e.PageSettings.HardMarginX * 0.254F, -e.PageSettings.HardMarginY * 0.254F);
            }

            using var font = new Font("Arial", 6.5F);
            using var bold = new Font("Arial", 6.5F, FontStyle.Bold);
            using var heading = new Font("Arial", 12, FontStyle.Bold);
            using var right = new StringFormat(StringFormatFlags.NoWrap) { Alignment = StringAlignment.Far };
            using var left = new StringFormat(StringFormatFlags.NoWrap) { Trimming = StringTrimming.EllipsisCharacter };
            using var pen = new Pen(Color.Black, 0.2F);
            const float start = 8, bottom = 200;
            var width = Lead + columns.Sum(c => c.Paper);
            var x = start;
            var y = 8F;

            if (File.Exists(logoPath))
            {
                try
                {
                    using var logo = Image.FromFile(logoPath);
                    var scale = Math.Min(30F / logo.Width, 11F / logo.Height);
                    g.DrawImage(logo, start, y, logo.Width * scale, logo.Height * scale);
                    x += logo.Width * scale + 4;
                }
                catch (OutOfMemoryException)
                {
                    // Not a picture GDI+ can read: print without it.
                }
            }

            g.DrawString(title, heading, Brushes.Black, x, y);
            g.DrawString($"{company}\n{period}", font, Brushes.Black, x, y + 5.5F);
            g.DrawString($"{DateTime.Now:dd/MM/yyyy HH:mm}  Página {++page}", font, Brushes.Black,
                new RectangleF(start, y, width, RowHeight), right);
            y += 14;

            void Cell(string text, float at, float wide, Font style, StringFormat format) =>
                g.DrawString(text, style, Brushes.Black, new RectangleF(at, y, wide, RowHeight), format);

            void Figures(TaxFigures figures, Font style)
            {
                var at = start + Lead;
                foreach (var column in columns)
                {
                    Cell(TaxColumns.Money(column.Value(figures)), at, column.Paper, style, right);
                    at += column.Paper;
                }
            }

            Cell("Emissão", start, 16, bold, left);
            Cell("Nota Fiscal", start + 16, 17, bold, left);
            Cell("Tipo", start + 33, 8, bold, left);
            Cell("UF", start + 41, 7, bold, left);
            var position = start + Lead;
            foreach (var column in columns)
            {
                Cell(column.Title, position, column.Paper, bold, right);
                position += column.Paper;
            }

            y += RowHeight;
            g.DrawLine(pen, start, y, start + width, y);
            y += 0.6F;

            while (next < lines.Count && y + RowHeight <= bottom)
            {
                var line = lines[next++];
                Cell(TaxColumns.Day(line.Issued), start, 16, font, left);
                Cell(line.Number, start + 16, 17, font, left);
                Cell(line.Type, start + 33, 8, font, left);
                Cell(line.State, start + 41, 7, font, left);
                Figures(line.Figures, font);
                y += RowHeight;
            }

            e.HasMorePages = next < lines.Count || y + totals.Length * RowHeight + 1.5F > bottom;
            if (e.HasMorePages)
            {
                return;
            }

            y += 0.6F;
            g.DrawLine(pen, start, y, start + width, y);
            y += 0.9F;
            foreach (var (caption, figures) in totals)
            {
                Cell(caption, start, Lead, bold, left);
                Figures(figures, bold);
                y += RowHeight;
            }
        };
        return document;
    }
}
