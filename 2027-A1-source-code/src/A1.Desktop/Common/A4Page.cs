using System.Drawing.Printing;

namespace A1.Desktop.Common;

/// <summary>
/// The page shared by the bank slip and the duplicata: A4 portrait, measured in millimetres from the edge of the
/// sheet.
/// </summary>
internal static class A4Page
{
    /// <summary>The edges of the printed area, clear of what desktop printers cannot reach.</summary>
    public const float Left = 10;
    public const float Right = 195;

    /// <summary>A print job with one sheet for each drawing.</summary>
    public static PrintDocument Document(string name, IReadOnlyList<Action<Graphics>> pages)
    {
        var document = new PrintDocument { DocumentName = name, OriginAtMargins = false };
        // Each page needs a sheet of its own, even on a printer set to use both sides.
        document.PrinterSettings.Duplex = Duplex.Simplex;
        var next = 0;
        document.BeginPrint += (_, _) => next = 0;
        // Set for every page, so that it holds for whichever printer is chosen.
        document.QueryPageSettings += (_, e) =>
        {
            var settings = e.PageSettings;
            settings.PaperSize = settings.PrinterSettings.PaperSizes.Cast<PaperSize>()
                .FirstOrDefault(p => p.Kind == PaperKind.A4) ?? new PaperSize("A4", 827, 1169);
            settings.Landscape = false;
            settings.Margins = new Margins(0, 0, 0, 0);
        };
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

            pages[next++](graphics);
            e.HasMorePages = next < pages.Count;
        };
        return document;
    }
}
