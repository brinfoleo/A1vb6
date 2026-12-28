using System.Drawing.Printing;

namespace A1.Desktop.Common;

/// <summary>
/// The print preview of every printout. The printer button of the standard preview sends the document straight to
/// the default printer; here it asks for the printer first.
/// </summary>
internal static class Preview
{
    public static void Show(IWin32Window owner, PrintDocument document, int width = 900, int height = 800)
    {
        using var dialog = Create(document, width, height);
        dialog.ShowDialog(owner);
    }

    internal static PrintPreviewDialog Create(PrintDocument document, int width, int height)
    {
        var dialog = new PrintPreviewDialog
        {
            Document = document, Width = width, Height = height, StartPosition = FormStartPosition.CenterScreen,
        };
        var bar = dialog.Controls.OfType<ToolStrip>().Single();
        var standard = bar.Items[0];
        var print = new ToolStripButton
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
            ImageIndex = standard.ImageIndex,
            Image = standard.Image,
            Text = "Imprimir...",
            ToolTipText = "Escolher a impressora e imprimir",
        };
        print.Click += (_, _) => Print(dialog, document);
        bar.Items.RemoveAt(0);
        bar.Items.Insert(0, print);
        return dialog;
    }

    /// <summary>Asks for the printer and prints, without showing a preview.</summary>
    public static void Print(IWin32Window owner, PrintDocument document)
    {
        // UseEXDialog: without it the dialog does not appear on 64-bit Windows.
        using var choice = new PrintDialog { Document = document, UseEXDialog = true };
        if (choice.ShowDialog(owner) != DialogResult.OK)
        {
            return;
        }

        try
        {
            document.Print();
        }
        catch (InvalidPrinterException e)
        {
            Messages.Error(e.Message);
        }
    }
}
