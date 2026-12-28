namespace A1.Desktop.Common;

/// <summary>Small questions asked in a dialog, and text files saved where the user chooses.</summary>
internal static class Prompts
{
    /// <summary>Null when the user gives up.</summary>
    public static string? Text(IWin32Window owner, string question, string proposal = "", bool multiline = false)
    {
        using var dialog = new Form
        {
            Text = "A1", ClientSize = new Size(440, multiline ? 260 : 150), StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
            Font = new Font("Microsoft Sans Serif", 8.25F),
        };
        var label = new Label { Text = question, Location = new Point(10, 8), Size = new Size(420, 70), UseMnemonic = false };
        var input = new TextBox
        {
            Text = proposal, Location = new Point(10, 82), Width = 420, Multiline = multiline,
            Height = multiline ? 130 : 20, ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None,
        };
        var y = multiline ? 222 : 112;
        var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Location = new Point(274, y), Size = new Size(75, 28) };
        var cancel = new Button { Text = "Cancelar", DialogResult = DialogResult.Cancel, Location = new Point(355, y), Size = new Size(75, 28) };
        dialog.Controls.AddRange([label, input, ok, cancel]);
        dialog.CancelButton = cancel;
        if (!multiline)
        {
            dialog.AcceptButton = ok;
        }

        return dialog.ShowDialog(owner) == DialogResult.OK ? input.Text : null;
    }

    /// <summary>Saves lines as Windows-1252 text with a final line break, as VB6 does. The path written, or null.</summary>
    public static string? SaveText(IWin32Window owner, string fileName, IEnumerable<string> lines)
    {
        using var dialog = new SaveFileDialog { FileName = fileName, Filter = "Arquivo texto (*.txt)|*.txt|Todos|*.*" };
        if (dialog.ShowDialog(owner) != DialogResult.OK)
        {
            return null;
        }

        WriteText(dialog.FileName, lines);
        return dialog.FileName;
    }

    /// <summary>The same format, to a path already known.</summary>
    public static void WriteText(string path, IEnumerable<string> lines)
    {
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        File.WriteAllText(path, string.Join("\r\n", lines) + "\r\n", System.Text.Encoding.GetEncoding(1252));
    }
}
