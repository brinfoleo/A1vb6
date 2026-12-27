using System.Drawing.Printing;
using A1.Core.Customers;

namespace A1.Desktop.Common;

/// <summary>Pieces the list screens share: a read-only grid, a list combo, and printing or exporting a grid.</summary>
internal static class Grids
{
    public static DataGridView Create(Point location, Size size, params (string Title, int Width)[] columns)
    {
        var grid = new DataGridView
        {
            Location = location, Size = size, ReadOnly = true, AllowUserToAddRows = false,
            AllowUserToDeleteRows = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false,
            RowHeadersVisible = false,
            Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
        };
        foreach (var (title, width) in columns)
        {
            grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = title, Width = width });
        }

        return grid;
    }

    public static ComboBox Combo(Point location, int width) => new()
    {
        Location = location, Width = width, DropDownStyle = ComboBoxStyle.DropDownList,
        DisplayMember = nameof(LookupItem.Text),
    };

    /// <summary>Fills the combo with a blank first choice.</summary>
    public static void Fill(ComboBox combo, IEnumerable<LookupItem> items)
    {
        combo.Items.Clear();
        combo.Items.Add(new LookupItem(0, ""));
        foreach (var item in items)
        {
            combo.Items.Add(item);
        }
    }

    public static int Id(ComboBox combo) => (combo.SelectedItem as LookupItem)?.Id ?? 0;

    public static void Select(ComboBox combo, int id) =>
        combo.SelectedItem = combo.Items.OfType<LookupItem>().FirstOrDefault(i => i.Id == id);

    public static Button Button(string text, int x, int y, Action click, int width = 100)
    {
        var button = new Button { Text = text, Location = new Point(x, y), Size = new Size(width, 28) };
        button.Click += (_, _) => click();
        return button;
    }

    public static Label Caption(string text, int x, int y) => new() { Text = text, Location = new Point(x, y), AutoSize = true };

    /// <summary>Saves the grid as a file that a spreadsheet opens (semicolon separated, UTF-8).</summary>
    public static void Export(IWin32Window owner, DataGridView grid, string fileName)
    {
        using var dialog = new SaveFileDialog { FileName = fileName + ".csv", Filter = "Planilha CSV (*.csv)|*.csv" };
        if (dialog.ShowDialog(owner) != DialogResult.OK)
        {
            return;
        }

        static string Cell(object? value)
        {
            var text = Convert.ToString(value) ?? "";
            // A leading sign would be read by a spreadsheet as a formula.
            if (text.Length > 0 && text[0] is '=' or '+' or '@')
            {
                text = "'" + text;
            }

            return "\"" + text.Replace("\"", "\"\"") + "\"";
        }

        var lines = new List<string>
        {
            string.Join(";", grid.Columns.Cast<DataGridViewColumn>().Select(c => Cell(c.HeaderText))),
        };
        lines.AddRange(grid.Rows.Cast<DataGridViewRow>()
            .Select(r => string.Join(";", r.Cells.Cast<DataGridViewCell>().Select(c => Cell(c.Value)))));
        File.WriteAllLines(dialog.FileName, lines, new System.Text.UTF8Encoding(true));
        Messages.Info("Arquivo gerado.");
    }

    /// <summary>Prints the grid as a report: title, column headings, rows and closing lines.</summary>
    public static void Print(IWin32Window owner, DataGridView grid, string title, params string[] footer)
    {
        var rows = grid.Rows.Cast<DataGridViewRow>()
            .Select(r => r.Cells.Cast<DataGridViewCell>().Select(c => Convert.ToString(c.Value) ?? "").ToArray())
            .ToList();
        var columns = grid.Columns.Cast<DataGridViewColumn>().ToList();
        Print(owner, columns.Select(c => (c.HeaderText, c.Width)).ToList(), rows, title, footer);
    }

    public static void Print(
        IWin32Window owner, IReadOnlyList<(string Title, int Width)> columns, IReadOnlyList<string[]> rows,
        string title, IReadOnlyList<string> footer)
    {
        using var document = new PrintDocument { DocumentName = title };
        document.DefaultPageSettings.Landscape = columns.Sum(c => c.Width) > 700;
        document.DefaultPageSettings.Margins = new Margins(40, 40, 40, 40);
        int next = 0, page = 0;
        document.BeginPrint += (_, _) => (next, page) = (0, 0);
        document.PrintPage += (_, e) =>
        {
            var graphics = e.Graphics!;
            var area = e.MarginBounds;
            using var font = new Font("Arial", 8);
            using var bold = new Font("Arial", 8, FontStyle.Bold);
            using var heading = new Font("Arial", 12, FontStyle.Bold);
            using var format = new StringFormat(StringFormatFlags.NoWrap) { Trimming = StringTrimming.EllipsisCharacter };
            var scale = (float)area.Width / Math.Max(1, columns.Sum(c => c.Width));
            var line = font.GetHeight(graphics) + 3;
            float y = area.Top;
            graphics.DrawString(title, heading, Brushes.Black, area.Left, y);
            graphics.DrawString(
                $"{DateTime.Now:dd/MM/yyyy HH:mm}  Página {++page}", font, Brushes.Black, area.Right - 160, y);
            y += heading.GetHeight(graphics) + 6;

            void Row(IReadOnlyList<string> cells, Font style)
            {
                float x = area.Left;
                for (var i = 0; i < columns.Count; i++)
                {
                    var width = columns[i].Width * scale;
                    graphics.DrawString(cells[i], style, Brushes.Black, new RectangleF(x, y, width - 3, line), format);
                    x += width;
                }

                y += line;
            }

            Row(columns.Select(c => c.Title).ToList(), bold);
            graphics.DrawLine(Pens.Black, area.Left, y, area.Right, y);
            y += 2;
            while (next < rows.Count && y + line <= area.Bottom)
            {
                Row(rows[next++], font);
            }

            if (next >= rows.Count && y + (line * footer.Count) <= area.Bottom)
            {
                graphics.DrawLine(Pens.Black, area.Left, y, area.Right, y);
                foreach (var text in footer)
                {
                    y += 2;
                    graphics.DrawString(text, bold, Brushes.Black, area.Left, y);
                    y += line;
                }

                e.HasMorePages = false;
            }
            else
            {
                e.HasMorePages = true;
            }
        };

        using var preview = new PrintPreviewDialog { Document = document, Width = 1000, Height = 700 };
        preview.ShowDialog(owner);
    }
}
