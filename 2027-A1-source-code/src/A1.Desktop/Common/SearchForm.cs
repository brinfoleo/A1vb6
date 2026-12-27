using A1.Core.Common;

namespace A1.Desktop.Common;

/// <summary>Replacement for the VB6 formBuscar. Click a column header to search by that column.</summary>
internal sealed class SearchForm : Form
{
    private readonly Func<string?, string, SearchMode, SearchResult> _search;
    private readonly DataGridView _grid = new()
    {
        Location = new Point(8, 8), Size = new Size(569, 297), ReadOnly = true, AllowUserToAddRows = false,
        AllowUserToDeleteRows = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
        MultiSelect = false, RowHeadersVisible = false,
    };
    private readonly Label _columnLabel = new() { Location = new Point(100, 325), Size = new Size(265, 13) };
    private readonly TextBox _text = new() { Location = new Point(96, 345), Size = new Size(481, 20) };
    private readonly RadioButton _anyPart = new()
    {
        Text = "Qualquer parte do campo", Location = new Point(12, 375), Size = new Size(160, 20), Checked = true,
    };
    private readonly RadioButton _startsWith = new()
    {
        Text = "Inicia com", Location = new Point(180, 375), Size = new Size(141, 20),
    };
    private string _column = "";

    public SearchForm(Func<string?, string, SearchMode, SearchResult> search)
    {
        _search = search;
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(585, 420);

        var apply = new Button { Text = "&Aplicar", Location = new Point(352, 376), Size = new Size(109, 29) };
        var cancel = new Button
        {
            Text = "&Cancelar", Location = new Point(468, 376), Size = new Size(109, 29),
            DialogResult = DialogResult.Cancel,
        };
        apply.Click += (_, _) => Accept();
        CancelButton = cancel;

        Controls.AddRange(
        [
            _grid,
            new Label { Text = "Campo de busca:", Location = new Point(8, 325), Size = new Size(90, 13) },
            _columnLabel,
            new Label { Text = "Texto de Busca:", Location = new Point(8, 348), Size = new Size(86, 13) },
            _text, _anyPart, _startsWith, apply, cancel,
        ]);

        _text.TextChanged += (_, _) => Fill();
        _anyPart.CheckedChanged += (_, _) => Fill();
        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                Accept();
            }
        };
        _grid.ColumnHeaderMouseClick += (_, e) => SelectColumn(_grid.Columns[e.ColumnIndex].Name);
        _grid.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                Accept();
            }
        };
        _text.KeyDown += (_, e) =>
        {
            if (e.KeyCode is Keys.Up or Keys.Down or Keys.Enter)
            {
                e.SuppressKeyPress = true;
                _grid.Focus();
            }
        };

        ActiveControl = _text;
        Fill();
    }

    public int SelectedId { get; private set; }

    private void SelectColumn(string column)
    {
        _column = column;
        _columnLabel.Text = column.ToUpperInvariant();
    }

    private void Fill()
    {
        var result = _search(_column, _text.Text.Trim(), _anyPart.Checked ? SearchMode.AnyPart : SearchMode.StartsWith);
        if (_grid.Columns.Count == 0)
        {
            foreach (var column in result.Columns)
            {
                var index = _grid.Columns.Add(column, column);
                _grid.Columns[index].SortMode = DataGridViewColumnSortMode.Programmatic;
            }

            _grid.Columns[0].Width = 45;
            _grid.Columns[1].Width = 280;
            SelectColumn(result.Columns[1]);
        }

        _grid.Rows.Clear();
        foreach (var row in result.Rows)
        {
            _grid.Rows.Add([.. row]);
        }

        Text = $"Busca - [ {result.Rows.Count:00000} Registros]";
    }

    private void Accept()
    {
        if (_grid.CurrentRow is { } row && int.TryParse(row.Cells[0].Value?.ToString(), out var id))
        {
            SelectedId = id;
            DialogResult = DialogResult.OK;
        }
    }
}
