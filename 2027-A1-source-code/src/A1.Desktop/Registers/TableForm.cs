using A1.Core.Common;
using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Registers;

internal enum FieldKind
{
    Text,
    Upper,
    Digits,
    Decimal,
    ReadOnly,
}

internal sealed record GridColumn(string Title, string Column, int Width, Func<string, string>? Show = null);

/// <summary>
/// A simple register. As in the VB6 application, a control named txtX, cboX or chkX edits column X,
/// so a screen only has to describe what is different about it.
/// </summary>
internal class TableForm : RecordForm
{
    private readonly ITableRepository _repository = null!;
    private readonly Dictionary<string, Control> _fields = new(StringComparer.OrdinalIgnoreCase);
    private DataGridView? _grid;

    protected TableForm() { }

    protected TableForm(Services services, TableDefinition table) : base(services.Audit)
    {
        Services = services;
        Table = table;
        _repository = services.Table(table);
    }

    protected Services Services { get; } = null!;
    protected TableDefinition Table { get; } = null!;
    protected ITableRepository Repository => _repository;

    /// <summary>The VB6 form, whose access rights apply.</summary>
    protected virtual string LegacyName => "";

    protected virtual IReadOnlyList<GridColumn> GridColumns => [];
    protected virtual string GridOrder => "Id";
    protected virtual int GridLimit => 0;

    /// <summary>The column shown when asking to confirm a deletion.</summary>
    protected virtual string NameColumn => "Descricao";

    protected virtual string? Validate(Row row) => null;

    /// <summary>Stores the lines of a record that has them.</summary>
    protected virtual void SaveLines(int id) { }
    protected virtual void LoadLines(int id) { }

    /// <summary>Stored value of a column that does not come straight from a control's text.</summary>
    protected virtual void Adjust(Row row) { }

    protected override Control? RecordList => _grid;

    protected override string RecordKind => Table?.Name ?? "";

    protected override string DeletionDetails => $"Descrição.: {Field(NameColumn)?.Text}";

    protected Control? Field(string column) => _fields.GetValueOrDefault(column);

    /// <summary>Call once, after InitializeComponent and after setting up the fields.</summary>
    protected void Start()
    {
        foreach (var control in Descendants(this))
        {
            if (control.Name.Length > 3 && control.Name[..3] is "txt" or "cbo" or "chk"
                && Table.Columns.Contains(control.Name[3..], StringComparer.OrdinalIgnoreCase))
            {
                _fields[control.Name[3..]] = control;
            }
        }

        SetUpGrid();
        Initialise(Services.Permissions.For(LegacyName));
        RefreshGrid();
    }

    protected void Kind(TextBox box, FieldKind kind)
    {
        switch (kind)
        {
            case FieldKind.Upper:
                box.CharacterCasing = CharacterCasing.Upper;
                break;
            case FieldKind.Digits:
                DigitsOnly(box);
                break;
            case FieldKind.ReadOnly:
                box.ReadOnly = true;
                break;
            case FieldKind.Decimal:
                // Stored with a dot, as the VB6 application does.
                box.KeyPress += (_, e) =>
                {
                    if (e.KeyChar == ',')
                    {
                        e.KeyChar = '.';
                    }

                    var separator = e.KeyChar == '.' && !box.Text.Contains('.');
                    e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar) && !separator;
                };
                break;
        }
    }

    protected static void Items(ComboBox combo, params string[] items) =>
        combo.DropDown += (_, _) => combo.Reload(items);

    private static IEnumerable<Control> Descendants(Control parent) =>
        parent.Controls.Cast<Control>().SelectMany(c => Descendants(c).Prepend(c));

    private void SetUpGrid()
    {
        if (GridColumns.Count == 0)
        {
            return;
        }

        _grid = Descendants(this).OfType<DataGridView>().First();
        Configure(_grid);
        foreach (var column in GridColumns)
        {
            _grid.Columns[_grid.Columns.Add(column.Column, column.Title)].Width = column.Width;
        }

        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && _grid.Rows[e.RowIndex].Tag is int id)
            {
                ShowRecord(id);
            }
        };
    }

    protected static void Configure(DataGridView grid)
    {
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.RowHeadersVisible = false;
        grid.MultiSelect = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.BackgroundColor = SystemColors.Window;
    }

    private void RefreshGrid()
    {
        if (_grid is null)
        {
            return;
        }

        _grid.Rows.Clear();
        foreach (var row in _repository.List(GridOrder, GridLimit))
        {
            var index = _grid.Rows.Add(
                [.. GridColumns.Select(c => (object)(c.Show?.Invoke(row.Get(c.Column)) ?? row.Get(c.Column)))]);
            _grid.Rows[index].Tag = row.Id;
        }
    }

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        _repository.Search(column, text, mode);

    protected override void DeleteRecord(int id)
    {
        _repository.Delete(id);
    }

    protected override void OnDelete()
    {
        base.OnDelete();
        RefreshGrid();
    }

    protected override void OnSearch()
    {
        base.OnSearch();
        RefreshGrid();
    }

    protected override void OnCancel()
    {
        base.OnCancel();
        RefreshGrid();
    }

    protected override void OnSave()
    {
        base.OnSave();
        RefreshGrid();
    }

    protected override void OnEditingChanged()
    {
        base.OnEditingChanged();
        if (_grid is not null)
        {
            _grid.Enabled = !IsEditing;
        }
    }

    // None of these screens prints; the chart of accounts report is not migrated yet.
    protected override void OnPrint() { }

    protected Row ReadFields()
    {
        var row = new Row { Id = CurrentId };
        foreach (var (column, control) in _fields)
        {
            row[column] = control switch
            {
                CheckBox check => check.Checked ? "1" : "0",
                ComboBox combo => combo.Value(),
                _ => control.Text.Trim(),
            };
        }

        Adjust(row);
        return row;
    }

    protected override bool TrySave()
    {
        var row = ReadFields();
        if (Validate(row) is { } problem)
        {
            Messages.Info(problem);
            return false;
        }

        if (row.Id == 0)
        {
            CurrentId = _repository.Insert(row);
        }
        else
        {
            _repository.Update(row);
        }

        SaveLines(CurrentId);
        return true;
    }

    protected override bool Display(int id)
    {
        if (_repository.FindById(id) is not { } row)
        {
            return false;
        }

        CurrentId = row.Id;
        foreach (var (column, control) in _fields)
        {
            var value = row.Get(column);
            switch (control)
            {
                case CheckBox check:
                    check.Checked = value == "1";
                    break;
                case ComboBox combo:
                    ShowChoice(combo, column, value);
                    break;
                default:
                    control.Text = value;
                    break;
            }
        }

        LoadLines(id);
        return true;
    }

    /// <summary>Screens that store a code or identifier turn it back into the list entry here.</summary>
    protected virtual void ShowChoice(ComboBox combo, string column, string value) => combo.ShowOnly(value);
}
