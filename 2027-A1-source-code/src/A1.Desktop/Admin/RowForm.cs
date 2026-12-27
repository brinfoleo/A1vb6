using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>A list entry whose stored value is <paramref name="Code"/>.</summary>
internal sealed record Choice(string Code, string Text)
{
    public override string ToString() => Text;
}

/// <summary>
/// A register kept in one row of a table, for the screens laid out as in VB6: a control named txtX, cboX,
/// chkX or dtpX edits column X. Only the columns that were changed are written back, so values stored in
/// formats a screen does not know are left alone. Members are virtual rather than abstract so that the
/// Visual Studio designer can still open the screens.
/// </summary>
internal class RowForm : RecordForm
{
    private readonly Dictionary<string, Control> _fields = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<ComboBox, Func<IEnumerable<Choice>>> _choices = [];
    private Dictionary<string, string> _loaded = [];

    protected RowForm() { }

    protected RowForm(Services services, string table, bool shared = false) : base(services.Audit)
    {
        Services = services;
        TableName = table;
        Shared = shared;
    }

    protected Services Services { get; } = null!;
    protected string TableName { get; } = "";

    /// <summary>True when the table has no company column.</summary>
    protected bool Shared { get; }

    /// <summary>Columns stored exactly as typed, such as paths.</summary>
    protected virtual bool IsRaw(string column) => false;

    protected virtual string? Problem() => null;

    /// <summary>Adds the columns that do not come from a single control.</summary>
    protected virtual void AddValues(IDictionary<string, string> values) { }

    /// <summary>Shows what <see cref="AddValues"/> stores.</summary>
    protected virtual void ShowValues(IReadOnlyDictionary<string, string> row) { }

    protected virtual void SaveLines(int id) { }

    private Dictionary<string, string> Values()
    {
        var values = _fields.ToDictionary(f => f.Key, f => ReadField(f.Value), StringComparer.OrdinalIgnoreCase);
        AddValues(values);
        return values;
    }

    /// <summary>Call after InitializeComponent. Renames give the column of a control named otherwise.</summary>
    protected void MapFields(params (Control Control, string Column)[] renames)
    {
        foreach (var control in Descendants(this))
        {
            if (control is TextBox or ComboBox or CheckBox or DateTimePicker && control.Name.Length > 3)
            {
                var renamed = renames.FirstOrDefault(r => r.Control == control).Column;
                _fields[renamed ?? control.Name[3..]] = control;
            }
        }
    }

    /// <summary>Leaves out controls that do not edit a column of their own.</summary>
    protected void Unmap(params Control[] controls)
    {
        foreach (var (column, _) in _fields.Where(f => controls.Contains(f.Value)).ToList())
        {
            _fields.Remove(column);
        }
    }

    protected void SetChoices(ComboBox combo, Func<IEnumerable<Choice>> choices)
    {
        _choices[combo] = choices;
        combo.DropDownStyle = ComboBoxStyle.DropDownList;
        combo.DropDown += (_, _) =>
        {
            var current = (combo.SelectedItem as Choice)?.Code;
            combo.Items.Clear();
            combo.Items.AddRange([.. choices().Cast<object>()]);
            combo.SelectedItem = combo.Items.Cast<Choice>().FirstOrDefault(c => Same(c.Code, current ?? ""));
        };
    }

    protected void SetChoices(ComboBox combo, params (string Code, string Text)[] choices) =>
        SetChoices(combo, () => choices.Select(c => new Choice(c.Code, c.Text)));

    protected static IEnumerable<Choice> Numbered(IEnumerable<A1.Core.Customers.LookupItem> items) =>
        items.Select(i => new Choice(i.Id.ToString("000", CultureInfo.InvariantCulture), i.Text));

    protected static bool Same(string a, string b) =>
        a.Equals(b, StringComparison.OrdinalIgnoreCase) ||
        (int.TryParse(a, out var x) && int.TryParse(b, out var y) && x == y);

    /// <summary>What the control would store.</summary>
    protected virtual string ReadField(Control control) => control switch
    {
        CheckBox check => check.Checked ? "1" : "0",
        ComboBox { DropDownStyle: ComboBoxStyle.DropDownList } combo =>
            combo.SelectedItem is Choice choice ? choice.Code : combo.Value(),
        DateTimePicker date => date.Checked ? date.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "",
        _ => control.Text,
    };

    protected virtual void ShowField(Control control, string value)
    {
        switch (control)
        {
            case CheckBox check:
                check.Checked = value is not ("" or "0" or "False");
                break;
            case ComboBox combo when _choices.TryGetValue(combo, out var choices):
                var match = choices().FirstOrDefault(c => Same(c.Code, value));
                // Keeps a stored value that is no longer in the list; zero means none.
                combo.ShowOnly(match ?? (value is "" or "0" ? null : new Choice(value, value)));
                break;
            case ComboBox { DropDownStyle: ComboBoxStyle.DropDownList } combo:
                combo.ShowOnly(value);
                break;
            case DateTimePicker date:
                var parsed = TryDate(value, out var day) && day >= date.MinDate;
                date.Value = parsed ? day : DateTime.Today;
                date.Checked = parsed;
                break;
            default:
                control.Text = value;
                break;
        }
    }

    protected static bool TryDate(string value, out DateTime day) =>
        DateTime.TryParse(value, CultureInfo.GetCultureInfo("pt-BR"), out day) ||
        DateTime.TryParse(value, CultureInfo.InvariantCulture, out day);

    protected override bool Display(int id)
    {
        if (Services.Rows.Get(TableName, id, Shared) is not { } row)
        {
            return false;
        }

        CurrentId = id;
        foreach (var (column, control) in _fields)
        {
            ShowField(control, row.GetValueOrDefault(column) ?? "");
        }

        ShowValues(row);
        // Compared on saving, so taken from the screen, which may cut or reformat the stored value.
        _loaded = Values();
        return true;
    }

    protected override bool TrySave()
    {
        if (Problem() is { } problem)
        {
            Messages.Info(problem);
            return false;
        }

        var changed = Values()
            .Where(v => CurrentId == 0 || !_loaded.TryGetValue(v.Key, out var before) || v.Value != before)
            .Select(v => new ColumnValue(v.Key, v.Value, IsRaw(v.Key)))
            .ToList();
        if (changed.Count > 0 || CurrentId == 0)
        {
            CurrentId = Services.Rows.Save(TableName, CurrentId, changed, Shared);
        }

        SaveLines(CurrentId);
        return true;
    }

    protected override void DeleteRecord(int id) => Services.Rows.Delete(TableName, id, Shared);

    protected override void OnEditingChanged()
    {
        base.OnEditingChanged();
        foreach (var control in Descendants(this))
        {
            if (control is DateTimePicker or RadioButton or ListBox or TreeView)
            {
                control.Enabled = IsEditing;
            }
        }
    }

    /// <summary>The search window over rows already read; the registers it serves are small.</summary>
    internal static SearchResult Find(
        IEnumerable<IReadOnlyDictionary<string, string>> rows, string[] columns, string? column, string text,
        SearchMode mode)
    {
        var words = mode == SearchMode.AnyPart ? text.Split(' ', StringSplitOptions.RemoveEmptyEntries) : [text];
        bool Matches(string value) => words.All(word => mode == SearchMode.AnyPart
            ? value.Contains(word, StringComparison.OrdinalIgnoreCase)
            : value.StartsWith(word, StringComparison.OrdinalIgnoreCase));

        return new SearchResult(
            columns,
            [
                .. rows
                    .Where(row => text == "" || Matches(row.GetValueOrDefault(column ?? columns[1]) ?? ""))
                    .Select(row => (IReadOnlyList<string>)[.. columns.Select(c => row.GetValueOrDefault(c) ?? "")]),
            ]);
    }

    protected static IEnumerable<Control> Descendants(Control parent) =>
        parent.Controls.Cast<Control>().SelectMany(c => Descendants(c).Prepend(c));

    /// <summary>As the VB6 SSTab: the tab headers share the whole width.</summary>
    internal static void StretchTabs(params TabControl[] tabs)
    {
        foreach (var tab in tabs)
        {
            tab.SizeMode = TabSizeMode.Fixed;
            tab.ItemSize = new Size((tab.Width - 4) / tab.TabCount, 20);
        }
    }
}
