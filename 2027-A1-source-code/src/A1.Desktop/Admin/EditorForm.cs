using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

internal enum EditorKind
{
    Text,
    Raw,
    Password,
    Multiline,
    Check,
    Choice,
    Date,
    Months,
}

internal sealed record EditorField(
    string Column, string Label, EditorKind Kind = EditorKind.Text, string Tab = "Geral",
    Func<IEnumerable<(string Value, string Text)>>? Choices = null);

/// <summary>Extra content of a record, such as its lines, shown on a tab of its own.</summary>
internal sealed record EditorExtra(string Title, Control Content, Action<int> Load, Action<int> Save, Action<int> Delete);

internal sealed record EditorOptions(
    string Title, string Table, string LegacyName, IReadOnlyList<EditorField> Fields)
{
    /// <summary>Text of a record in the list; null when the screen edits one fixed row.</summary>
    public Func<IReadOnlyDictionary<string, string>, string>? Describe { get; init; }

    public int FixedId { get; init; }
    public bool Shared { get; init; }
    public string OrderBy { get; init; } = "Id";
    public Func<IReadOnlyDictionary<string, string>, string?>? Validate { get; init; }
    public EditorExtra? Extra { get; init; }
}

/// <summary>
/// Editor for the larger registers. Only the fields that were changed are written back, so values stored in
/// formats this screen does not know are left alone.
/// </summary>
internal class EditorForm : Form
{
    private sealed record Choice(string Value, string Text)
    {
        public override string ToString() => Text;
    }

    private readonly IRowStore _store;
    private readonly EditorOptions _options;
    private readonly Permissions _permissions;
    private readonly ListBox _list = new()
    {
        Location = new Point(8, 8), Size = new Size(230, 500), IntegralHeight = false,
        Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left,
    };
    private readonly TabControl _tabs = new()
    {
        Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
    };
    private readonly Dictionary<EditorField, Control> _controls = [];
    private readonly Dictionary<EditorField, string> _loaded = [];
    private int _id;

    protected EditorForm(Services services, EditorOptions options)
    {
        (_store, _options) = (services.Rows, options);
        _permissions = services.Permissions.For(options.LegacyName);
        Text = options.Title;
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        var left = options.Describe is null ? 8 : 246;
        ClientSize = new Size(left + 620, 552);
        _tabs.Location = new Point(left, 8);
        _tabs.Size = new Size(612, 500);

        foreach (var group in options.Fields.GroupBy(f => f.Tab))
        {
            var page = new TabPage(group.Key) { AutoScroll = true, UseVisualStyleBackColor = true };
            var y = 10;
            foreach (var field in group)
            {
                var control = Create(field);
                control.Location = new Point(180, y);
                page.Controls.Add(new Label { Text = field.Label, Location = new Point(8, y + 3), Size = new Size(170, 18) });
                page.Controls.Add(control);
                _controls[field] = control;
                y += control.Height + 6;
            }

            _tabs.TabPages.Add(page);
        }

        if (options.Extra is { } extra)
        {
            var page = new TabPage(extra.Title) { UseVisualStyleBackColor = true };
            extra.Content.Dock = DockStyle.Fill;
            page.Controls.Add(extra.Content);
            _tabs.TabPages.Add(page);
        }

        Controls.Add(_tabs);
        var buttons = new List<Button> { Grids.Button("&Salvar", left, 516, () => Guard(Save)) };
        if (options.Describe is not null)
        {
            Controls.Add(_list);
            buttons.Add(Grids.Button("&Novo", left + 106, 516, () => Guard(New)));
            buttons.Add(Grids.Button("E&xcluir", left + 212, 516, () => Guard(Delete)));
            _list.SelectedIndexChanged += (_, _) =>
            {
                if (_list.SelectedItem is Choice chosen)
                {
                    Guard(() => Display(int.Parse(chosen.Value, CultureInfo.InvariantCulture)));
                }
            };
        }

        foreach (var button in buttons)
        {
            button.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            Controls.Add(button);
        }
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!_permissions.View)
        {
            Messages.Error("Acesso NEGADO!");
            Close();
            return;
        }

        Guard(() =>
        {
            if (_options.Describe is null)
            {
                Display(_options.FixedId);
            }
            else
            {
                Fill();
                Display(0);
            }
        });
    }

    private static Control Create(EditorField field)
    {
        switch (field.Kind)
        {
            case EditorKind.Check:
                return new CheckBox { Size = new Size(20, 20) };
            case EditorKind.Choice:
                var combo = new ComboBox { Width = 390, DropDownStyle = ComboBoxStyle.DropDownList };
                combo.Items.Add(new Choice("", ""));
                foreach (var (value, text) in field.Choices!())
                {
                    combo.Items.Add(new Choice(value, text));
                }

                return combo;
            case EditorKind.Multiline:
                return new TextBox { Size = new Size(390, 70), Multiline = true, ScrollBars = ScrollBars.Vertical };
            case EditorKind.Password:
                return new TextBox { Width = 250, UseSystemPasswordChar = true };
            case EditorKind.Date:
                return new DateTimePicker { Width = 120, Format = DateTimePickerFormat.Short, ShowCheckBox = true };
            case EditorKind.Months:
                var months = new CheckedListBox { Size = new Size(200, 180), CheckOnClick = true };
                months.Items.AddRange(
                    [.. CultureInfo.GetCultureInfo("pt-BR").DateTimeFormat.MonthNames.Take(12).Cast<object>()]);
                return months;
            default:
                return new TextBox { Width = 390 };
        }
    }

    private void Guard(Action action)
    {
        try
        {
            action();
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }

    private void Fill()
    {
        _list.Items.Clear();
        foreach (var row in _store.Rows(_options.Table, _options.OrderBy, _options.Shared))
        {
            _list.Items.Add(new Choice(row["Id"], _options.Describe!(row)));
        }
    }

    private static bool Same(string a, string b) =>
        a.Equals(b, StringComparison.OrdinalIgnoreCase) ||
        (int.TryParse(a, out var x) && int.TryParse(b, out var y) && x == y);

    private void Display(int id)
    {
        var row = id == 0 ? null : _store.Get(_options.Table, id, _options.Shared);
        _id = row is null ? 0 : id;
        foreach (var (field, control) in _controls)
        {
            var value = row?.GetValueOrDefault(field.Column) ?? "";
            switch (control)
            {
                case CheckBox check:
                    check.Checked = value is not ("" or "0" or "False");
                    break;
                case ComboBox combo:
                    var item = combo.Items.Cast<Choice>().FirstOrDefault(c => Same(c.Value, value));
                    if (item is null)
                    {
                        // Keeps a stored value that is no longer in the list.
                        item = new Choice(value, value);
                        combo.Items.Add(item);
                    }

                    combo.SelectedItem = item;
                    break;
                case DateTimePicker date:
                    var parsed = DateTime.TryParse(value, CultureInfo.InvariantCulture, out var day) && day >= date.MinDate;
                    date.Value = parsed ? day : DateTime.Today;
                    date.Checked = parsed;
                    break;
                case CheckedListBox months:
                    for (var i = 0; i < 12; i++)
                    {
                        months.SetItemChecked(i, A1.Core.Finance.RecurringRules.RunsIn(value, i + 1));
                    }

                    break;
                default:
                    control.Text = value;
                    break;
            }

            _loaded[field] = Current(field);
        }

        _options.Extra?.Load(_id);
    }

    private string Current(EditorField field) => _controls[field] switch
    {
        CheckBox check => check.Checked ? "1" : "0",
        ComboBox combo => (combo.SelectedItem as Choice)?.Value ?? "",
        DateTimePicker date => date.Checked ? date.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "",
        CheckedListBox months => string.Concat(months.CheckedIndices.Cast<int>().Order().Select(i => $"/{i + 1:00}")),
        var control => control.Text,
    };

    private void New()
    {
        if (!_permissions.Create)
        {
            throw new IssueException("Acesso NEGADO!");
        }

        _list.ClearSelected();
        Display(0);
    }

    private void Save()
    {
        if (!(_id == 0 ? _permissions.Create : _permissions.Edit))
        {
            throw new IssueException("Acesso NEGADO!");
        }

        var all = _controls.Keys.ToDictionary(f => f.Column, Current);
        if (_options.Validate?.Invoke(all) is { } problem)
        {
            throw new IssueException(problem);
        }

        var changed = _controls.Keys
            .Where(f => _id == 0 || Current(f) != _loaded[f])
            .Select(f => new ColumnValue(f.Column, Current(f), f.Kind is EditorKind.Raw or EditorKind.Password))
            .ToList();
        if (changed.Count > 0 || _id == 0)
        {
            _id = _store.Save(_options.Table, _id, changed, _options.Shared);
        }

        _options.Extra?.Save(_id);
        var saved = _id;
        if (_options.Describe is not null)
        {
            Fill();
        }

        Display(saved);
        Messages.Info("Registro gravado.");
    }

    private void Delete()
    {
        if (!_permissions.Delete)
        {
            throw new IssueException("Acesso NEGADO!");
        }

        if (_id == 0 || !Messages.Confirm($"Deseja realmente EXCLUIR este registro? (ID {_id})"))
        {
            return;
        }

        _options.Extra?.Delete(_id);
        _store.Delete(_options.Table, _id, _options.Shared);
        Fill();
        Display(0);
    }
}
