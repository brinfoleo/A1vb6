using A1.Core.Common;

namespace A1.Desktop.Common;

/// <summary>
/// Base for the register screens: the toolbar, the browsing and editing states, the access rights
/// and Enter moving to the next field, which the VB6 application repeats in every form.
/// </summary>
internal class CrudForm : Form
{
    private readonly ToolStripButton _new;
    private readonly ToolStripButton _edit;
    private readonly ToolStripButton _delete;
    private ToolStripItem _print;
    private readonly ToolStripButton _search;
    private readonly ToolStripButton _save;
    private readonly ToolStripButton _cancel;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private readonly List<ToolStripButton> _extra = [];
    private Permissions _permissions = Permissions.None;

    protected CrudForm()
    {
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.Manual;
        Location = Point.Empty;
        KeyPreview = true;

        _new = Button("new", "Incluir", () => Allowed(_permissions.Create, OnNew));
        _edit = Button("edit", "Alterar", () => Allowed(_permissions.Edit, OnEdit));
        _delete = Button("delete", "Excluir", () => Allowed(_permissions.Delete, OnDelete));
        _print = Button("print", "Imprimir", () => Allowed(_permissions.Print, OnPrint));
        _toolbar.Items.Add(new ToolStripSeparator());
        _search = Button("search", "Pesquisar", OnSearch);
        _toolbar.Items.Add(new ToolStripSeparator());
        _save = Button("save", "Salvar", OnSave);
        _cancel = Button("cancel", "Cancelar", OnCancel);
    }

    protected bool IsEditing { get; private set; }

    /// <summary>Adds the toolbar and applies the access rights. Call once the controls exist.</summary>
    protected void Initialise(Permissions permissions)
    {
        _permissions = permissions;
        Controls.Add(_toolbar);
        SetEditing(false);
    }

    protected void SetEditing(bool editing)
    {
        IsEditing = editing;
        foreach (var button in new ToolStripItem[] { _new, _edit, _delete, _print, _search }.Concat(_extra))
        {
            button.Enabled = !editing;
        }

        _save.Enabled = _cancel.Enabled = editing;
        OnEditingChanged();
    }

    /// <summary>A button a screen has besides the usual ones. Not available while editing.</summary>
    protected void AddToolbarButton(string icon, string tooltip, Action action, bool beforeSearch = false)
    {
        var button = Button(icon, tooltip, action);
        if (beforeSearch)
        {
            _toolbar.Items.Insert(_toolbar.Items.IndexOf(_search), button);
        }

        _extra.Add(button);
        button.Enabled = !IsEditing;
    }

    protected void AddSeparatorBeforeSearch() =>
        _toolbar.Items.Insert(_toolbar.Items.IndexOf(_search), new ToolStripSeparator());

    /// <summary>
    /// Gives the print button a drop-down list of documents, as some VB6 screens have. A click on the button
    /// itself still calls <see cref="OnPrint"/>.
    /// </summary>
    protected void AddPrintMenu(params (string Text, Action Action)[] choices)
    {
        var button = new ToolStripSplitButton("Imprimir", IconImage("print"))
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        };
        button.ButtonClick += (_, _) => Allowed(_permissions.Print, OnPrint);
        foreach (var (text, action) in choices)
        {
            button.DropDownItems.Add(text, null, (_, _) => Allowed(_permissions.Print, action));
        }

        var position = _toolbar.Items.IndexOf(_print);
        _toolbar.Items.RemoveAt(position);
        _toolbar.Items.Insert(position, button);
        _print = button;
    }

    /// <summary>For a screen with a single record: there is nothing to add, delete or look for.</summary>
    protected void HideRecordButtons()
    {
        _new.Visible = _delete.Visible = _search.Visible = false;
        _toolbar.Items[_toolbar.Items.IndexOf(_search) + 1].Visible = false;
    }

    /// <summary>For a screen whose records are never changed or removed.</summary>
    protected void HideEditButtons() => _edit.Visible = _delete.Visible = false;

    protected virtual void OnNew() { }
    protected virtual void OnEdit() { }
    protected virtual void OnDelete() { }
    protected virtual void OnPrint() => Messages.NotMigrated();
    protected virtual void OnSearch() { }
    protected virtual void OnSave() { }
    protected virtual void OnCancel() { }
    protected virtual void OnEditingChanged() { }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!_permissions.View)
        {
            Messages.Error("Acesso NEGADO!");
            Close();
        }
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == Keys.Enter && !OnEnter())
        {
            SelectNextControl(FocusedControl(), true, true, true, true);
            return true;
        }

        return base.ProcessCmdKey(ref msg, keyData);
    }

    /// <summary>Lets a screen act on Enter. Returns true when the key has been dealt with.</summary>
    protected virtual bool OnEnter() => false;

    protected Control? FocusedControl()
    {
        Control? control = ActiveControl;
        while (control is ContainerControl { ActiveControl: { } child })
        {
            control = child;
        }

        return control;
    }

    /// <summary>One of the icons taken from the VB6 image lists.</summary>
    protected static Bitmap IconImage(string name)
    {
        using var stream = typeof(CrudForm).Assembly.GetManifestResourceStream($"{name}.ico")!;
        using var icon = new Icon(stream, 16, 16);
        return icon.ToBitmap();
    }

    private static void Allowed(bool allowed, Action action)
    {
        if (allowed)
        {
            action();
        }
        else
        {
            Messages.Error("Acesso NEGADO!");
        }
    }

    private ToolStripButton Button(string icon, string tooltip, Action action)
    {
        var button = new ToolStripButton(tooltip, IconImage(icon), (_, _) => action())
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        };
        _toolbar.Items.Add(button);
        return button;
    }
}
