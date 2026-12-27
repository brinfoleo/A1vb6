using A1.Core.Common;
using A1.Core.Customers;
using MySqlConnector;

namespace A1.Desktop.Common;

/// <summary>
/// What the customer, supplier and carrier screens share: finding a record, the New, Edit, Delete,
/// Save and Cancel cycle, and clearing and locking the fields. Members are virtual rather than
/// abstract so that the Visual Studio designer can still open the screens.
/// </summary>
internal class RecordForm : CrudForm
{
    private readonly IAuditLog _audit = null!;
    private TextBox? _taxId;

    protected RecordForm() { }

    protected RecordForm(IAuditLog audit) => _audit = audit;

    /// <summary>Zero while no saved record is on the screen.</summary>
    protected int CurrentId { get; set; }

    /// <summary>For the deletion log, for example "cliente".</summary>
    protected virtual string RecordKind => "";

    protected virtual string RecordName => "";

    /// <summary>Controls that work only while browsing.</summary>
    protected virtual Control[] BrowsingOnly => [];

    protected virtual bool TaxIdEditableWhileEditing => false;

    protected virtual string DeletionDetails => $"CNPJ: {_taxId?.Text}\nNome: {RecordName}";

    protected virtual SearchResult Search(string? column, string text, SearchMode mode) => new([], []);
    protected virtual int? FindIdByTaxId(string taxId) => null;
    protected virtual void DeleteRecord(int id) { }

    /// <summary>Fills in the screen with a stored record. Returns false when it does not exist.</summary>
    protected virtual bool Display(int id) => false;

    /// <summary>Validates and stores the screen, setting <see cref="CurrentId"/>.</summary>
    protected virtual bool TrySave() => false;

    /// <summary>Sets the starting values of a new record.</summary>
    protected virtual void Prepare() { }

    /// <summary>The CNPJ/CPF field: F3 searches, Enter looks the number up.</summary>
    protected void BindTaxId(TextBox box)
    {
        _taxId = box;
        box.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.F3 && !IsEditing)
            {
                OnSearch();
            }
        };
    }

    protected static void DigitsOnly(params TextBox[] boxes)
    {
        foreach (var box in boxes)
        {
            box.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        }
    }

    protected static void BindStateAndCity(ComboBox states, ComboBox cities, ILookupRepository lookups)
    {
        states.DropDown += (_, _) => states.Reload(lookups.States());
        cities.DropDown += (_, _) =>
        {
            if (states.Value() == "")
            {
                Messages.Info("Selecione uma Unidade Federal (UF).");
                return;
            }

            cities.Reload(lookups.Cities(states.Value()));
        };
    }

    protected void ClearScreen() => Clear();

    protected void ShowRecord(int id)
    {
        Clear();
        Display(id);
    }

    protected void DisableInputs() => SetEnabled(this, false);

    protected override void OnNew()
    {
        Clear();
        SetEditing(true);
        if (_taxId is not null)
        {
            _taxId.Enabled = true;
        }

        Prepare();
        _taxId?.Focus();
    }

    protected override void OnEdit()
    {
        if (CurrentId == 0)
        {
            Messages.Info("Selecione um Registro.");
            return;
        }

        SetEditing(true);
    }

    protected override void OnDelete()
    {
        if (CurrentId == 0)
        {
            Messages.Info("Selecione um Registro.");
            return;
        }

        if (!Messages.Confirm($"Deseja realmente EXCLUIR este registro?\n\n{DeletionDetails}"))
        {
            return;
        }

        var id = CurrentId;
        DeleteRecord(id);
        Clear();
        try
        {
            _audit.RecordDeletion($"A1.Net: exclusão do {RecordKind} id={id}");
        }
        catch (MySqlException e)
        {
            Messages.Error($"Registro excluído, mas não foi possível gravar o log.\n\n{e.Message}");
        }
    }

    protected override void OnSearch()
    {
        using var search = new SearchForm(Search);
        if (search.ShowDialog(this) == DialogResult.OK)
        {
            ShowRecord(search.SelectedId);
        }
        else
        {
            Clear();
        }
    }

    protected override void OnSave()
    {
        if (!TrySave())
        {
            return;
        }

        SetEditing(false);
        // Read back so that the screen shows the text exactly as it was stored.
        ShowRecord(CurrentId);
    }

    protected override void OnCancel()
    {
        Clear();
        SetEditing(false);
    }

    protected override bool OnEnter()
    {
        if (_taxId is not null && FocusedControl() == _taxId && !IsEditing && !string.IsNullOrWhiteSpace(_taxId.Text))
        {
            if (FindIdByTaxId(_taxId.Text.Trim()) is { } id)
            {
                ShowRecord(id);
            }
            else
            {
                Messages.Info("Nenhum Registro encontrado!");
            }
        }

        return false;
    }

    protected override void OnEditingChanged()
    {
        SetEnabled(this, IsEditing);
        if (_taxId is not null)
        {
            _taxId.Enabled = !IsEditing || TaxIdEditableWhileEditing;
        }
        foreach (var control in BrowsingOnly)
        {
            control.Enabled = !IsEditing;
        }
    }

    /// <summary>A grid listing the records, which stays filled while a record is cleared or shown.</summary>
    protected virtual Control? RecordList => null;

    private void Clear()
    {
        CurrentId = 0;
        Clear(this);
    }

    private static void SetEnabled(Control parent, bool enabled)
    {
        foreach (Control control in parent.Controls)
        {
            if (control is TextBox or ComboBox or CheckBox or Button or DataGridView)
            {
                control.Enabled = enabled;
            }
            else if (control is not ToolStrip)
            {
                SetEnabled(control, enabled);
            }
        }
    }

    private void Clear(Control parent)
    {
        foreach (Control control in parent.Controls)
        {
            switch (control)
            {
                case TextBox box:
                    box.Clear();
                    break;
                case ComboBox combo:
                    combo.Items.Clear();
                    combo.Text = "";
                    break;
                case CheckBox check:
                    check.Checked = false;
                    break;
                case DataGridView grid when grid != RecordList:
                    grid.Rows.Clear();
                    break;
                case ToolStrip or DataGridView:
                    break;
                default:
                    Clear(control);
                    break;
            }
        }
    }
}
