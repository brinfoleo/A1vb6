using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Registers;

/// <summary>NCM codes with their ICMS rate per state, migrated from the VB6 formTributacaoNCM.</summary>
internal sealed partial class NcmForm : TableForm
{
    private static readonly ChildTableDefinition Rates = new("tributacaoncmicms", "idNCM", ["UF", "ICMS"]);

    public NcmForm(Services services) : base(services, new("tributacaoncm", ["Descricao", "NCM", "CEST", "IPI"]))
    {
        InitializeComponent();
        txtICMS.MaxLength = 10;
        Kind(txtNCM, FieldKind.Digits);
        Kind(txtCEST, FieldKind.Digits);
        Kind(txtIPI, FieldKind.Decimal);
        Kind(txtICMS, FieldKind.Decimal);
        cboUF.DropDown += (_, _) => cboUF.Reload(services.Lookups.States());
        Configure(msfgICMS);
        msfgICMS.Columns[msfgICMS.Columns.Add("UF", "UF")].Width = 50;
        msfgICMS.Columns[msfgICMS.Columns.Add("ICMS", "ICMS (%)")].Width = 80;
        msfgICMS.CellClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                cboUF.ShowOnly(msfgICMS.Rows[e.RowIndex].Cells[0].Value?.ToString());
                txtICMS.Text = msfgICMS.Rows[e.RowIndex].Cells[1].Value?.ToString() ?? "";
            }
        };
        btoIncluir.Text = "+";
        btoExcluir.Text = "-";
        btoIncluir.Click += (_, _) => SetRate();
        btoExcluir.Click += (_, _) =>
        {
            if (msfgICMS.CurrentRow is { } row)
            {
                msfgICMS.Rows.Remove(row);
            }
        };
        Start();
    }

    protected override string LegacyName => "formTributacaoNCM";

    // The table is large; as in VB6 the grid shows only the first 200, and the search finds the rest.
    protected override int GridLimit => 200;

    protected override IReadOnlyList<GridColumn> GridColumns =>
        [new("Id", "Id", 50), new("Descrição", "Descricao", 320), new("NCM", "NCM", 80), new("IPI", "IPI", 50)];

    /// <summary>Adds the rate typed for a state, or changes it if the state is already listed.</summary>
    private void SetRate()
    {
        var state = cboUF.Value();
        if (state == "")
        {
            Messages.Info("Selecione uma Unidade Federal (UF).");
            return;
        }

        var row = msfgICMS.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => Equals(r.Cells[0].Value, state));
        if (row is null)
        {
            msfgICMS.Rows.Add(state, txtICMS.Text);
        }
        else
        {
            row.Cells[1].Value = txtICMS.Text;
        }
    }

    protected override void SaveLines(int id) => Repository.SaveChildren(Rates, id,
        msfgICMS.Rows.Cast<DataGridViewRow>().Select(r => new Row
        {
            ["UF"] = r.Cells[0].Value?.ToString() ?? "",
            ["ICMS"] = r.Cells[1].Value?.ToString() ?? "",
        }));

    // VB6 leaves the lines behind; they are removed here with their record.
    protected override void DeleteRecord(int id)
    {
        Repository.SaveChildren(Rates, id, []);
        base.DeleteRecord(id);
    }

    protected override void LoadLines(int id)
    {
        msfgICMS.Rows.Clear();
        foreach (var line in Repository.Children(Rates, id))
        {
            msfgICMS.Rows.Add(line.Get("UF"), line.Get("ICMS"));
        }
    }
}
