using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Registers;

/// <summary>City codes, migrated from the VB6 formTributacaoMunicipio.</summary>
internal sealed partial class CityForm : TableForm
{
    public CityForm(Services services)
        : base(services, new("tributacaomunicipio", ["Descricao", "CodMun", "UF", "CodUF"],
            SharedRead: true, HasUserColumn: false))
    {
        InitializeComponent();
        Kind(txtCodUF, FieldKind.ReadOnly);
        cboUF.DropDown += (_, _) => cboUF.Reload(services.Lookups.States());
        cboUF.SelectionChangeCommitted += (_, _) => txtCodUF.Text = StateCode(cboUF.Value());
        Start();
    }

    protected override string LegacyName => "formTributacaoMunicipio";

    protected override IReadOnlyList<GridColumn> GridColumns =>
    [
        new("Id", "Id", 50), new("Cod. Municipio", "CodMun", 100), new("Descrição", "Descricao", 260),
        new("UF", "UF", 40), new("CodUF", "CodUF", 55),
    ];

    private string StateCode(string state) => Services
        .Table(new TableDefinition("tributacaouf", ["Sigla", "CodUF"], SharedRead: true))
        .List("Sigla")
        .FirstOrDefault(r => r.Get("Sigla").Equals(state, StringComparison.OrdinalIgnoreCase))?.Get("CodUF") ?? "";
}
