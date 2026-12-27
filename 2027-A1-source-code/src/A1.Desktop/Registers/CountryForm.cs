using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Country codes, migrated from the VB6 formTributacaoPais.</summary>
internal sealed partial class CountryForm : TableForm
{
    public CountryForm(Services services) : base(services, new("tributacaopais", ["Pais", "Codigo"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formTributacaoPais";

    protected override string NameColumn => "Pais";

    protected override IReadOnlyList<GridColumn> GridColumns =>
        [new("Id", "Id", 50), new("Codigo", "Codigo", 80), new("Pais", "Pais", 260)];
}
