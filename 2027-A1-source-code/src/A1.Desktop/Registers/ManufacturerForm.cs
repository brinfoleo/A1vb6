using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Fabricante, migrated from the VB6 formEstoqueFabricante.</summary>
internal sealed partial class ManufacturerForm : TableForm
{
    public ManufacturerForm(Services services) : base(services, new("estoquefabricante", ["Descricao", "Sigla"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formEstoqueFabricante";
}
