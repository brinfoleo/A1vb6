using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Depósito, migrated from the VB6 formEstoqueDeposito.</summary>
internal sealed partial class WarehouseForm : TableForm
{
    public WarehouseForm(Services services) : base(services, new("estoquedeposito", ["Descricao", "Sigla"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formEstoqueDeposito";
}
