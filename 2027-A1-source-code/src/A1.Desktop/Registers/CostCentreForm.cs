using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Centro de custos, migrated from the VB6 formFinanceiroCentroCustos.</summary>
internal sealed partial class CostCentreForm : TableForm
{
    public CostCentreForm(Services services) : base(services, new("financeirocentrocustos", ["Descricao", "Sigla"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formFinanceiroCentroCustos";
}
