using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Subgrupo de produtos, migrated from the VB6 formEstoqueSubGrupo.</summary>
internal sealed partial class ProductSubgroupForm : TableForm
{
    public ProductSubgroupForm(Services services) : base(services, new("estoquesubgrupo", ["Descricao", "Sigla"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formEstoqueSubGrupo";
}
