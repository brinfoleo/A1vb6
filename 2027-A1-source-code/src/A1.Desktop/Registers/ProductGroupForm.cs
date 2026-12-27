using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Grupo de produtos, migrated from the VB6 formEstoqueGrupos.</summary>
internal sealed partial class ProductGroupForm : TableForm
{
    public ProductGroupForm(Services services) : base(services, new("estoquegrupos", ["Descricao", "Sigla"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formEstoqueGrupos";
}
