using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Unidade de medida, migrated from the VB6 formEstoqueUnidadeMedida.</summary>
internal sealed partial class UnitOfMeasureForm : TableForm
{
    public UnitOfMeasureForm(Services services) : base(services, new("estoqueunidademedida", ["Descricao", "Sigla"]))
    {
        InitializeComponent();
        Kind(txtSigla, FieldKind.Upper);
        Start();
    }

    protected override string LegacyName => "formEstoqueUnidadeMedida";
}
