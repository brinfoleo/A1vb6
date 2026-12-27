using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Tipos de movimento de estoque, migrated from the VB6 formEstoqueMovimento.</summary>
internal sealed partial class MovementTypeForm : TableForm
{
    public MovementTypeForm(Services services) : base(services, new("estoquemovimento", ["Acao", "Sigla", "Descricao"]))
    {
        InitializeComponent();
        Items(cboAcao, "SOMAR (+)", "SUBTRAIR (-)", "NENHUM");
        Start();
    }

    protected override string LegacyName => "formEstoqueMovimento";
}
