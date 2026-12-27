using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Tax situation codes, migrated from the VB6 formTributacaoCST.</summary>
internal sealed partial class CstForm : TableForm
{
    public CstForm(Services services)
        : base(services, new("tributacaocst", ["Descricao", "CST", "Tabela"], SharedRead: true))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formTributacaoCST";

    protected override IReadOnlyList<GridColumn> GridColumns =>
        [new("Id", "Id", 45), new("Descrição", "Descricao", 320), new("CST", "CST", 60), new("Tabela", "Tabela", 70)];
}
