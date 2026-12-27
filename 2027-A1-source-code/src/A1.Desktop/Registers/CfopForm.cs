using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Fiscal operation codes (CFOP), migrated from the VB6 formTributacaoCFOP.</summary>
internal sealed partial class CfopForm : TableForm
{
    public CfopForm(Services services)
        : base(services, new("tributacaocfop", ["Situacao", "Tipo", "cCFOP", "Descricao"], SharedRead: true))
    {
        InitializeComponent();
        Kind(txtcCFOP, FieldKind.Digits);
        txtDescricao.Multiline = true;
        Items(cboSituacao, "0 - Entrada", "1 - Saída");
        Items(cboTipo, "0 - Interna", "1 - Interestadual", "2 - Importação");
        Start();
    }

    protected override string LegacyName => "formTributacaoCFOP";

    protected override string GridOrder => "cCFOP";

    protected override IReadOnlyList<GridColumn> GridColumns =>
    [
        new("Id", "Id", 45), new("Situação", "Situacao", 80), new("Tipo", "Tipo", 100),
        new("CFOP", "cCFOP", 50), new("Descrição", "Descricao", 400),
    ];
}
