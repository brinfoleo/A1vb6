using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Chart of accounts, migrated from the VB6 formFinanceiroPlanoContas.</summary>
internal sealed partial class ChartOfAccountsForm : TableForm
{
    public ChartOfAccountsForm(Services services)
        : base(services, new("financeiroplanocontas", ["Codigo", "Descricao", "CD", "totalizador"]))
    {
        InitializeComponent();
        Kind(txtID, FieldKind.ReadOnly);
        Items(cboCD, "C - Crédito", "D - Débito");
        Start();
    }

    protected override string LegacyName => "formFinanceiroPlanoContas";

    protected override string GridOrder => "Codigo";

    protected override IReadOnlyList<GridColumn> GridColumns =>
    [
        new("ID", "Id", 45), new("Codigo", "Codigo", 90), new("Descrição", "Descricao", 280), new("CD", "CD", 40),
        new("Totalizador", "totalizador", 80, value => value == "1" ? "S" : "N"),
    ];

    // Only the initial letter is stored.
    protected override void Adjust(Row row) => row["CD"] = row.Get("CD") is { Length: > 0 } cd ? cd[..1] : "";

    protected override void ShowChoice(ComboBox combo, string column, string value) => base.ShowChoice(combo, column,
        value switch { "C" => "C - Crédito", "D" => "D - Débito", _ => value });

    protected override void LoadLines(int id) => txtID.Text = id.ToString();

    protected override string? Validate(Row row) =>
        row.Get("Codigo") == "" ? "O campo CÓDIGO não pode ser um valor vazio!"
        : row.Get("Descricao") == "" ? "O campo DESCRIÇÃO não pode ser um valor vazio!"
        : row.Get("CD") == "" ? "O campo CRÉDITO/DÉBITO não pode ser um valor vazio!"
        : null;
}
