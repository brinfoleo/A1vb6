using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Bank, migrated from the VB6 formFinanceiroBancoCadastro.</summary>
internal sealed partial class BankForm : TableForm
{
    public BankForm(Services services) : base(services, new("financeirobancocadastro", ["Nome", "Numero"]))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formFinanceiroBancoCadastro";

    protected override string NameColumn => "Nome";

    protected override string? Validate(Row row) =>
        row.Get("Nome") == "" ? "Informe o nome do banco."
        : row.Get("Numero") == "" ? "Informe o número do banco."
        : null;
}
