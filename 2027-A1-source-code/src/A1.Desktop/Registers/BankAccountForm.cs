using A1.Core.Customers;
using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Registers;

/// <summary>Bank account, migrated from the VB6 formFinanceiroConta.</summary>
internal sealed partial class BankAccountForm : TableForm
{
    public BankAccountForm(Services services)
        : base(services, new("financeiroconta",
        [
            "Banco", "Agencia", "AgenciaDV", "Conta", "ContaDV", "DiasProtesto", "Juros", "Multa", "Carteira",
            "Convenio", "Contrato", "Variacao", "ConvenioLider", "Tipo", "Saldo",
        ]))
    {
        InitializeComponent();
        // The columns are shorter than what the VB6 screen lets the user type.
        foreach (var box in new[] { txtConta, txtTipo, txtConvenioLider, txtVariacao })
        {
            box.MaxLength = 10;
        }

        foreach (var box in new[] { txtAgencia, txtConta, txtDiasProtesto })
        {
            Kind(box, FieldKind.Digits);
        }

        Kind(txtJuros, FieldKind.Decimal);
        Kind(txtMulta, FieldKind.Decimal);
        cboBanco.DropDown += (_, _) => cboBanco.Reload(Banks());
        Start();
    }

    protected override string LegacyName => "formFinanceiroConta";

    protected override string DeletionDetails => $"Descrição.: {cboBanco.Text}";

    private IEnumerable<LookupItem> Banks() => Services
        .Table(new TableDefinition("financeirobancocadastro", ["Nome"]))
        .List("Nome")
        .Select(bank => new LookupItem(bank.Id, $"{bank.Id:000} - {bank.Get("Nome")}"));

    protected override void ShowChoice(ComboBox combo, string column, string value) =>
        combo.ShowOnly(Banks().FirstOrDefault(b => b.Id.ToString() == value));

    protected override void Adjust(Row row)
    {
        row["Banco"] = cboBanco.LookupId().ToString();
        // A new account starts at zero. Unlike VB6, editing one leaves its balance alone.
        if (row.Id == 0)
        {
            row["Saldo"] = "0.00";
        }
    }
}
