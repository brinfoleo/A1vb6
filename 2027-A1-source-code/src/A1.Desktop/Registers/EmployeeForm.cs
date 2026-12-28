using System.Globalization;
using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Registers;

/// <summary>Funcionários, migrated from the VB6 formRHFuncionarioCadastro.</summary>
internal sealed partial class EmployeeForm : TableForm
{
    private static readonly string[] Columns =
    [
        "Comissao", "Salario", "Lgr", "Nro", "Cpl", "Bairro", "UF", "Mun", "CEP", "Mail", "Fone", "Cargo", "RG", "CPF",
        "xNome", "FolhaPonto", "CTPS", "CargaHoraria", "Assinatura", "Admissao", "NumFilhos", "NumRioCard",
        "ValeRefeicao", "ValeTransp", "Adicionais", "BcoCP", "BcoCC", "BcoAgencia", "BcoNome", "Pai", "Mae",
        "RGEmissao", "TitEleitor", "PIS", "RGExpedidor",
    ];

    // The search shows who the employee is and where they live, never pay or bank details.
    private static readonly string[] SearchOnly = ["xNome", "CPF", "Lgr", "Nro", "Cpl", "Bairro", "Mun", "UF"];

    public EmployeeForm(Services services)
        : base(services, new("rhfuncionariocadastro", Columns, SearchOnly: SearchOnly))
    {
        InitializeComponent();
        cboUF.DropDown += (_, _) => cboUF.Reload(services.Lookups.States());
        cboUF.SelectionChangeCommitted += (_, _) => cboMun.Items.Clear();
        cboMun.DropDown += (_, _) => cboMun.Reload(services.Lookups.Cities(cboUF.Value()));
        cboCargo.DropDown += (_, _) => cboCargo.Reload(
            services.Table(new("rhfuncionariocargo", ["Descricao"])).List("Descricao")
                .Select(r => $"{r.Id:00} - {r.Get("Descricao")}"));
        Start();
    }

    protected override string LegacyName => "formRHFuncionarioCadastro";

    protected override string NameColumn => "xNome";

    protected override string? Validate(Row row) => row.Get("xNome").Trim() == "" ? "Campo NOME inválido!" : null;

    // The admission date is kept as dd/MM/yyyy text.
    protected override void Adjust(Row row) =>
        row["Admissao"] = dtpAdmissao.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

    protected override void LoadLines(int id)
    {
        var stored = Repository.FindById(id)?.Get("Admissao") ?? "";
        dtpAdmissao.Value = DateTime.TryParseExact(
            stored, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
            && date >= dtpAdmissao.MinDate ? date : DateTime.Today;
    }
}
