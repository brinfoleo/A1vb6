using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Job title, migrated from the VB6 formRHFuncionarioCargo.</summary>
internal sealed partial class JobTitleForm : TableForm
{
    public JobTitleForm(Services services)
        : base(services, new("rhfuncionariocargo", ["Descricao"], SharedRead: true))
    {
        InitializeComponent();
        Start();
    }

    protected override string LegacyName => "formRHFuncionarioCargo";

    protected override IReadOnlyList<GridColumn> GridColumns => [new("Id", "Id", 50), new("Cargo", "Descricao", 320)];
}
