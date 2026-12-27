using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>State codes and ICMS rates, migrated from the VB6 formTributacaoUF.</summary>
internal sealed partial class StateTaxForm : TableForm
{
    public StateTaxForm(Services services)
        : base(services, new("tributacaouf", ["Descricao", "Sigla", "ICMS", "ICMSInt", "ICMSFECP", "CodUF"], SharedRead: true))
    {
        InitializeComponent();
        foreach (var box in new[] { txtICMS, txtICMSInt, txtICMSFECP })
        {
            Kind(box, FieldKind.Decimal);
        }

        Start();
    }

    protected override string LegacyName => "formTributacaoUF";

    protected override string GridOrder => "Sigla";

    protected override IReadOnlyList<GridColumn> GridColumns =>
    [
        new("Id", "Id", 40), new("Descrição", "Descricao", 180), new("Sigla", "Sigla", 45),
        new("ICMS Interestadual", "ICMS", 110), new("ICMS Interna", "ICMSInt", 90),
        new("FECP", "ICMSFECP", 50), new("Cod.UF", "CodUF", 55),
    ];
}
