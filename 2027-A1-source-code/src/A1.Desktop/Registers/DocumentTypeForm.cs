using A1.Core.Registers;

namespace A1.Desktop.Registers;

/// <summary>Document type, migrated from the VB6 formFinanceiroTipoDocumento.</summary>
internal sealed partial class DocumentTypeForm : TableForm
{
    public DocumentTypeForm(Services services)
        : base(services, new("financeirotipodocumento", ["Descricao", "Sigla", "Tipo", "Impressao", "FormaPgto"]))
    {
        InitializeComponent();
        Kind(txtTipo, FieldKind.Digits);
        Items(cboFormaPgto, "01  - Dinheiro", "02  - Cheque", "03  - Cartão de Crédito", "04  - Cartão de Débito",
            "05  - Crédito Loja", "10  - Vale Alimentação", "11  - Vale Refeição", "12  - Vale Presente",
            "13  - Vale Combustível", "15  - Boleto Bancário", "90  - Sem Pagamento", "99  - Outros");
        Items(cboImpressao, "01 - Boleto Bancario", "02 - Duplicata", "03 - Recibo");
        Start();
    }

    protected override string LegacyName => "formFinanceiroTipoDocumento";

    protected override string? Validate(Row row) =>
        row.Get("Impressao") == "" ? "Selecione o tipo de impressão."
        : row.Get("Sigla") == "" ? "Informe uma sigla."
        : null;
}
