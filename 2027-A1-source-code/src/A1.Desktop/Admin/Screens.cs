using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>Choice lists shared by the editors.</summary>
internal static class Lists
{
    public static Func<IEnumerable<(string, string)>> Table(
        Services services, string table, Func<IReadOnlyDictionary<string, string>, string> text,
        string key = "Id", bool shared = false) =>
        () => services.Rows.Rows(table, key, shared).Select(r => (r[key], text(r)));

    public static Func<IEnumerable<(string, string)>> Fixed(params (string, string)[] items) => () => items;

    public static Func<IReadOnlyDictionary<string, string>, string> Numbered(string column) =>
        r => $"{int.Parse(r["Id"], CultureInfo.InvariantCulture):000} - {r.GetValueOrDefault(column)}";

    public static Func<IEnumerable<(string, string)>> Chart(Services services) => Table(
        services, "financeiroplanocontas",
        r => $"{int.Parse(r["Id"], CultureInfo.InvariantCulture):000} - ({r["Codigo"]}) {r["Descricao"]}");
}

/// <summary>Empresa, migrated from the VB6 formEmpresas.</summary>
internal sealed class CompanyForm(Services services) : EditorForm(services, new(
    "Empresa - Cadastro", "empresas", "formEmpresas", Fields())
{
    FixedId = services.CompanyId,
    Shared = true,
    Validate = v => v["CNPJ"].Trim() == "" || v["Nome"].Trim() == "" ? "Informe o CNPJ e o nome da empresa." : null,
})
{
    private static List<EditorField> Fields()
    {
        List<EditorField> Tab(string tab, params (string Column, string Label)[] fields) =>
            [.. fields.Select(f => new EditorField(f.Column, f.Label, EditorKind.Text, tab))];

        return
        [
            .. Tab("Empresa", ("CNPJ", "CNPJ"), ("Nome", "Nome"), ("Fant", "Nome fantasia"), ("Lgr", "Endereço"),
                ("Nro", "Número"), ("Cpl", "Complemento"), ("Bairro", "Bairro"), ("Mun", "Município"), ("UF", "UF"),
                ("CEP", "CEP"), ("Pais", "País"), ("Fone", "Telefone"), ("Mail", "E-mail")),
            .. Tab("Fiscal", ("IE", "Inscrição estadual"), ("IEST", "IE substituto"), ("IM", "Inscrição municipal"),
                ("CNAE", "CNAE"), ("RegimeTrib", "Regime tributário"), ("TipoAtividade", "Tipo de atividade"),
                ("PISCST", "CST PIS"), ("PISAliquota", "Alíquota PIS"), ("COFINSCST", "CST COFINS"),
                ("COFINSAliquota", "Alíquota COFINS"), ("Suframa", "SUFRAMA"), ("fLogotipo", "Arquivo do logotipo")),
            .. Tab("Contabilista", ("ContNome", "Nome"), ("ContCNPJ", "CNPJ do escritório"), ("ContRCPF", "CPF"),
                ("ContRCRC", "CRC"), ("ContRNome", "Responsável"), ("ContRFone", "Telefone do responsável"),
                ("ContRMail", "E-mail do responsável"), ("ContEndereco", "Endereço"), ("ContNumero", "Número"),
                ("ContComplemento", "Complemento"), ("ContBairro", "Bairro"), ("ContMunicipio", "Município"),
                ("ContUF", "UF"), ("ContCEP", "CEP"), ("ContFone1", "Telefone 1"), ("ContFone2", "Telefone 2"),
                ("ContMail", "E-mail"), ("ContIE", "IE"), ("ContIM", "IM"), ("ContCodigoID", "Código")),
        ];
    }
}

/// <summary>Configurações, migrated from the VB6 formConfiguracoes.</summary>
internal sealed class SettingsForm(Services services) : EditorForm(services, new(
    "Configurações", "configuracoes", "formConfiguracoes", Fields(services))
{
    FixedId = services.Rows.Rows("configuracoes").Select(r => int.Parse(r["Id"], CultureInfo.InvariantCulture))
        .FirstOrDefault(),
})
{
    private static List<EditorField> Fields(Services services)
    {
        static EditorField F(string tab, string column, string label, EditorKind kind = EditorKind.Text) =>
            new(column, label, kind, tab);
        const string Nfe = "NF-e", Folders = "Pastas UniNFe", Mail = "E-mail", General = "Geral";
        return
        [
            new("Ambiente", "Ambiente", EditorKind.Choice, Nfe, Lists.Fixed(("1", "1 - Produção"), ("2", "2 - Homologação"))),
            F(Nfe, "TipoEmissao", "Tipo de emissão"), F(Nfe, "EstadoUF", "Código da UF"), F(Nfe, "fusoHorario", "Fuso horário"),
            F(Nfe, "NFePrazoCancelamento", "Prazo cancelamento (horas)"),
            F(Nfe, "BloqueionNFManual", "Bloquear nº manual", EditorKind.Check),
            F(Nfe, "EmissaoNFesPV", "Emitir várias NF-e por PV", EditorKind.Check),
            F(Nfe, "InserirNomeVendXML", "Nome do vendedor no XML", EditorKind.Check),
            F(Nfe, "TranspVolumes", "Informar volumes", EditorKind.Check), F(Nfe, "CodProdImpresso", "Código do produto impresso"),
            F(Nfe, "DataContigencia", "Data contingência"), F(Nfe, "HoraContigencia", "Hora contingência"),
            F(Nfe, "MotivoContigencia", "Motivo contingência"),
            F(Folders, "pEnvio", "Envio", EditorKind.Raw), F(Folders, "pRetorno", "Retorno", EditorKind.Raw),
            F(Folders, "pEnviados", "Enviados", EditorKind.Raw), F(Folders, "pErro", "Erro", EditorKind.Raw),
            F(Folders, "pBackup", "Backup", EditorKind.Raw), F(Folders, "pValidar", "Validar", EditorKind.Raw),
            F(Folders, "pUniDANFe", "UniDANFe", EditorKind.Raw), F(Folders, "pFileArmazenamento", "Armazenamento", EditorKind.Raw),
            F(Folders, "pXMLFornecedor", "XML de fornecedores", EditorKind.Raw),
            F(Mail, "MailSMTP", "Servidor SMTP", EditorKind.Raw), F(Mail, "MailSMTPPorta", "Porta"),
            F(Mail, "MailLogin", "Login", EditorKind.Raw), F(Mail, "MailSenha", "Senha", EditorKind.Password),
            F(Mail, "MailEndereco", "Endereço remetente", EditorKind.Raw), F(Mail, "eMailCC", "Cópia para", EditorKind.Raw),
            F(Mail, "MailAutenticacao", "Autenticação", EditorKind.Check), F(Mail, "MailRecCopia", "Receber cópia", EditorKind.Check),
            F(General, "cDecMoeda", "Casas decimais (moeda)"), F(General, "cDecQtd", "Casas decimais (quantidade)"),
            new("EstoqueDepositoPadrao", "Depósito padrão", EditorKind.Choice, General,
                Lists.Table(services, "estoquedeposito", Lists.Numbered("Descricao"))),
            F(General, "ClienteLimiteCredito", "Controlar limite de crédito", EditorKind.Check),
            F(General, "EstoqueAtualizarCusto", "Atualizar custo na entrada", EditorKind.Check),
            F(General, "FornecedorTpDoc", "Fornecedor: tipo documento"),
            F(General, "FornecedorCC", "Fornecedor: centro de custo"),
            F(General, "FornecedorPlanoContas", "Fornecedor: plano de contas"),
            F(General, "InicioValidadeCertDigital", "Certificado: início"),
            F(General, "FinalValidadeCertDigital", "Certificado: fim"),
        ];
    }
}

/// <summary>Contas fixas, migrated from the VB6 formFinanceiroContasPRFixa.</summary>
internal sealed class RecurringForm : EditorForm
{
    public RecurringForm(Services services) : base(services, new(
        "Contas a Pagar/Receber Fixas", "financeirocontasprfixa", "formFinanceiroContasPRFixa",
        [
            new("Descricao", "Descrição"),
            new("ContaPR", "Tipo", EditorKind.Choice, Choices: Lists.Fixed(("P", "Conta a pagar"), ("R", "Conta a receber"))),
            new("nFatura", "Nº da fatura"),
            new("vFatura", "Valor (ex.: 150.00)"),
            new("VencDia", "Dia do vencimento"),
            new("VencInicial", "Primeiro vencimento", EditorKind.Date),
            new("VencFinal", "Último vencimento", EditorKind.Date),
            new("AntSabDom", "Antecipar sáb./dom.", EditorKind.Check),
            new("Nome", "Sacado/Cedente"),
            new("CNPJ", "CNPJ/CPF"),
            new("CentroCusto", "Centro de custos", EditorKind.Choice,
                Choices: Lists.Table(services, "financeirocentrocustos", Lists.Numbered("Descricao"))),
            new("TpDocumento", "Documento", EditorKind.Choice,
                Choices: Lists.Table(services, "financeirotipodocumento", Lists.Numbered("Descricao"))),
            new("PlanoContas", "Plano de contas", EditorKind.Choice, Choices: Lists.Chart(services)),
            new("Obs", "Observações", EditorKind.Multiline),
            new("Meses", "Meses", EditorKind.Months),
        ])
    {
        Describe = r => $"{r["Descricao"]} (dia {r["VencDia"]})",
        OrderBy = "Descricao",
        Validate = v =>
            v["Descricao"].Trim() == "" ? "Informe a descrição." :
            !int.TryParse(v["VencDia"], out var day) || day is < 1 or > 31 ? "Informe o dia do vencimento (1 a 31)." :
            !decimal.TryParse(v["vFatura"], NumberStyles.Number, CultureInfo.InvariantCulture, out var value) || value <= 0
                ? "Informe o valor com ponto decimal (ex.: 150.00)." :
            v["VencInicial"] == "" || v["VencFinal"] == "" ? "Informe o primeiro e o último vencimento." :
            v["Meses"] == "" ? "Selecione ao menos um mês." : null,
    })
    {
        var generate = Grids.Button("&Gerar mês atual", 566, 516, () =>
        {
            var created = services.Recurring.Generate(DateOnly.FromDateTime(DateTime.Today));
            Messages.Info($"{created} título(s) gerado(s) para este mês.");
        }, 130);
        generate.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
        Controls.Add(generate);
    }
}
