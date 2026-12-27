using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;

namespace A1.Data;

/// <summary>Reads what is needed to build an invoice from a pre-sale.</summary>
public sealed partial class NfeIssueRepository(Database database, Session session) : INfeIssueRepository
{
    private (string, object?) Company => ("@company", session.CompanyId);

    public IReadOnlyList<LookupItem> InvoiceTypes() => database.Query(
        "SELECT Id, Descricao FROM faturamentotiponotafiscal WHERE Id_Empresa = @company ORDER BY Id",
        r => new LookupItem(r.Number("Id"), $"{r.Number("Id"):000} - {r.Text("Descricao")}"), Company);

    public NfeRow? Config() => Rows("SELECT * FROM configuracoes WHERE Id_Empresa = @company").FirstOrDefault();

    public NfeRow? InvoiceType(int id) => One("faturamentotiponotafiscal", id);

    public NfeRow? PreSale(int id) => One("faturamentopv", id);

    public NfeRow? Customer(int id) => One("clientes", id);

    public IssueSource Source(int preSaleId, int typeId)
    {
        var config = Config()
            ?? throw new IssueException("Configurações da empresa não encontradas.");
        var sale = PreSale(preSaleId) ?? throw new IssueException($"Pré-venda {preSaleId} não encontrada.");
        var type = InvoiceType(typeId) ?? throw new IssueException("Tipo de nota fiscal não encontrado.");
        var customer = Customer(Number(sale["IdCliente"]))
            ?? throw new IssueException("Cliente não cadastrado. Informe o código do cliente na pré-venda.");
        var company = Rows("SELECT * FROM empresas WHERE Id = @company").FirstOrDefault()
            ?? throw new IssueException("Empresa não encontrada.");

        var items = Children("faturamentopvitens", preSaleId);
        var products = items.Select(i => Number(i["idProduto"])).Where(id => id != 0).Distinct()
            .Select(id => (Id: id, Row: One("estoqueproduto", id)))
            .Where(p => p.Row is not null)
            .ToDictionary(p => p.Id, p => p.Row!);
        var codes = items.Select(i => (i.Raw("NCM") ?? "").Trim())
            .Concat(products.Values.Select(p => p["NCM"].Trim()))
            .Where(c => c != "").Distinct().ToList();

        var recipientUf = customer["UF"];
        var ncms = new Dictionary<string, NfeRow>();
        var rates = new Dictionary<string, string>();
        foreach (var code in codes)
        {
            var ncm = Rows("SELECT * FROM tributacaoncm WHERE Id_Empresa = @company AND NCM = @ncm",
                ("@ncm", code)).FirstOrDefault();
            if (ncm is null)
            {
                continue;
            }

            ncms[code] = ncm;
            var rate = Rows(
                "SELECT ICMS FROM tributacaoncmicms WHERE Id_Empresa = @company AND idNCM = @id AND UF = @uf",
                ("@id", ncm["Id"]), ("@uf", recipientUf)).FirstOrDefault();
            if (rate is not null)
            {
                rates[code] = rate["ICMS"];
            }
        }

        var companyState = State(company["UF"]);
        var recipientState = State(recipientUf);
        var carrierId = Number(sale["Transportadora"]);
        var accountId = Number(type["Conta"]);
        var salesRep = Number(NfeIssueRules.SalesRepId(customer, sale));

        return new IssueSource
        {
            PreSale = sale,
            PreSaleItems = items,
            PreSaleCharges = Children("faturamentopvcobranca", preSaleId),
            Customer = customer,
            Company = company,
            InvoiceType = type,
            CfopTable = Rows(
                "SELECT * FROM faturamentotiponotafiscalcfop WHERE Id_Empresa = @company AND idTipoNotaFiscal = @id " +
                "ORDER BY Id", ("@id", typeId)),
            Config = config,
            Products = products,
            Ncms = ncms,
            NcmRates = rates,
            CompanyState = companyState,
            RecipientState = recipientState,
            CompanyCityCode = CityCode(companyState, company["mun"]),
            RecipientCityCode = CityCode(recipientState, customer["xmun"]),
            DeliveryCityCode = customer["entrega"].Trim() == "1"
                ? CityCode(State(customer["entregauf"]), customer["entregamun"])
                : "",
            CountryCode = Rows("SELECT codigo FROM tributacaopais WHERE pais = @name", ("@name", company["pais"]))
                .FirstOrDefault()?["codigo"] ?? "0",
            Terms = Rows(
                "SELECT * FROM financeirocondicoespagamentoparcelas WHERE Id_Empresa = @company " +
                "AND IdCondicoes = @id ORDER BY Parcela", ("@id", Number(sale["CondicoesPagamento"]))),
            Carrier = carrierId == 0 ? null : One("transportadoras", carrierId),
            Account = accountId == 0 ? null : One("financeiroconta", accountId),
            SalesRep = salesRep == 0 ? null : One("rhfuncionariocadastro", salesRep),
        };
    }

    private NfeRow State(string uf) =>
        Rows("SELECT * FROM tributacaouf WHERE Sigla = @uf", ("@uf", uf.Trim())).FirstOrDefault()
        ?? throw new IssueException($"Estado '{uf}' não encontrado na tabela de tributação.");

    private string CityCode(NfeRow state, string city) =>
        Rows("SELECT CodMun FROM tributacaomunicipio WHERE codUF = @state AND Descricao = @name",
            ("@state", state["codUF"]), ("@name", city)).FirstOrDefault()?["CodMun"] ?? "";

    private NfeRow? One(string table, int id) =>
        Rows($"SELECT * FROM {table} WHERE Id_Empresa = @company AND Id = @id", ("@id", id)).FirstOrDefault();

    private List<NfeRow> Children(string table, int preSaleId) =>
        Rows($"SELECT * FROM {table} WHERE Id_Empresa = @company AND idPV = @id ORDER BY Id", ("@id", preSaleId));

    private List<NfeRow> Rows(string sql, params (string Name, object? Value)[] parameters) =>
        database.Query(sql, NfeRepository.ReadRow, [Company, .. parameters]);

    private static int Number(string value) => int.TryParse(value.Trim(), out var number) ? number : 0;
}
