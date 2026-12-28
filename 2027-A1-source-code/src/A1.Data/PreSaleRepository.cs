using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Sales;
using A1.Core.Stock;
using MySqlConnector;

namespace A1.Data;

/// <summary>Reads and writes pre-sales in the format of the VB6 system, so that both can be used.</summary>
public sealed class PreSaleRepository(Database database, Session session) : IPreSaleRepository
{
    private const string Header = "faturamentopv";
    private const string Lines = "faturamentopvitens";
    private const string Payments = "faturamentopvcobranca";

    private readonly Headers _headers = new(database, session);
    private readonly Catalogue _catalogue = new(database, session);

    private (string, object?) Scope => ("@company", session.CompanyId);

    public PreSale? Find(int id) => _headers.FindById(id) is { } preSale ? WithChildren(preSale) : null;

    public SearchResult Search(string? column, string text, SearchMode mode) => _headers.Search(column, text, mode);

    public SearchResult SearchProducts(string? column, string text, SearchMode mode) =>
        _catalogue.Search(column, text, mode);

    public int Save(PreSale preSale)
    {
        var settings = Settings();
        var costs = preSale.Items.Select(i => i.ProductId).Distinct().ToDictionary(id => id, CostOf);
        var isNew = preSale.Id == 0;
        Func<string, string> format = isNew ? LegacyText.ForInsert : LegacyText.ForUpdate;

        return database.InTransaction("Save pre-sale", transaction =>
        {
            var values = Stamped(HeaderValues(preSale, settings.MoneyDecimals, format));
            var id = preSale.Id;
            if (isNew)
            {
                id = Insert(transaction, Header, values);
            }
            else
            {
                var assignments = string.Join(", ", values.Select(v => $"{v.Column} = @{v.Column}"));
                transaction.Execute(
                    $"UPDATE {Header} SET {assignments} WHERE Id_Empresa = @company AND Id = @id",
                    [.. values.Select(v => ("@" + v.Column, v.Value)), Scope, ("@id", id)]);
                DeleteChildren(transaction, id);
            }

            foreach (var item in preSale.Items)
            {
                Insert(transaction, Lines, Stamped(ItemValues(id, item, costs[item.ProductId], settings.MoneyDecimals)));
            }

            foreach (var instalment in preSale.Instalments)
            {
                Insert(transaction, Payments, Stamped(
                [
                    ("idPV", id), ("Parcela", instalment.Number), ("Vencimento", Sql(instalment.DueDate)),
                    ("Valor", PreSaleRules.Stored(instalment.Value, settings.MoneyDecimals)),
                ]));
            }

            return id;
        });
    }

    // VB6 removed the line whose own Id equalled the pre-sale number; all the lines of the pre-sale are meant.
    public void Delete(int id) => database.InTransaction("Delete pre-sale", transaction =>
    {
        transaction.Execute($"DELETE FROM {Header} WHERE Id_Empresa = @company AND Id = @id", Scope, ("@id", id));
        DeleteChildren(transaction, id);
        return 0;
    });

    public bool HasInvoice(int id) => database.Query(
        "SELECT Id FROM faturamentonfe WHERE Id_Empresa = @company AND ger_idPV = @id LIMIT 1",
        r => 1, Scope, ("@id", id)).Count > 0;

    public PreSaleSettings Settings() => database.Query(
        "SELECT cDecMoeda, cDecQtd, EstoqueDepositoPadrao, GerClientesVisualizarOutrosFunc, EmissaoNFesPV " +
        "FROM configuracoes WHERE Id_Empresa = @company",
        r => new PreSaleSettings(
            r.Text("cDecMoeda") == "" ? 2 : r.Number("cDecMoeda"),
            r.Text("cDecQtd") == "" ? 2 : r.Number("cDecQtd"),
            r.Number("EstoqueDepositoPadrao"),
            r.Number("GerClientesVisualizarOutrosFunc") != 0,
            r.Number("EmissaoNFesPV") == 1),
        Scope).FirstOrDefault() ?? new PreSaleSettings(2, 2, 0, false, false);

    public Seller Seller() => database.Query(
        "SELECT Usu_Nome, Usu_SuperUsuario FROM usugerenciador WHERE Id = @user",
        r => new Seller(r.Text("Usu_Nome"), r.Number("Usu_SuperUsuario") != 0),
        ("@user", session.UserId)).FirstOrDefault() ?? new Seller("", false);

    public CompanyHeader Company() => database.Query(
        "SELECT Nome, CNPJ, IE, Lgr, Nro, Bairro, Mun, UF, Fone FROM empresas WHERE Id = @company",
        r => new CompanyHeader(
            r.Text("Nome"), r.Text("CNPJ"), r.Text("IE"),
            $"{r.Text("Lgr")} {r.Text("Nro")} - {r.Text("Bairro")} {r.Text("Mun")}/{r.Text("UF")}",
            r.Text("Fone"), r.Text("UF")),
        Scope).FirstOrDefault() ?? new CompanyHeader("", "", "", "", "", "");

    public IReadOnlyList<LookupItem> Customers(string namePrefix) => database.Query(
        "SELECT Id, xNome FROM clientes WHERE Id_Empresa = @company AND xNome LIKE @prefix ORDER BY xNome",
        r => new LookupItem(r.Number("Id"), $"{r.Number("Id"):000000} - {r.Text("xNome")}"),
        Scope, ("@prefix", namePrefix + "%"));

    public IReadOnlyList<InstalmentTerm> Terms(int paymentTermsId) => database.Query(
        "SELECT DiasCorridos, Percentual FROM financeirocondicoespagamentoparcelas " +
        "WHERE Id_Empresa = @company AND IDCondicoes = @id ORDER BY Parcela",
        r => new InstalmentTerm(r.Number("DiasCorridos"), ProductRules.Number(r.Text("Percentual"))),
        Scope, ("@id", paymentTermsId));

    public ProductForSale? Product(int id) => database.Query(
        "SELECT Id, Referencia, Descricao, Unidade, NCM, ICMSCST, Preco, IPIAliquota FROM estoqueproduto " +
        "WHERE Id_Empresa = @company AND Id = @id" + DefaultWarehouse.Condition,
        r => new ProductForSale(
            r.Number("Id"), r.Text("Referencia"), r.Text("Descricao"), r.Text("Unidade"), r.Text("NCM"),
            r.Text("ICMSCST"), ProductRules.Number(r.Text("Preco")), ProductRules.Number(r.Text("IPIAliquota"))),
        Scope, ("@id", id), DefaultWarehouse.Parameter(database, session)).FirstOrDefault();

    public IReadOnlyList<LookupItem> Products(string descriptionPrefix, int warehouse) => database.Query(
        "SELECT Id, Descricao FROM estoqueproduto WHERE Status = 'ATIVO' AND Id_Empresa = @company " +
        "AND Descricao LIKE @prefix" + DefaultWarehouse.Condition + " ORDER BY Descricao LIMIT 200",
        r => new LookupItem(r.Number("Id"), $"{r.Number("Id"):000000}  {r.Text("Descricao")}"),
        Scope, ("@warehouse", warehouse), ("@prefix", descriptionPrefix.Replace("%", "\\%") + "%"));

    public StateRates? Rates(string state) => database.Query(
        "SELECT ICMS, ICMSInt, ICMSFECP FROM tributacaouf WHERE Sigla = @state LIMIT 1",
        r => new StateRates(
            ProductRules.Number(r.Text("ICMS")), ProductRules.Number(r.Text("ICMSInt")),
            ProductRules.Number(r.Text("ICMSFECP"))),
        ("@state", state.Trim())).FirstOrDefault();

    public decimal? NcmRate(string ncm, string state)
    {
        var found = database.Query(
            "SELECT i.ICMS FROM tributacaoncm n JOIN tributacaoncmicms i ON i.idNCM = n.Id " +
            "WHERE n.Id_Empresa = @company AND i.Id_Empresa = @company AND n.NCM = @ncm AND i.UF = @state LIMIT 1",
            r => r.Text("ICMS"), Scope, ("@ncm", ncm), ("@state", state.Trim()));
        return found.Count == 0 || found[0].Trim() == "" ? null : ProductRules.Number(found[0]);
    }

    // The invoice tables have no index to join on, so two simple reads are used.
    public LastSale? LastSale(int customerId, int productId)
    {
        if (customerId == 0 || productId == 0)
        {
            return null;
        }

        var lines = database.Query(
            "SELECT IdNFe, det_xProd, det_qCom, det_uCom, det_vUnCom FROM faturamentonfeitens " +
            "WHERE det_idProduto = @id ORDER BY Id DESC LIMIT 500",
            r => (Invoice: r.Text("IdNFe"), Sale: new LastSale(
                "", r.Text("det_xProd"), r.Text("det_qCom"), r.Text("det_uCom"), r.Text("det_vUnCom"))),
            ("@id", productId));
        if (lines.Count == 0)
        {
            return null;
        }

        var keys = lines.Select(l => l.Invoice).Distinct().ToList();
        var names = string.Join(", ", keys.Select((_, i) => $"@k{i}"));
        var invoice = database.Query(
            "SELECT IdNFe, ide_dEmi FROM faturamentonfe " +
            $"WHERE Id_Empresa = @company AND dest_idDest = @customer AND IdNFe IN ({names}) ORDER BY Id DESC LIMIT 1",
            r => (Key: r.Text("IdNFe"), Date: r.Text("ide_dEmi")),
            [Scope, ("@customer", customerId), .. keys.Select((k, i) => ($"@k{i}", (object?)k))]);
        return invoice.Count == 0
            ? null
            : lines.First(l => l.Invoice == invoice[0].Key).Sale with { IssueDate = invoice[0].Date };
    }

    private PreSale WithChildren(PreSale preSale)
    {
        preSale.Items.AddRange(database.Query(
            $"SELECT * FROM {Lines} WHERE Id_Empresa = @company AND idPV = @id ORDER BY Id",
            ReadItem, Scope, ("@id", preSale.Id)));
        preSale.Instalments.AddRange(database.Query(
            $"SELECT Parcela, Vencimento, Valor FROM {Payments} WHERE Id_Empresa = @company AND idPV = @id ORDER BY Parcela",
            r => new Instalment(r.Number("Parcela"), r.Date("Vencimento") ?? default, Money(r, "Valor")),
            Scope, ("@id", preSale.Id)));
        return preSale;
    }

    private static PreSaleItem ReadItem(MySqlDataReader r) => new()
    {
        ProductId = r.Number("idProduto"),
        Reference = r.Text("referencia"),
        Description = r.Text("descricao"),
        Ncm = r.Text("NCM"),
        Cst = r.Text("CST"),
        Unit = r.Text("unidade"),
        Quantity = Money(r, "quantidade"),
        UnitPrice = Money(r, "ValorUnitario"),
        Subtotal = Money(r, "VlItem"),
        IpiValue = Money(r, "VlIPI"),
        Discount = Money(r, "DescItem"),
        Total = Money(r, "TotalProduto"),
        IpiRate = Money(r, "ipi"),
        IcmsRate = Money(r, "pICMS"),
        SubstitutionBase = Money(r, "vBCICMSST"),
        SubstitutionValue = Money(r, "vICMSST"),
        FcpRate = Money(r, "pICMSFCP"),
        OrderNumber = r.Text("nPedido"),
        OrderLine = r.Text("iPedido"),
        Notes = r.Text("Obs"),
        InvoiceDescription = r.Text("ComplDescricaoNFe"),
        // Lines written before the column existed count in the total.
        CountsInTotal = r.Text("indTot") != "0",
    };

    private static decimal Money(MySqlDataReader reader, string column) => ProductRules.Number(reader.Text(column));

    private static string Sql(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    private static (string Column, object? Value)[] HeaderValues(PreSale p, int decimals, Func<string, string> format)
    {
        object? Text(string value) => string.IsNullOrWhiteSpace(value) ? null : format(value.Trim());
        string Amount(decimal value) => PreSaleRules.Stored(value, decimals);

        return
        [
            ("status", p.Status == 0 ? null : p.Status), ("Emissao", Sql(p.IssueDate)), ("IdCliente", p.CustomerId),
            ("Cliente", Text(p.CustomerName)), ("Tel", Text(p.Phone)), ("CNPJ", Text(p.TaxId)), ("UF", Text(p.State)),
            ("Transportadora", p.CarrierId), ("Vendedor", Text(p.SalesRep)),
            ("CondicoesPagamento", p.PaymentTermsId.ToString("000", CultureInfo.InvariantCulture)),
            ("FormaPagamento", p.DocumentTypeId.ToString("000", CultureInfo.InvariantCulture)),
            ("PrazoEntrega", Text(p.DeliveryTime)), ("RefCliente", Text(p.CustomerReference)), ("Obs", Text(p.Notes)),
            ("Itens", p.Items.Count.ToString("00000", CultureInfo.InvariantCulture)),
            ("VlMercadoria", Amount(p.Totals.Goods)), ("VlIPI", Amount(p.Totals.Ipi)),
            ("Desconto", Amount(p.Totals.Discount)), ("Frete", Amount(p.Freight)), ("Seguro", Amount(p.Insurance)),
            ("Outros", Amount(p.OtherCosts)), ("vICMSST", Amount(p.Totals.Substitution)),
            ("bcICMS", (int)(p.MaterialUse ?? MaterialUse.Industrialisation)), ("VlTotalPV", Amount(p.Totals.Total)),
            ("FreteConta", p.FreightPaidByRecipient ? 1 : 0), ("transp_RetEnt", p.Delivered ? 1 : 0),
            ("Validade", Text(p.ValidityDays)), ("transp_qVol", Text(p.VolumeQuantity)),
            ("transp_esp", Text(p.VolumeKind)), ("transp_marca", Text(p.VolumeBrand)),
            ("transp_nVol", Text(p.VolumeNumber)), ("transp_pesoL", Text(p.NetWeight)),
            ("transp_pesoB", Text(p.GrossWeight)),
        ];
    }

    private static (string Column, object? Value)[] ItemValues(
        int preSaleId, PreSaleItem i, (string Cost, string Unit) product, int decimals)
    {
        // The lines are always rewritten, and VB6 writes new rows in capitals without accents.
        static object? Text(string value) => string.IsNullOrWhiteSpace(value) ? null : LegacyText.ForInsert(value.Trim());
        string Amount(decimal value) => PreSaleRules.Stored(value, decimals);
        static string Plain(decimal value) => value.ToString("0.#####", CultureInfo.InvariantCulture);

        return
        [
            ("idPV", preSaleId), ("idProduto", i.ProductId == 0 ? null : i.ProductId), ("referencia", Text(i.Reference)),
            ("descricao", Text(i.Description)), ("NCM", Text(i.Ncm)), ("CST", Text(i.Cst)), ("unidade", Text(i.Unit)),
            ("quantidade", Plain(i.Quantity)), ("ValorUnitario", Amount(i.UnitPrice)), ("VlItem", Amount(i.Subtotal)),
            ("SubTotal", PreSaleRules.Stored(i.Subtotal, 2)), ("VlIPI", Amount(i.IpiValue)),
            ("DescItem", Amount(i.Discount)), ("TotalProduto", Amount(i.Total)), ("ipi", Plain(i.IpiRate)),
            ("pICMS", Plain(i.IcmsRate)), ("vBCICMSST", MoneyText.Format(i.SubstitutionBase)),
            ("vICMSST", MoneyText.Format(i.SubstitutionValue)), ("pICMSFCP", Plain(i.FcpRate)),
            ("nPedido", Text(i.OrderNumber)), ("iPedido", Text(i.OrderLine)), ("Obs", Text(i.Notes)),
            ("ComplDescricaoNFe", Text(i.InvoiceDescription)), ("EstoqueVlCusto", product.Cost),
            ("EstoqueUnidade", product.Unit), ("indTot", i.CountsInTotal ? 1 : 0),
        ];
    }

    private (string Cost, string Unit) CostOf(int productId) => database.Query(
        "SELECT Custo, Unidade FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id",
        r => (PreSaleRules.Stored(ProductRules.Number(r.Text("Custo")), 2), r.Text("Unidade")),
        Scope, ("@id", productId)).FirstOrDefault(("0.00", ""));

    private void DeleteChildren(Database.Transaction transaction, int id)
    {
        foreach (var table in new[] { Lines, Payments })
        {
            transaction.Execute($"DELETE FROM {table} WHERE Id_Empresa = @company AND idPV = @id", Scope, ("@id", id));
        }
    }

    private static int Insert(Database.Transaction transaction, string table, (string Column, object? Value)[] values) =>
        transaction.Execute(
            $"INSERT INTO {table} ({string.Join(", ", values.Select(v => v.Column))}) " +
            $"VALUES ({string.Join(", ", values.Select(v => "@" + v.Column))})",
            [.. values.Select(v => ("@" + v.Column, v.Value))]);

    private (string Column, object? Value)[] Stamped((string Column, object? Value)[] values) =>
    [
        ("DtHr", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
        ("Id_Empresa", session.CompanyId), ("UsuID", session.UserId),
        .. values,
    ];

    /// <summary>The generic reading and searching, applied to the header.</summary>
    private sealed class Headers(Database database, Session session) : RecordRepository<PreSale>(database, session)
    {
        protected override string Table => Header;
        protected override string TaxIdColumn => "CNPJ";
        protected override string[] SearchColumns => ["Id", "Cliente", "Emissao", "CNPJ", "VlTotalPV", "RefCliente"];
        protected override int SearchLimit => 500;
        protected override int IdOf(PreSale record) => record.Id;

        protected override (string Column, object? Value)[] Write(PreSale record, Func<string, string> format) =>
            throw new NotSupportedException("A pre-sale is stored together with its lines.");

        protected override PreSale Read(MySqlDataReader r)
        {
            var preSale = new PreSale
            {
                Id = r.Number("Id"),
                Status = r.Number("status"),
                IssueDate = r.Date("Emissao") ?? default,
                CustomerId = r.Number("IdCliente"),
                CustomerName = r.Text("Cliente"),
                Phone = r.Text("Tel"),
                TaxId = r.Text("CNPJ"),
                State = r.Text("UF"),
                MaterialUse = r.Text("bcICMS") == "" ? null : (MaterialUse)r.Number("bcICMS"),
                CarrierId = r.Number("Transportadora"),
                SalesRep = r.Text("Vendedor").Trim(),
                PaymentTermsId = r.Number("CondicoesPagamento"),
                DocumentTypeId = r.Number("FormaPagamento"),
                DeliveryTime = r.Text("PrazoEntrega"),
                CustomerReference = r.Text("RefCliente"),
                Notes = r.Text("Obs"),
                ValidityDays = r.Text("Validade"),
                Delivered = r.Number("transp_RetEnt") != 0,
                FreightPaidByRecipient = r.Number("FreteConta") == 1,
                VolumeQuantity = r.Text("transp_qVol"),
                VolumeKind = r.Text("transp_esp"),
                VolumeBrand = r.Text("transp_marca"),
                VolumeNumber = r.Text("transp_nVol"),
                NetWeight = r.Text("transp_pesoL"),
                GrossWeight = r.Text("transp_pesoB"),
                Freight = Money(r, "Frete"),
                Insurance = Money(r, "Seguro"),
                OtherCosts = Money(r, "Outros"),
            };
            preSale.Totals = new PreSaleTotals(
                Money(r, "VlMercadoria"), Money(r, "VlIPI"), Money(r, "Desconto"), Money(r, "vICMSST"), Money(r, "VlTotalPV"));
            return preSale;
        }
    }

    /// <summary>The product search opened with F3 on the item screen.</summary>
    private sealed class Catalogue(Database database, Session session) : RecordRepository<ProductForSale>(database, session)
    {
        protected override string Table => "estoqueproduto";
        protected override bool DefaultWarehouseOnly => true;
        protected override string TaxIdColumn => "Id";
        protected override string[] SearchColumns => ["Id", "Descricao", "Referencia", "NCM", "Saldo", "Preco"];
        protected override int IdOf(ProductForSale record) => record.Id;
        protected override ProductForSale Read(MySqlDataReader row) => throw new NotSupportedException();
        protected override (string Column, object? Value)[] Write(ProductForSale record, Func<string, string> format) =>
            throw new NotSupportedException();
    }
}
