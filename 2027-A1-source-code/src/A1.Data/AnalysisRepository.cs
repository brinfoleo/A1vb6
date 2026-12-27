using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Reports;

namespace A1.Data;

/// <summary>The rows behind the VB6 analysis reports; <see cref="AnalysisRules"/> adds them up.</summary>
public sealed class AnalysisRepository(Database database, Session session) : IAnalysisRepository
{
    private const string Sales =
        " FROM faturamentonfe n WHERE n.Id_Empresa = @company AND n.ide_tpNF = 1 AND n.ide_natOp = 'VENDA' " +
        "AND n.ide_dEmi BETWEEN @from AND @to";

    // The group and subgroup of a product by name, for the lines of a purchase or a sale.
    private const string GroupNames =
        "IFNULL(g.Descricao,'') AS grupo, IFNULL(s.Descricao,'') AS subgrupo";

    private const string GroupJoins =
        " LEFT JOIN estoquegrupos g ON g.Id = p.Grupo LEFT JOIN estoquesubgrupo s ON s.Id = p.SubGrupo";

    private (string, object?) Company => ("@company", session.CompanyId);

    public IReadOnlyList<LookupItem> Groups() => Lookup("estoquegrupos");

    public IReadOnlyList<LookupItem> Subgroups() => Lookup("estoquesubgrupo");

    // VB6 lists the groups of every company.
    private List<LookupItem> Lookup(string table) => database.Query(
        $"SELECT Id, Descricao FROM {table} ORDER BY Descricao",
        r => new LookupItem(r.Number("Id"), $"{r.Number("Id"):00000} - {r.Text("Descricao")}"));

    public Report Invoicing(InvoicingAnalysis kind, DateOnly from, DateOnly to, int seller)
    {
        (string, object?)[] period = [("@from", Iso(from)), ("@to", Iso(to)), ("@seller", seller)];
        var bySeller = seller == 0 ? "" : " AND n.ger_Vendedor = @seller";
        var setup = database.Query(
            "SELECT cDecQtd, NFDevolucaoCompra, EstoqueDepositoPadrao FROM configuracoes WHERE Id_Empresa = @company LIMIT 1",
            r => (Decimals: r.Number("cDecQtd"), Returns: r.Number("NFDevolucaoCompra") != 0, Warehouse: r.Number("EstoqueDepositoPadrao")),
            Company).FirstOrDefault();
        var purchases =
            " FROM faturamentonfeentrada n WHERE n.Id_Empresa = @company AND n.ide_dEmi BETWEEN @from AND @to" +
            (setup.Returns ? "" : " AND n.NFDevolucao = 0");
        List<NfeRow> Read(string sql) => Query(sql, period);

        // The lines of the invoices joined to their product's group.
        List<NfeRow> Lines(string header, string items, string where) => Read(
            $"SELECT {GroupNames}, i.Estoque_Qtd{(items.EndsWith("entradaitens", StringComparison.Ordinal) ? ", i.Estoque_vUnit" : "")} " +
            $"FROM {header} n JOIN {items} i ON i.IdNFe = n.IdNFe JOIN estoqueproduto p ON p.Id = i.det_IdProduto{GroupJoins} " +
            $"WHERE n.Id_Empresa = @company AND n.ide_dEmi BETWEEN @from AND @to{where}");

        return kind switch
        {
            InvoicingAnalysis.DailySales or InvoicingAnalysis.MonthlySales => AnalysisRules.ByPeriod(
                Read($"SELECT n.ide_dEmi, n.ide_tpNF, n.total_vNF, n.canc_nProt{Sales}"), kind == InvoicingAnalysis.MonthlySales),
            InvoicingAnalysis.DailyPurchases or InvoicingAnalysis.MonthlyPurchases => AnalysisRules.ByPeriod(
                Read($"SELECT n.ide_dEmi, n.ide_tpNF, n.total_vNF, '' AS canc_nProt{purchases}"),
                kind == InvoicingAnalysis.MonthlyPurchases),
            InvoicingAnalysis.SalesList => AnalysisRules.InvoiceList(Read(
                $"SELECT n.ide_dEmi, n.ide_tpNF, n.ide_nNF, n.dest_xNome, n.total_vProd, n.total_vNF{Sales}{bySeller} " +
                "AND n.canc_nProt IS NULL ORDER BY n.ide_dEmi, n.ide_nNF"), purchases: false),
            InvoicingAnalysis.PurchaseList => AnalysisRules.InvoiceList(Read(
                $"SELECT n.ide_dEmi, n.ide_tpNF, n.ide_nNF, n.emit_xNome, n.total_vProd, n.total_vNF{purchases} " +
                "ORDER BY n.ide_dEmi"), purchases: true),
            InvoicingAnalysis.PurchasesByGroup => AnalysisRules.PurchasesByGroup(Lines(
                "faturamentonfeentrada", "faturamentonfeentradaitens", setup.Returns ? "" : " AND n.NFDevolucao = 0"),
                setup.Decimals),
            // Only sellers who earn commission.
            InvoicingAnalysis.SalesBySeller => AnalysisRules.BySeller(Read(
                "SELECT n.ger_Vendedor, f.xNome, n.total_vProd, n.total_vIPI FROM faturamentonfe n " +
                "JOIN rhfuncionariocadastro f ON f.Id = n.ger_Vendedor " +
                "WHERE n.Id_Empresa = @company AND n.ide_tpNF = 1 AND n.ide_natOp = 'VENDA' " +
                $"AND n.ide_dEmi BETWEEN @from AND @to AND n.canc_nProt IS NULL AND f.Comissao <> 0{bySeller}")),
            InvoicingAnalysis.SalesByCustomer => AnalysisRules.ByCustomer(Read(
                $"SELECT n.dest_idDest, n.dest_xNome, n.total_vNF, n.total_vIPI{Sales} AND n.canc_nProt IS NULL")),
            InvoicingAnalysis.SellerByMonth => AnalysisRules.SellerByMonth(Read(
                "SELECT n.ide_dEmi, i.det_vProd, i.comissao_vComissao FROM faturamentonfe n " +
                "JOIN faturamentonfeitens i ON i.IdNFe = n.IdNFe WHERE n.Id_Empresa = @company AND n.ide_tpNF = 1 " +
                "AND n.ide_natOp = 'VENDA' AND n.canc_nProt IS NULL AND n.ide_dEmi BETWEEN @from AND @to " +
                "AND n.ger_Vendedor = @seller")),
            InvoicingAnalysis.Profitability => AnalysisRules.Profitability(Query(
                "SELECT k.DataMov, k.Documento, k.Nome, k.idProduto, k.Quantidade, k.ValorUnitario, p.Descricao, " +
                "p.Unidade, p.Custo FROM estoquekardex k JOIN estoqueproduto p ON p.Id = k.idProduto " +
                "WHERE k.Id_Empresa = @company AND k.Deposito = @warehouse AND k.Movimento = 'SUBTRAIR (-)' " +
                "AND k.DataMov BETWEEN @from AND @to AND k.NFe IS NOT NULL ORDER BY k.DataMov, k.Id",
                [.. period, ("@warehouse", setup.Warehouse)])),
            InvoicingAnalysis.MovementBySubgroup or InvoicingAnalysis.MovementByGroup => AnalysisRules.Movement(
                Lines("faturamentonfeentrada", "faturamentonfeentradaitens", ""),
                Lines("faturamentonfe", "faturamentonfeitens", " AND n.canc_nProt IS NULL"),
                kind == InvoicingAnalysis.MovementBySubgroup, setup.Decimals),
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };
    }

    public Report Stock(StockAnalysis kind, StockFilter filter)
    {
        var setup = database.Query(
            "SELECT cDecQtd, EstoqueDepositoPadrao FROM configuracoes WHERE Id_Empresa = @company LIMIT 1",
            r => (Decimals: r.Number("cDecQtd"), Warehouse: r.Number("EstoqueDepositoPadrao")), Company).FirstOrDefault();
        var order = filter.Order switch
        {
            "Id" => "p.Id",
            "Referencia" => "p.Referencia",
            _ => "p.Descricao",
        };
        var where = kind switch
        {
            StockAnalysis.Negative => " AND p.Saldo < 0",
            StockAnalysis.StockTake => " AND p.IncluirBalanco = 1",
            StockAnalysis.ByGroup => Chosen(filter),
            StockAnalysis.Period => " AND p.IncluirBalanco = 1" + Chosen(filter),
            _ => "",
        };
        (string, object?)[] parameters =
            [("@warehouse", setup.Warehouse), ("@group", filter.Group), ("@subgroup", filter.Subgroup)];
        var products = Query(
            $"SELECT p.Id, p.Descricao, p.Unidade, p.Saldo, p.Custo, p.Preco, p.IncluirBalanco, {GroupNames} " +
            $"FROM estoqueproduto p{GroupJoins} WHERE p.Id_Empresa = @company AND p.Deposito = @warehouse " +
            $"AND p.Status = 'ATIVO'{where} ORDER BY {order}", parameters);

        return kind switch
        {
            StockAnalysis.Balance => AnalysisRules.Balance(products, prices: false, setup.Decimals),
            StockAnalysis.BalanceWithPrices or StockAnalysis.Negative =>
                AnalysisRules.Balance(products, prices: true, setup.Decimals),
            StockAnalysis.StockTake => AnalysisRules.StockTake(products, setup.Decimals),
            StockAnalysis.ByGroup => AnalysisRules.ByGroup(products, setup.Decimals),
            StockAnalysis.Period => AnalysisRules.OverPeriod(
                products,
                Query(
                    "SELECT idProduto, DataMov, Saldo FROM estoquekardex WHERE Id_Empresa = @company " +
                    "AND Deposito = @warehouse ORDER BY DataMov, Id", parameters),
                filter.From, filter.To, filter.Summarised, setup.Decimals),
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };
    }

    private static string Chosen(StockFilter filter) =>
        (filter.Group == 0 ? "" : " AND p.Grupo = @group") + (filter.Subgroup == 0 ? "" : " AND p.SubGrupo = @subgroup");

    private List<NfeRow> Query(string sql, (string, object?)[] parameters) =>
        database.Query(sql, NfeRepository.ReadRow, [Company, .. parameters]);

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
}
