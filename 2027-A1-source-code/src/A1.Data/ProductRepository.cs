using System.Globalization;
using A1.Core.Common;
using A1.Core.Stock;

namespace A1.Data;

/// <summary>Everything the product screen reads and writes besides the product row itself.</summary>
public sealed class ProductRepository(Database database, Session session) : IProductRepository
{
    private const int MaxKitDepth = 5;

    private (string, object?) Company => ("@company", session.CompanyId);

    public StockSettings Settings() => database.Query(
        "SELECT EstoqueDepositoPadrao, cDecQtd, pFileArmazenamento FROM configuracoes WHERE Id_Empresa = @company",
        r => new StockSettings(
            r.Number("EstoqueDepositoPadrao"),
            r.Text("cDecQtd") == "" ? 2 : r.Number("cDecQtd"),
            r.Text("pFileArmazenamento")),
        Company).FirstOrDefault() ?? new StockSettings(0, 2, "");

    public bool IsSimplesNacional() => database.Query(
        "SELECT RegimeTrib FROM empresas WHERE Id = @company", r => r.Text("RegimeTrib"), Company)
        .FirstOrDefault() != "3";

    public IReadOnlyList<TaxCode> TaxCodes(string table) => database.Query(
        "SELECT CST, Descricao FROM tributacaocst WHERE Tabela = @table ORDER BY CST",
        r => new TaxCode(r.Text("CST"), r.Text("Descricao")),
        ("@table", table));

    public IReadOnlyList<string> Units() => database.Query(
        "SELECT Sigla FROM estoqueunidademedida WHERE Id_Empresa = @company ORDER BY Descricao",
        r => r.Text("Sigla"), Company);

    public (string Description, string Ipi, string Cest)? FindNcm(string ncm)
    {
        var found = database.Query(
            "SELECT Descricao, IPI, CEST FROM tributacaoncm WHERE NCM = @ncm ORDER BY Id_Empresa = @company DESC LIMIT 1",
            r => (r.Text("Descricao"), r.Text("IPI"), r.Text("CEST")),
            ("@ncm", ncm), Company);
        return found.Count == 0 ? null : found[0];
    }

    public decimal Millimetres(string inches) => ProductRules.Number(database.Query(
        "SELECT milimetro FROM conv_milimetro_polegada WHERE polegada = @inches LIMIT 1",
        r => r.Text("milimetro"), ("@inches", inches)).FirstOrDefault() ?? "");

    public string Description(int productId) => database.Query(
        "SELECT Descricao FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id" + DefaultWarehouse.Condition,
        r => r.Text("Descricao"), Company, ("@id", productId),
        DefaultWarehouse.Parameter(database, session)).FirstOrDefault() ?? "";

    public bool IsKit(int productId) => Components(productId).Count > 0;

    public IReadOnlyList<ProductMovement> LastEntries(int productId) =>
        Movements("faturamentonfeentrada", "faturamentonfeentradaitens", "emit_xNome", productId);

    public IReadOnlyList<ProductMovement> LastExits(int productId) =>
        Movements("faturamentonfe", "faturamentonfeitens", "dest_xNome", productId);

    public IReadOnlyList<ProductFile> Files(int productId) => database.Query(
        "SELECT Id, Descricao, NomeArquivo FROM estoqueprodutoarquivos WHERE Id_Empresa = @company AND idProduto = @id",
        r => new ProductFile(r.Number("Id"), r.Text("Descricao"), r.Text("NomeArquivo")),
        Company, ("@id", productId));

    public void Move(int productId, int warehouse, decimal quantity, decimal unitCost, string note)
    {
        if (quantity != 0)
        {
            Move(productId, warehouse, quantity, unitCost, note, Settings().QuantityDecimals, depth: 0);
        }
    }

    public void DeleteDependents(int productId)
    {
        foreach (var table in new[] { "estoquekardex", "estoqueprodutokit", "estoqueprodutoarquivos" })
        {
            database.Execute(
                $"DELETE FROM {table} WHERE Id_Empresa = @company AND IdProduto = @id", Company, ("@id", productId));
        }
    }

    private void Move(
        int productId, int warehouse, decimal quantity, decimal unitCost, string note, int decimals, int depth)
    {
        var product = database.Query(
            "SELECT Saldo, Unidade FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id",
            r => (Balance: ProductRules.Number(r.Text("Saldo")), Unit: r.Text("Unidade")),
            Company, ("@id", productId));
        if (product.Count == 0)
        {
            return;
        }

        var balance = ProductRules.Stored(product[0].Balance + quantity, decimals);
        database.Execute(
            "UPDATE estoqueproduto SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
            ("@balance", balance), Company, ("@id", productId));

        var now = DateTime.Now;
        var moved = Math.Abs(quantity);
        database.Execute(
            """
            INSERT INTO estoquekardex (DtHr, Id_Empresa, UsuID, IdProduto, Deposito, Data, DataMov, Documento, Descricao,
                Quantidade, Unidade, ValorUnitario, ValorTotal, Movimento, Saldo, Obs, IdNome)
            VALUES (@when, @company, @user, @product, @warehouse, @today, @today, @document, @description,
                @quantity, @unit, @price, @total, @movement, @balance, @note, 0)
            """,
            ("@when", now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)), Company,
            ("@user", session.UserId), ("@product", productId), ("@warehouse", warehouse), ("@today", now.Date),
            ("@document", now.ToString("HHmmss", CultureInfo.InvariantCulture)),
            ("@description", LegacyText.ForInsert("Movimentação automatica pelo sistema")),
            ("@quantity", ProductRules.Stored(moved, decimals)), ("@unit", product[0].Unit),
            ("@price", ProductRules.Stored(unitCost, 2)), ("@total", ProductRules.Stored(moved * unitCost, 2)),
            ("@movement", quantity > 0 ? "SOMAR (+)" : "SUBTRAIR (-)"), ("@balance", balance),
            ("@note", LegacyText.ForInsert(note)));

        if (depth >= MaxKitDepth)
        {
            return;
        }

        foreach (var (item, perKit) in Components(productId))
        {
            Move(item, warehouse, quantity * perKit, unitCost, note, decimals, depth + 1);
        }
    }

    private List<(int Item, int Quantity)> Components(int productId) => database.Query(
        "SELECT idItemKit, qtd FROM estoqueprodutokit WHERE Id_Empresa = @company AND idProduto = @id",
        r => (r.Number("idItemKit"), r.Number("qtd")),
        Company, ("@id", productId));

    // The invoice tables have no index to join on, so a join takes seconds. Two simple reads do not.
    private List<ProductMovement> Movements(string header, string items, string party, int productId)
    {
        var lines = database.Query(
            $"SELECT IdNFe, det_vUnCom, det_qCom, det_uCom FROM {items} WHERE det_idProduto = @id ORDER BY Id DESC LIMIT 200",
            r => (Invoice: r.Text("IdNFe"), Price: r.Text("det_vUnCom"), Quantity: r.Text("det_qCom"), Unit: r.Text("det_uCom")),
            ("@id", productId));
        if (lines.Count == 0)
        {
            return [];
        }

        var keys = lines.Select(l => l.Invoice).Distinct().ToList();
        var names = string.Join(", ", keys.Select((_, i) => $"@k{i}"));
        var invoices = database.Query(
            $"SELECT IdNFe, ide_nNF, ide_dEmi, {party} AS Party FROM {header} " +
            $"WHERE Id_Empresa = @company AND IdNFe IN ({names}) ORDER BY Id DESC LIMIT 10",
            r => (Key: r.Text("IdNFe"), Number: r.Text("ide_nNF"), Date: r.Text("ide_dEmi"), Party: r.Text("Party")),
            [Company, .. keys.Select((k, i) => ($"@k{i}", (object?)k))]);

        var decimals = Settings().QuantityDecimals;
        return
        [
            .. invoices.SelectMany(invoice => lines.Where(l => l.Invoice == invoice.Key).Select(line => new ProductMovement(
                invoice.Number, invoice.Date, invoice.Party,
                ProductRules.Stored(ProductRules.Number(line.Price), 2),
                $"{ProductRules.Stored(ProductRules.Number(line.Quantity), decimals)}/{line.Unit}"))).Take(10),
        ];
    }
}
