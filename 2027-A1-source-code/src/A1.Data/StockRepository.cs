using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Stock;

namespace A1.Data;

public sealed class StockRepository(Database database, Session session) : IStockRepository
{
    private const int QuantityDecimals = 3;

    private static readonly string[] SearchColumns = ["Descricao", "Referencia", "Preco"];

    private (string, object?) Company => ("@company", session.CompanyId);

    private static string Now => DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);

    public IReadOnlyList<StockProduct> Products(StockFilter filter)
    {
        var conditions = new List<string> { "Id_Empresa = @company", "Status = 'ATIVO'" };
        var parameters = new List<(string, object?)> { Company };
        var column = SearchColumns.Contains(filter.Column) ? filter.Column : "Descricao";

        // Every word must appear, as in the VB6 manager.
        var words = filter.Text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        for (var i = 0; i < words.Length; i++)
        {
            conditions.Add($"{column} LIKE @word{i}");
            parameters.Add(($"@word{i}", "%" + words[i] + "%"));
        }

        if (filter.GroupId > 0)
        {
            conditions.Add("Grupo = @group");
            parameters.Add(("@group", filter.GroupId));
        }

        if (filter.SubgroupId > 0)
        {
            conditions.Add("SubGrupo = @subgroup");
            parameters.Add(("@subgroup", filter.SubgroupId));
        }

        parameters.Add(DefaultWarehouse.Parameter(database, session));
        var limit = filter.Limit > 0 ? $" LIMIT {filter.Limit}" : "";
        return database.Query(
            $"SELECT * FROM estoqueproduto WHERE {string.Join(" AND ", conditions)}{DefaultWarehouse.Condition} ORDER BY {column}{limit}",
            r => Product(NfeRepository.ReadRow(r)), [.. parameters]);
    }

    public StockProduct? Find(int id) => database.Query(
        "SELECT * FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id" + DefaultWarehouse.Condition,
        r => Product(NfeRepository.ReadRow(r)), Company, ("@id", id),
        DefaultWarehouse.Parameter(database, session)).FirstOrDefault();

    public IReadOnlyList<KardexLine> Kardex(int productId, DateOnly from, DateOnly to) => database.Query(
        "SELECT * FROM estoquekardex WHERE Id_Empresa = @company AND IdProduto = @id " +
        "AND Data BETWEEN @from AND @to" + DefaultWarehouse.Condition + " ORDER BY Id LIMIT 5000",
        r =>
        {
            var row = NfeRepository.ReadRow(r);
            var date = DateOnly.TryParse(row["Data"], CultureInfo.InvariantCulture, out var day)
                ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : "";
            return new KardexLine(
                date, row["Documento"], row["Movimento"], row["Quantidade"], row["Saldo"], row["ValorUnitario"],
                row["ValorTotal"], row["Nome"], row["Obs"]);
        },
        Company, ("@id", productId), ("@from", Iso(from)), ("@to", Iso(to)),
        DefaultWarehouse.Parameter(database, session));

    public IReadOnlyList<LookupItem> MovementTypes() => Items(
        "SELECT Id, CONCAT(IFNULL(Descricao,''), ' [', IFNULL(Acao,''), ']') FROM estoquemovimento " +
        "WHERE Id_Empresa = @company ORDER BY Id");

    public IReadOnlyList<LookupItem> Groups() => Items(
        "SELECT Id, Descricao FROM estoquegrupos WHERE Id_Empresa = @company ORDER BY Descricao");

    public IReadOnlyList<LookupItem> Subgroups() => Items(
        "SELECT Id, Descricao FROM estoquesubgrupo WHERE Id_Empresa = @company ORDER BY Descricao");

    public decimal Move(StockMovement movement)
    {
        if (movement.ProductId == 0)
        {
            throw new IssueException("Favor informar um produto!");
        }

        if (movement.Document.Trim() == "")
        {
            throw new IssueException("Favor informar o número do documento!");
        }

        if (movement.Name.Trim() == "")
        {
            throw new IssueException("Favor informar nome ou razão social!");
        }

        if (movement.Quantity <= 0)
        {
            throw new IssueException("Favor informar a quantidade!");
        }

        return database.InTransaction("Stock movement", transaction =>
        {
            var type = transaction.Query(
                "SELECT Acao FROM estoquemovimento WHERE Id_Empresa = @company AND Id = @id",
                NfeRepository.ReadRow, Company, ("@id", movement.MovementTypeId)).FirstOrDefault()
                ?? throw new IssueException("Favor selecionar o tipo de movimento!");
            var action = type["Acao"].Trim();
            if (action is not ("SOMAR (+)" or "SUBTRAIR (-)"))
            {
                throw new IssueException("O tipo de movimento não altera o estoque.");
            }

            var warehouse = transaction.Query(
                "SELECT EstoqueDepositoPadrao FROM configuracoes WHERE Id_Empresa = @company",
                NfeRepository.ReadRow, Company).FirstOrDefault()?["EstoqueDepositoPadrao"] ?? "";
            return Apply(transaction, movement, action == "SOMAR (+)", movement.ProductId, movement.Quantity,
                warehouse, 0) ?? throw new IssueException("Produto não encontrado.");
        });
    }

    // VB6 MovimentarEstoque: the balance, a kardex line and the same for each component of a kit.
    internal decimal? Apply(
        Database.Transaction transaction, StockMovement movement, bool adding, int productId, decimal quantity,
        string warehouse, int depth)
    {
        if (depth > 5)
        {
            throw new IssueException("Kit com referência circular.");
        }

        var product = transaction.Query(
            "SELECT Saldo, Unidade FROM estoqueproduto WHERE Id_Empresa = @company AND Id = @id FOR UPDATE",
            NfeRepository.ReadRow, Company, ("@id", productId)).FirstOrDefault();
        if (product is null)
        {
            return null;
        }

        var balance = Number(product["Saldo"]) + (adding ? quantity : -quantity);
        transaction.Execute(
            "UPDATE estoqueproduto SET Saldo = @balance WHERE Id_Empresa = @company AND Id = @id",
            Company, ("@balance", Quantity(balance)), ("@id", productId));
        object? Text(string value) => value.Trim() == "" ? null : LegacyText.ForInsert(value.Trim());
        transaction.Execute(
            "INSERT INTO estoquekardex (DtHr, Id_Empresa, UsuID, IdProduto, Deposito, Data, DataMov, Documento, " +
            "Descricao, Quantidade, Unidade, ValorUnitario, ValorTotal, Movimento, Saldo, Obs, IdNome, Nome, " +
            "docNome, NFe) VALUES (@now, @company, @user, @id, @warehouse, @date, CURDATE(), @document, @description, " +
            "@quantity, @unit, @value, @total, @movement, @balance, @notes, @nameId, @name, @taxId, @key)",
            Company, ("@now", Now), ("@user", session.UserId), ("@id", productId),
            ("@warehouse", warehouse == "" ? null : warehouse), ("@date", Iso(movement.Date)),
            ("@document", Text(movement.Document)),
            ("@description", Text("Movimentação automatica pelo sistema")), ("@quantity", Quantity(quantity)),
            ("@unit", Text(product["Unidade"])),
            ("@value", movement.UnitValue.ToString("0.00", CultureInfo.InvariantCulture)),
            ("@total", (movement.UnitValue * movement.Quantity).ToString("0.00", CultureInfo.InvariantCulture)),
            ("@movement", adding ? "SOMAR (+)" : "SUBTRAIR (-)"), ("@balance", Quantity(balance)),
            ("@notes", Text(movement.Notes)), ("@name", Text(movement.Name)), ("@taxId", Text(movement.TaxId)), ("@nameId", movement.NameId),
            ("@key", movement.AccessKey == "" ? null : movement.AccessKey));

        var components = transaction.Query(
            "SELECT IdItemKit, qtd FROM estoqueprodutokit WHERE idProduto = @id",
            NfeRepository.ReadRow, ("@id", productId));
        foreach (var component in components)
        {
            if (int.TryParse(component["IdItemKit"], out var id))
            {
                Apply(transaction, movement, adding, id, Number(component["qtd"]) * quantity, warehouse, depth + 1);
            }
        }

        return balance;
    }

    private static StockProduct Product(NfeRow row) => new(
        int.Parse(row["Id"], CultureInfo.InvariantCulture), row["Referencia"], row["Descricao"], row["Unidade"],
        Number(row["Saldo"]), Number(row["Custo"]), Number(row["Preco"]));

    private IReadOnlyList<LookupItem> Items(string sql) => database.Query(
        sql, r => new LookupItem(
            Convert.ToInt32(r.GetValue(0)), r.IsDBNull(1) ? "" : Convert.ToString(r.GetValue(1)) ?? ""),
        Company);

    private static string Quantity(decimal value) =>
        value.ToString("F" + QuantityDecimals, CultureInfo.InvariantCulture);

    private static decimal Number(string value) => decimal.TryParse(
        value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
}
