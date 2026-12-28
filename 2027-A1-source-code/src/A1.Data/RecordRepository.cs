using System.Globalization;
using A1.Core.Common;
using MySqlConnector;

namespace A1.Data;

/// <summary>
/// Common storage of the register tables: every row belongs to a company and carries the audit
/// columns the VB6 application fills in. Table and column names come from code, never from input.
/// </summary>
public abstract class RecordRepository<T>(Database database, Session session) : IRecordRepository<T>
    where T : class
{
    protected Database Database { get; } = database;
    protected Session Session { get; } = session;

    protected abstract string Table { get; }

    /// <summary>True when rows are read without filtering by company. Writes always filter.</summary>
    protected virtual bool SharedRead => false;

    protected virtual bool HasUserColumn => true;

    /// <summary>True for products, which are only looked up in the default warehouse.</summary>
    protected virtual bool DefaultWarehouseOnly => false;

    private string WarehouseFilter => DefaultWarehouseOnly ? DefaultWarehouse.Condition : "";

    private (string Name, object? Value)[] ReadParameters() => DefaultWarehouseOnly
        ? [("@company", Session.CompanyId), DefaultWarehouse.Parameter(Database, Session)]
        : [("@company", Session.CompanyId)];

    private string ReadFilter => SharedRead ? "(@company IS NOT NULL)" : "Id_Empresa = @company";
    protected abstract string TaxIdColumn { get; }
    protected abstract string[] SearchColumns { get; }

    /// <summary>The most rows a search returns, newest first; zero returns every row.</summary>
    protected virtual int SearchLimit => 0;
    protected abstract T Read(MySqlDataReader row);
    protected abstract (string Column, object? Value)[] Write(T record, Func<string, string> format);
    protected abstract int IdOf(T record);

    public T? FindById(int id) => Database.Query(
        $"SELECT * FROM {Table} WHERE {ReadFilter} AND Id = @id{WarehouseFilter}",
        Read,
        [.. ReadParameters(), ("@id", id)]).SingleOrDefault();

    public int? FindIdByTaxId(string taxId)
    {
        var ids = Database.Query(
            $"SELECT Id FROM {Table} WHERE Id_Empresa = @company AND {TaxIdColumn} = @taxId ORDER BY Id LIMIT 1",
            row => row.Number("Id"),
            ("@company", Session.CompanyId), ("@taxId", taxId));
        return ids.Count == 0 ? null : ids[0];
    }

    public int Insert(T record)
    {
        var values = Stamped(Write(record, LegacyText.ForInsert));
        var columns = string.Join(", ", values.Select(v => v.Column));
        var names = string.Join(", ", values.Select(v => "@" + v.Column));
        return Database.Insert(
            $"INSERT INTO {Table} ({columns}) VALUES ({names})",
            [.. values.Select(v => ("@" + v.Column, v.Value))]);
    }

    public void Update(T record)
    {
        var values = Stamped(Write(record, LegacyText.ForUpdate));
        var assignments = string.Join(", ", values.Select(v => $"{v.Column} = @{v.Column}"));
        Database.Execute(
            $"UPDATE {Table} SET {assignments} WHERE Id_Empresa = @company AND Id = @id",
            [.. values.Select(v => ("@" + v.Column, v.Value)), ("@company", Session.CompanyId), ("@id", IdOf(record))]);
    }

    public void Delete(int id) => Database.Execute(
        $"DELETE FROM {Table} WHERE Id_Empresa = @company AND Id = @id",
        ("@company", Session.CompanyId), ("@id", id));

    public SearchResult Search(string? column, string text, SearchMode mode)
    {
        var sql = $"SELECT {string.Join(", ", SearchColumns)} FROM {Table} WHERE {ReadFilter}{WarehouseFilter}";
        List<(string, object?)> parameters = [.. ReadParameters()];

        if (!string.IsNullOrWhiteSpace(text))
        {
            // Column names cannot be parameters, so only names from the fixed list are accepted.
            var name = SearchColumns.SingleOrDefault(c => c.Equals(column, StringComparison.OrdinalIgnoreCase))
                ?? throw new ArgumentException($"Unknown search column: {column}", nameof(column));
            var words = mode == SearchMode.AnyPart
                ? text.Split(' ', StringSplitOptions.RemoveEmptyEntries)
                : [text];
            for (var i = 0; i < words.Length; i++)
            {
                var escaped = words[i].Replace("\\", "\\\\").Replace("%", "\\%").Replace("_", "\\_");
                sql += $" AND {name} LIKE @word{i}";
                parameters.Add(($"@word{i}", mode == SearchMode.AnyPart ? $"%{escaped}%" : $"{escaped}%"));
            }
        }

        // A large table lists only its newest rows that match.
        if (SearchLimit > 0)
        {
            sql += $" ORDER BY Id DESC LIMIT {SearchLimit}";
        }

        var rows = Database.Query<IReadOnlyList<string>>(
            sql, row => [.. SearchColumns.Select(row.Text)], [.. parameters]);
        return new SearchResult(SearchColumns, rows);
    }

    private (string Column, object? Value)[] Stamped((string Column, object? Value)[] values) =>
    [
        ("DtHr", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
        ("Id_Empresa", Session.CompanyId),
        .. HasUserColumn ? [("UsuID", (object?)Session.UserId)] : Array.Empty<(string, object?)>(),
        .. values,
    ];
}
