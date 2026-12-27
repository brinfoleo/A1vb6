using System.Globalization;
using A1.Core.Common;

namespace A1.Data;

public sealed class RowStore(Database database, Session session) : IRowStore
{
    private (string, object?) Company => ("@company", session.CompanyId);

    public IReadOnlyList<IReadOnlyDictionary<string, string>> Rows(
        string table, string orderBy = "Id", bool shared = false, int parentId = 0, string parentColumn = "")
    {
        var conditions = new List<string>();
        if (!shared)
        {
            conditions.Add("Id_Empresa = @company");
        }

        if (parentColumn != "")
        {
            conditions.Add($"{Name(parentColumn)} = @parent");
        }

        var where = conditions.Count == 0 ? "" : " WHERE " + string.Join(" AND ", conditions);
        return
        [
            .. database.Query(
                    $"SELECT * FROM {Name(table)}{where} ORDER BY {Name(orderBy)}", NfeRepository.ReadRow, Company,
                    ("@parent", parentId))
                .Select(row => row.Columns),
        ];
    }

    public IReadOnlyDictionary<string, string>? Get(string table, int id, bool shared = false) => database.Query(
        $"SELECT * FROM {Name(table)} WHERE Id = @id{(shared ? "" : " AND Id_Empresa = @company")}",
        NfeRepository.ReadRow, Company, ("@id", id)).FirstOrDefault()?.Columns;

    public int Save(string table, int id, IReadOnlyList<ColumnValue> values, bool shared = false)
    {
        var insert = id == 0;
        object? Stored(ColumnValue value) =>
            value.Value == "" ? null
            : value.Raw ? value.Value
            : insert ? LegacyText.ForInsert(value.Value) : LegacyText.ForUpdate(value.Value);

        var columns = values.Select(v => (Column: Name(v.Column), Value: Stored(v))).ToList();
        columns.Add(("DtHr", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)));
        columns.Add(("UsuID", session.UserId));
        if (insert)
        {
            if (!shared)
            {
                columns.Add(("Id_Empresa", session.CompanyId));
            }

            return database.Insert(
                $"INSERT INTO {Name(table)} ({string.Join(", ", columns.Select(c => c.Column))}) " +
                $"VALUES ({string.Join(", ", columns.Select((_, i) => "@p" + i))})",
                [.. columns.Select((c, i) => ("@p" + i, c.Value))]);
        }

        database.Execute(
            $"UPDATE {Name(table)} SET {string.Join(", ", columns.Select((c, i) => $"{c.Column} = @p{i}"))} " +
            $"WHERE Id = @id{(shared ? "" : " AND Id_Empresa = @company")}",
            [Company, ("@id", id), .. columns.Select((c, i) => ("@p" + i, c.Value))]);
        return id;
    }

    public void Delete(string table, int id, bool shared = false) => database.Execute(
        $"DELETE FROM {Name(table)} WHERE Id = @id{(shared ? "" : " AND Id_Empresa = @company")}",
        Company, ("@id", id));

    private static string Name(string identifier) =>
        identifier.Length > 0 && identifier.All(c => char.IsAsciiLetterOrDigit(c) || c == '_')
            ? identifier
            : throw new ArgumentException($"Invalid name: {identifier}", nameof(identifier));
}
