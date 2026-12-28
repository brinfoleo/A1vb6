using System.Globalization;
using A1.Core.Common;
using A1.Core.Registers;
using MySqlConnector;

namespace A1.Data;

/// <summary>Storage of the simple registers, described by a <see cref="TableDefinition"/>.</summary>
public sealed class TableRepository(Database database, Session session, TableDefinition table)
    : RecordRepository<Row>(database, session), ITableRepository
{
    protected override string Table => table.Name;

    protected override bool SharedRead => table.SharedRead;

    protected override bool HasUserColumn => table.HasUserColumn;

    protected override bool DefaultWarehouseOnly => table.DefaultWarehouseOnly;

    protected override string TaxIdColumn => "Id";

    protected override string[] SearchColumns => ["Id", .. table.SearchOnly ?? table.Columns];

    protected override int IdOf(Row record) => record.Id;

    protected override Row Read(MySqlDataReader reader) => ReadRow(reader, table.Columns);

    protected override (string Column, object? Value)[] Write(Row record, Func<string, string> format) =>
    [
        .. table.Columns.Where(record.ContainsKey)
            .Select(column => (column, (object?)(string.IsNullOrWhiteSpace(record[column]) ? null : format(record[column])))),
    ];

    public IReadOnlyList<Row> List(string orderBy, int limit = 0)
    {
        var order = table.Columns.Prepend("Id").Single(c => c.Equals(orderBy, StringComparison.OrdinalIgnoreCase));
        var filter = table.SharedRead ? "" : " WHERE Id_Empresa = @company";
        var top = limit > 0 ? $" LIMIT {limit}" : "";
        return Database.Query(
            $"SELECT * FROM {table.Name}{filter} ORDER BY {order}{top}", Read, ("@company", Session.CompanyId));
    }

    public IReadOnlyList<Row> Children(ChildTableDefinition child, int parentId) => Database.Query(
        $"SELECT * FROM {child.Name} WHERE Id_Empresa = @company AND {child.ParentColumn} = @parent ORDER BY Id",
        reader => ReadRow(reader, child.Columns),
        ("@company", Session.CompanyId), ("@parent", parentId));

    public void SaveChildren(ChildTableDefinition child, int parentId, IEnumerable<Row> lines)
    {
        Database.Execute(
            $"DELETE FROM {child.Name} WHERE Id_Empresa = @company AND {child.ParentColumn} = @parent",
            ("@company", Session.CompanyId), ("@parent", parentId));
        foreach (var line in lines)
        {
            var columns = string.Join(", ", child.Columns);
            var names = string.Join(", ", child.Columns.Select((_, i) => $"@c{i}"));
            Database.Execute(
                $"INSERT INTO {child.Name} (DtHr, Id_Empresa, UsuID, {child.ParentColumn}, {columns}) " +
                $"VALUES (@when, @company, @user, @parent, {names})",
                [
                    ("@when", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
                    ("@company", Session.CompanyId), ("@user", Session.UserId), ("@parent", parentId),
                    .. child.Columns.Select((c, i) => ($"@c{i}", (object?)line.Get(c))),
                ]);
        }
    }

    private static Row ReadRow(MySqlDataReader reader, IReadOnlyList<string> columns)
    {
        var row = new Row { Id = reader.Number("Id") };
        row["Id"] = row.Id.ToString(CultureInfo.InvariantCulture);
        foreach (var column in columns)
        {
            row[column] = reader.Text(column);
        }

        return row;
    }
}
