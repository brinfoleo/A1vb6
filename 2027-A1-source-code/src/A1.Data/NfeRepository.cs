using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using MySqlConnector;

namespace A1.Data;

public sealed class NfeRepository(Database database, Session session) : INfeRepository
{
    private (string, object?) Company => ("@company", session.CompanyId);

    public IReadOnlyList<NfeSummary> Latest(string number, int limit) => database.Query(
        "SELECT Id, ide_nNF, ide_serie, ide_dEmi, dest_xNome, total_vNF, StatusNFe, canc_Status, IdNFe, ide_tpAmb " +
        "FROM faturamentonfe WHERE Id_Empresa = @company AND (@number = '' OR CAST(ide_nNF AS UNSIGNED) = @number) " +
        $"ORDER BY Id DESC LIMIT {limit}",
        r => new NfeSummary(
            r.Number("Id"), r.Text("ide_nNF"), r.Text("ide_serie"), r.Date("ide_dEmi")?.ToString("dd/MM/yyyy") ?? "",
            r.Text("dest_xNome"), r.Text("total_vNF"),
            r.Text("canc_Status") == "" ? r.Text("StatusNFe") : r.Text("canc_Status"),
            r.Text("IdNFe"), r.Text("ide_tpAmb") == "1"),
        Company, ("@number", number.Trim()));

    public NfeDocument? Load(string accessKey)
    {
        var header = Rows("faturamentonfe", accessKey).FirstOrDefault();
        var items = Rows("faturamentonfeitens", accessKey);
        var charges = Rows("faturamentonfecobranca", accessKey);
        if (header is null || items.Count == 0 || charges.Count == 0)
        {
            return null;
        }

        var settings = database.Query(
            "SELECT fusoHorario, DataContigencia, HoraContigencia, MotivoContigencia FROM configuracoes " +
            "WHERE Id_Empresa = @company",
            r => new NfeSettings(
                r.IsDBNull(0) ? "-03:00" : r.Text("fusoHorario"), r.Text("DataContigencia"),
                r.Text("HoraContigencia"), r.Text("MotivoContigencia")),
            Company).FirstOrDefault() ?? new NfeSettings("-03:00", "", "", "");

        var means = database.Query(
            "SELECT Id, formaPgto FROM financeirotipodocumento WHERE Id_Empresa = @company",
            r => (Id: r.Text("Id"), Means: r.Text("formaPgto")), Company)
            .ToDictionary(m => m.Id, m => m.Means);

        return new NfeDocument(header, items, charges, settings, means);
    }

    private List<NfeRow> Rows(string table, string accessKey) => database.Query(
        $"SELECT * FROM {table} WHERE Id_Empresa = @company AND IdNFe = @key ORDER BY Id",
        ReadRow, Company, ("@key", accessKey));

    internal static NfeRow ReadRow(MySqlDataReader reader)
    {
        var values = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < reader.FieldCount; i++)
        {
            values[reader.GetName(i)] = reader.IsDBNull(i)
                ? null
                : Text(reader.GetValue(i));
        }

        return new NfeRow(values);
    }

    // Zero dates are allowed by the connection, so dates arrive as MySqlDateTime.
    private static string? Text(object value) => value switch
    {
        MySqlDateTime { IsValidDateTime: false } => "",
        MySqlDateTime date => date.GetDateTime().ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        DateTime date => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture),
    };
}
