using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using MySqlConnector;

namespace A1.Data;

public sealed class NfeRepository(Database database, Session session) : INfeRepository
{
    private (string, object?) Company => ("@company", session.CompanyId);

    public IReadOnlyList<NfeSummary> List(NfeListFilter filter)
    {
        // As VB6 filters: by date the box only restricts when ticked, by number it is matched either way.
        var (where, order) = filter.By switch
        {
            NfeListBy.IssueDate => (
                "n.ide_dEmi >= @from AND n.ide_dEmi <= @to" + (filter.SentOnly ? " AND n.EnvioRF = 1" : ""),
                "CAST(n.ide_nNF AS UNSIGNED)"),
            NfeListBy.Number => (
                "n.EnvioRF = @sent AND CAST(n.ide_nNF AS UNSIGNED) BETWEEN @first AND @last",
                "CAST(n.ide_nNF AS UNSIGNED)"),
            _ => ("n.dest_xNome = @recipient", "n.Id LIMIT 100"),
        };

        return database.Query(
            "SELECT n.Id, n.ide_nNF, n.IdNFe, n.nProt, n.ide_dEmi, n.dest_idDest, n.dest_xNome, n.EnvioRF, n.cStat, " +
            "n.StatusNFe, n.canc_Status, n.canc_xJust, n.canc_nProt, n.inut_nProt, n.ide_tpAmb, u.Usu_Login " +
            "FROM faturamentonfe n LEFT JOIN usugerenciador u ON u.Id = n.UsuID " +
            $"WHERE n.Id_Empresa = @company AND {where} ORDER BY {order}",
            Summary,
            Company, ("@from", filter.From.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
            ("@to", filter.To.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
            ("@sent", filter.SentOnly ? 1 : 0), ("@first", filter.FirstNumber), ("@last", filter.LastNumber),
            ("@recipient", filter.Recipient));
    }

    private static NfeSummary Summary(MySqlDataReader r)
    {
        var sent = r.Text("EnvioRF") is "1" or "True";
        var protocol = r.Text("nProt").Trim();
        var status = r.Text("canc_Status") != "" ? r.Text("canc_Status")
            : !sent ? "*** NFe não enviada a Receita Federal ***"
            : r.Text("StatusNFe") == "" ? "Aguardando..."
            : $"{r.Text("cStat")} - {r.Text("StatusNFe")}";
        var awaits = sent && protocol == "" && r.Text("inut_nProt") == ""
            || r.Text("canc_xJust") != "" && r.Text("canc_nProt") == ""
            || sent && r.Text("cStat") == "";

        return new NfeSummary(
            r.Number("Id"), r.Text("ide_nNF"), r.Text("IdNFe"), protocol,
            r.Date("ide_dEmi"),
            $"{(int.TryParse(r.Text("dest_idDest"), out var id) ? id : 0):00000} - {r.Text("dest_xNome")}",
            status, r.Text("Usu_Login").ToUpperInvariant(), r.Text("ide_tpAmb") == "1", sent, awaits);
    }

    public IReadOnlyList<string> Recipients(string prefix) => database.Query(
        "SELECT DISTINCT dest_xNome FROM faturamentonfe WHERE Id_Empresa = @company AND dest_xNome LIKE @prefix " +
        "ORDER BY dest_xNome",
        r => r.Text("dest_xNome"), Company, ("@prefix", prefix.Trim() + "%"));

    public IReadOnlyList<string> EmailLog(string accessKey) => database.Query(
        "SELECT CAST(DtHr AS CHAR) AS DtHr, Status FROM faturamentonfesendmail " +
        "WHERE Id_Empresa = @company AND IdNFe = @key",
        r => $"{r.Text("DtHr")} - {r.Text("Status").ToLowerInvariant()}", Company, ("@key", accessKey));

    public IReadOnlyList<MailAddress> MailAddresses(int customerId) => database.Query(
        "SELECT EmailNFe, EmailCom, EmailFin, eMail FROM clientes WHERE Id_Empresa = @company AND Id = @id",
        r => new[]
        {
            new MailAddress("NFe", r.Text("EmailNFe")), new MailAddress("Comercial", r.Text("EmailCom")),
            new MailAddress("Financeiro", r.Text("EmailFin")), new MailAddress("Contato", r.Text("eMail")),
        },
        Company, ("@id", customerId)).SelectMany(a => a).ToList();

    public void LogEmail(string accessKey, int customerId, string status) => database.Execute(
        "INSERT INTO faturamentonfesendmail (DtHr, Id_Empresa, UsuID, idNFe, idCliente, Status) " +
        "VALUES (@now, @company, @user, @key, @customer, @status)",
        Company, ("@now", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
        ("@user", session.UserId), ("@key", accessKey), ("@customer", customerId),
        ("@status", LegacyText.ForInsert(status)));

    public IReadOnlyList<int> TitleIds(string accessKey) => database.Query(
        "SELECT Id FROM financeirocontasprcadastro WHERE Id_Empresa = @company AND ide_NFe = @key ORDER BY Vencimento, Id",
        r => r.Number("Id"), Company, ("@key", accessKey));

    public (string AccessKey, int SellerId)? FindByNumber(int number) => database.Query(
        "SELECT IdNFe, ger_Vendedor FROM faturamentonfe " +
        "WHERE Id_Empresa = @company AND CAST(ide_nNF AS UNSIGNED) = @number ORDER BY Id DESC LIMIT 1",
        r => ((string AccessKey, int SellerId)?)(r.Text("IdNFe"), r.Number("ger_Vendedor")),
        Company, ("@number", number)).FirstOrDefault();

    public NfeDocument? Load(string accessKey, bool needsCharges = true)
    {
        var header = Rows("faturamentonfe", accessKey).FirstOrDefault();
        var items = Rows("faturamentonfeitens", accessKey);
        var charges = Rows("faturamentonfecobranca", accessKey);
        if (header is null || items.Count == 0 || needsCharges && charges.Count == 0)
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
