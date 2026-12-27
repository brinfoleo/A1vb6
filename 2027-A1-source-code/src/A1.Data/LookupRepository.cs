using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Data;

public sealed class LookupRepository(Database database, Session session) : ILookupRepository
{
    public IReadOnlyList<string> States() =>
        database.Query("SELECT Sigla FROM tributacaouf ORDER BY Sigla", row => row.Text("Sigla"));

    public IReadOnlyList<string> Cities(string state) => database.Query(
        "SELECT Descricao FROM tributacaomunicipio WHERE UF = @state ORDER BY Descricao",
        row => row.Text("Descricao").ToUpperInvariant(),
        ("@state", state.Trim().ToUpperInvariant()));

    public (string State, string City) CompanyLocation() => database.Query(
        "SELECT UF, Mun FROM empresas WHERE Id = @company",
        row => (row.Text("UF"), row.Text("Mun")),
        ("@company", session.CompanyId)).SingleOrDefault(("", ""));

    public IReadOnlyList<LookupItem> Carriers(string namePrefix) => database.Query(
        "SELECT Id, xNome FROM transportadoras WHERE Id_Empresa = @company AND xNome LIKE @prefix ORDER BY xNome",
        row => Item(row.Number("Id"), 5, row.Text("xNome")),
        ("@company", session.CompanyId), ("@prefix", namePrefix + "%"));

    public IReadOnlyList<LookupItem> CostCentres() => List(LookupKind.CostCentre);

    public IReadOnlyList<LookupItem> PaymentTerms() => List(LookupKind.PaymentTerms);

    public IReadOnlyList<LookupItem> DocumentTypes() => List(LookupKind.DocumentType);

    public IReadOnlyList<LookupItem> Accounts() => List(LookupKind.Account);

    public IReadOnlyList<LookupItem> SalesReps() => List(LookupKind.SalesRep);

    public LookupItem? Find(LookupKind kind, int id) => id == 0 ? null : List(kind, id).SingleOrDefault();

    private IReadOnlyList<LookupItem> List(LookupKind kind, int? id = null)
    {
        var (table, description, digits, perCompany) = kind switch
        {
            LookupKind.Carrier => ("transportadoras", "xNome", 5, true),
            LookupKind.CostCentre => ("financeirocentrocustos", "Descricao", 3, true),
            LookupKind.PaymentTerms => ("financeirocondicoespagamento", "Descricao", 3, true),
            LookupKind.DocumentType => ("financeirotipodocumento", "Descricao", 3, true),
            // The chart of accounts is shared by every company.
            LookupKind.Account => ("financeiroplanocontas", "CONCAT('(', IFNULL(Codigo, ''), ') ', IFNULL(Descricao, ''))", 3, false),
            LookupKind.SalesRep => ("rhfuncionariocadastro", "xNome", 4, true),
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };
        var order = kind switch
        {
            LookupKind.Account => "Codigo",
            LookupKind.SalesRep => "xNome",
            _ => "Id",
        };

        var sql = $"SELECT Id, {description} AS Text FROM {table} WHERE (@id IS NULL OR Id = @id)"
            + (perCompany ? " AND Id_Empresa = @company" : "")
            + $" ORDER BY {order}";

        return database.Query(
            sql,
            row => Item(row.Number("Id"), digits, row.Text("Text")),
            ("@id", id), ("@company", session.CompanyId));
    }

    private static LookupItem Item(int id, int digits, string text) =>
        new(id, $"{id.ToString().PadLeft(digits, '0')} - {text}");
}
