using System.Globalization;
using A1.Core.Common;
using A1.Core.Stock;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Payroll;

namespace A1.Data;

public sealed class PayrollRepository(Database database, Session session) : IPayrollRepository
{
    private const string LineTable = "rhfuncionariofolhadepagamento";

    private (string, object?) Company => ("@company", session.CompanyId);

    private static string Now => DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);

    public IReadOnlyList<LookupItem> EmployeeNames() =>
        [.. Employees().Select(e => new LookupItem(e.Id, $"{e.Id:0000} - {e.Name}"))];

    public IReadOnlyList<Employee> Employees() => Employees("");

    public IReadOnlyList<Employee> Sellers() => Employees(" AND Comissao IS NOT NULL AND Comissao <> 0");

    private IReadOnlyList<Employee> Employees(string condition) => database.Query(
        $"SELECT * FROM rhfuncionariocadastro WHERE Id_Empresa = @company{condition} ORDER BY xNome",
        r =>
        {
            var row = NfeRepository.ReadRow(r);
            return new Employee(
                Integer(row["Id"]), row["xNome"], row["CPF"], row["Cargo"], row["CargaHoraria"],
                Number(row["Salario"]), row["FolhaPonto"] == "1");
        },
        Company);

    public IReadOnlyList<PayrollLine> Lines(int employeeId, string monthYear) => database.Query(
        $"SELECT * FROM {LineTable} WHERE Id_Empresa = @company AND IDFunc = @employee AND MesAno = @month ORDER BY Id",
        r =>
        {
            var row = NfeRepository.ReadRow(r);
            return new PayrollLine(
                Integer(row["Id"]), row["descricao"], Number(row["Valor"]),
                !row["Cd"].StartsWith("D", StringComparison.OrdinalIgnoreCase));
        },
        Company, ("@employee", employeeId), ("@month", monthYear));

    public void Save(int employeeId, string monthYear, PayrollLine line, string document = "")
    {
        if (employeeId == 0 || line.Description.Trim() == "" || line.Value <= 0 ||
            !DateOnly.TryParseExact("01/" + monthYear, "dd/MM/yyyy", out _))
        {
            throw new IssueException("Informe funcionário, mês/ano (MM/AAAA), descrição e valor.");
        }

        var value = line.Value.ToString("0.00", CultureInfo.InvariantCulture);
        var description = line.Id == 0
            ? LegacyText.ForInsert(line.Description.Trim())
            : LegacyText.ForUpdate(line.Description.Trim());
        var parameters = new (string, object?)[]
        {
            Company, ("@now", Now), ("@user", session.UserId), ("@employee", employeeId), ("@month", monthYear),
            ("@description", description), ("@value", value), ("@cd", line.Credit ? "C" : "D"), ("@id", line.Id),
            ("@document", document == "" ? null : document),
        };
        database.Execute(
            line.Id == 0
                ? $"INSERT INTO {LineTable} (DtHr, Id_Empresa, UsuID, IDFunc, MesAno, descricao, Valor, Cd, Doc) " +
                  "VALUES (@now, @company, @user, @employee, @month, @description, @value, @cd, @document)"
                : $"UPDATE {LineTable} SET DtHr = @now, UsuID = @user, descricao = @description, Valor = @value, " +
                  "Cd = @cd WHERE Id_Empresa = @company AND Id = @id",
            parameters);
    }

    public void Delete(int lineId) => database.Execute(
        $"DELETE FROM {LineTable} WHERE Id_Empresa = @company AND Id = @id", Company, ("@id", lineId));

    // As VB6: sales invoices of the seller that were not cancelled, with the commission stored on their items.
    public IReadOnlyList<CommissionInvoice> Commission(CommissionFilter filter)
    {
        var conditions =
            "n.Id_Empresa = @company AND n.ide_tpNF = 1 AND n.ide_natOp = 'VENDA' " +
            "AND n.ger_Vendedor = @employee AND n.canc_nProt IS NULL";
        var parameters = new List<(string, object?)> { Company, ("@employee", filter.EmployeeId) };
        // As VB6, an unticked box lists the invoices without that movement.
        conditions += " AND n.movFisco = @fiscal AND n.movFinanceiro = @financial";
        parameters.AddRange(
            [("@fiscal", filter.FiscalOnly ? 1 : 0), ("@financial", filter.FinancialOnly ? 1 : 0)]);

        if (filter.FirstNumber is { } first && filter.LastNumber is { } last)
        {
            conditions += " AND CAST(n.ide_nNF AS UNSIGNED) BETWEEN @first AND @last";
            parameters.AddRange([("@first", first), ("@last", last)]);
        }
        else
        {
            conditions += " AND n.ide_dEmi BETWEEN @from AND @to";
            parameters.AddRange(
                [("@from", filter.From.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
                    ("@to", filter.To.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))]);
        }

        // The test database has no indexes, so the items are read once for all invoices instead of joined.
        var invoices = database.Query(
            $"SELECT n.IdNFe, n.ide_nNF, n.ide_dEmi, n.dest_xNome, n.total_vProd FROM faturamentonfe n " +
            $"WHERE {conditions} ORDER BY n.ide_nNF",
            NfeRepository.ReadRow, [.. parameters]);
        if (invoices.Count == 0)
        {
            return [];
        }

        var keys = invoices.Select((invoice, i) => ($"@k{i}", (object?)invoice["IdNFe"])).ToList();
        var items = database.Query(
                "SELECT Id, IdNFe, det_xProd, det_vProd, comissao_pComissao, comissao_vComissao " +
                "FROM faturamentonfeitens WHERE Id_Empresa = @company " +
                $"AND IdNFe IN ({string.Join(", ", keys.Select(k => k.Item1))}) ORDER BY Id",
                NfeRepository.ReadRow, [Company, .. keys])
            .ToLookup(
                row => row["IdNFe"],
                row => new CommissionItem(
                    Integer(row["Id"]), row["det_xProd"], Number(row["det_vProd"]),
                    Number(row["comissao_pComissao"]), Number(row["comissao_vComissao"])));
        return
        [
            .. invoices.Select(row => new CommissionInvoice(
                row["IdNFe"], row["ide_nNF"],
                DateOnly.TryParse(row["ide_dEmi"], CultureInfo.InvariantCulture, out var date)
                    ? date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : "",
                row["dest_xNome"], Number(row["total_vProd"]), [.. items[row["IdNFe"]]])),
        ];
    }

    public void ChangeSeller(string accessKey, int employeeId) => database.Execute(
        "UPDATE faturamentonfe SET ger_Vendedor = @employee WHERE Id_Empresa = @company AND IdNFe = @key",
        Company, ("@employee", employeeId), ("@key", accessKey));

    public void ChangeCommission(int itemId, decimal rate, decimal value) => database.Execute(
        "UPDATE faturamentonfeitens SET comissao_pComissao = @rate, comissao_vComissao = @value " +
        "WHERE Id_Empresa = @company AND Id = @id",
        Company, ("@id", itemId), ("@rate", rate.ToString("0.000", CultureInfo.InvariantCulture)),
        ("@value", value.ToString("0.00", CultureInfo.InvariantCulture)));

    private static int Integer(string value) => int.TryParse(value, out var number) ? number : 0;

    private static decimal Number(string value) => ProductRules.Number(value);
}
