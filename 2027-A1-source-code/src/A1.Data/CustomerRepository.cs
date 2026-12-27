using A1.Core.Common;
using A1.Core.Customers;
using MySqlConnector;

namespace A1.Data;

public sealed class CustomerRepository(Database database, Session session)
    : RecordRepository<Customer>(database, session), ICustomerRepository
{
    protected override string Table => "clientes";

    protected override string TaxIdColumn => "Doc";

    protected override string[] SearchColumns =>
        ["Id", "xNome", "Doc", "IE", "xLgr", "Nro", "xCpl", "xBairro", "xMun", "UF", "Fone", "eMail", "EmailNFe"];

    protected override Customer Read(MySqlDataReader row) => CustomerColumns.Read(row);

    protected override (string Column, object? Value)[] Write(Customer record, Func<string, string> format) =>
        CustomerColumns.Write(record, format);

    protected override int IdOf(Customer record) => record.Id;

    public IReadOnlyList<InvoiceSummary> ListInvoices(int customerId, int sinceYear) => Database.Query(
        """
        SELECT Id, ide_dEmi, ide_serie, ide_nNF, IdNFe, total_vNF, canc_nProt, canc_Status, StatusNFe
        FROM faturamentonfe
        WHERE Id_Empresa = @company AND dest_idDest = @customer AND movfisco = 1 AND YEAR(ide_dEmi) >= @year
        """,
        row => new InvoiceSummary(
            row.Number("Id"),
            row.Date("ide_dEmi"),
            row.Text("ide_serie"),
            row.Text("ide_nNF"),
            row.Text("IdNFe"),
            row.Text("total_vNF"),
            row.IsDBNull(row.GetOrdinal("canc_nProt")) ? row.Text("StatusNFe") : row.Text("canc_Status")),
        ("@company", Session.CompanyId), ("@customer", customerId), ("@year", sinceYear));
}
