using System.Globalization;
using System.Net;
using System.Net.Sockets;
using A1.Core.Common;
using MySqlConnector;

namespace A1.Data;

/// <summary>Writes to the audit table the VB6 application keeps in the "datalake" database.</summary>
public sealed class AuditLog(Database database, Session session) : IAuditLog
{
    public void RecordDeletion(string description)
    {
        try
        {
            database.Execute(
                """
                INSERT INTO datalake.reglogdatabase (DtHr, Id_Empresa, UsuID, Chave, IDLog, ipOrigem, Descricao)
                VALUES (@when, @company, @user, NULL, 'D', @address, @description)
                """,
                ("@when", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
                ("@company", session.CompanyId),
                ("@user", session.UserId),
                ("@address", LocalAddress()),
                ("@description", description));
        }
        catch (MySqlException)
        {
            // As VB6, a server without the audit database does not turn a finished deletion into an error.
            // The database layer has already written the failure to the log file.
        }
    }

    private static string LocalAddress() => Dns.GetHostAddresses(Dns.GetHostName())
        .FirstOrDefault(a => a.AddressFamily == AddressFamily.InterNetwork)?.ToString() ?? "";
}
