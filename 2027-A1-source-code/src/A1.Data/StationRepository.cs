using System.Globalization;
using A1.Core.Common;
using A1.Core.Users;

namespace A1.Data;

public sealed class StationRepository(Database database, Session session) : IStationRepository
{
    private (string, object?) Company => ("@company", session.CompanyId);

    public bool UnderMaintenance()
    {
        // The table only exists once VB6 has run.
        var exists = database.Query(
            "SELECT 1 FROM information_schema.TABLES WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'updatesistema'",
            _ => true).Count > 0;
        return exists && database.Query(
            "SELECT vAtual FROM updatesistema WHERE Id_Empresa = 0 ORDER BY vAtual LIMIT 1",
            r => r.Text("vAtual")).FirstOrDefault() == "99999999";
    }

    public DateOnly? DateBeforeLastUse(DateOnly today)
    {
        var last = Date(database.Query(
            "SELECT CAST(DtUltMov AS CHAR) AS DtUltMov FROM configuracoes WHERE Id = 1", r => r.Text("DtUltMov"))
            .FirstOrDefault());
        if (last is { } used && today < used.AddDays(-7))
        {
            return used;
        }

        database.Execute(
            "UPDATE configuracoes SET DtUltMov = @today WHERE Id = 1",
            ("@today", today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
        return null;
    }

    public DateOnly? CertificateExpiry() => Date(database.Query(
        "SELECT CAST(FinValCertDigital AS CHAR) AS Expiry FROM configuracoes WHERE Id_Empresa = @company LIMIT 1",
        r => r.Text("Expiry"), Company).FirstOrDefault());

    public string Toolbars() => database.Query(
        "SELECT Usu_Menus FROM usugerenciador WHERE Id_Empresa = @company AND Id = @user",
        r => r.Text("Usu_Menus"), Company, ("@user", session.UserId)).FirstOrDefault() ?? "";

    public void KeepConnected(string station, string address)
    {
        var mine = database.Query(
            "SELECT Id FROM conexaogerenciador WHERE Id_Empresa = @company AND ID_Usuario = @user AND IP = @address",
            r => r.Number("Id"), Company, ("@user", session.UserId), ("@address", address));
        if (mine.Count > 0)
        {
            database.Execute("UPDATE conexaogerenciador SET Status = 'CONECTADO' WHERE Id = @id", ("@id", mine[0]));
            return;
        }

        var name = database.Query(
            "SELECT Usu_Nome FROM usugerenciador WHERE Id_Empresa = @company AND Id = @user",
            r => r.Text("Usu_Nome"), Company, ("@user", session.UserId)).FirstOrDefault() ?? "";
        var now = DateTime.Now;
        database.Execute(
            "INSERT INTO conexaogerenciador (DtHr, Id_Empresa, UsuID, idPrg, Nome, IP, Usuario, ID_Usuario, Data, Hora, Status) " +
            "VALUES (@stamp, @company, @user, 'A1 .NET', @station, @address, @name, @user, @date, @time, 'Conectado')",
            Company, ("@user", session.UserId), ("@station", station), ("@address", address),
            ("@name", $"{session.UserId} - {(name.Length > 5 ? name[5..] : name).Trim()}"),
            ("@stamp", now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
            ("@date", now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)),
            ("@time", now.ToString("HH:mm:ss", CultureInfo.InvariantCulture)));
    }

    public void Disconnect(string address) => database.Execute(
        "DELETE FROM conexaogerenciador WHERE ID_Usuario = @user AND IP = @address",
        ("@user", session.UserId), ("@address", address));

    public IReadOnlyList<string[]> Stations() => database.Query(
        "SELECT Id, idPrg, Nome, IP, Usuario, CAST(Data AS CHAR) AS Data, Hora, Status FROM conexaogerenciador " +
        "WHERE Id_Empresa = @company ORDER BY IP",
        r => new[]
        {
            r.Text("Id"), r.Text("idPrg"), r.Text("Nome"), r.Text("IP"), r.Text("Usuario"),
            Date(r.Text("Data"))?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) ?? "", r.Text("Hora"), r.Text("Status"),
        },
        Company);

    public void Check(int id) => database.Execute(
        "UPDATE conexaogerenciador SET Status = @status WHERE Id_Empresa = @company AND Id = @id",
        Company, ("@id", id), ("@status", "CHECAR - " + DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture)));

    public void Remove(int id) => database.Execute(
        "DELETE FROM conexaogerenciador WHERE Id_Empresa = @company AND Id = @id", Company, ("@id", id));

    // The settings keep dates either as a date column or as "dd/MM/yyyy" text.
    private static DateOnly? Date(string? stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var date)
        || DateTime.TryParse(stored, CultureInfo.GetCultureInfo("pt-BR"), out date)
            ? date.Year > 1900 ? DateOnly.FromDateTime(date) : null
            : null;
}
