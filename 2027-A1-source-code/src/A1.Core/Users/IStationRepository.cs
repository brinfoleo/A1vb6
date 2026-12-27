namespace A1.Core.Users;

/// <summary>
/// What the VB6 application does around signing in: the maintenance lock, the start-up warnings, the icon
/// toolbars of the user and the list of connected stations, shared by both applications.
/// </summary>
public interface IStationRepository
{
    /// <summary>The database is locked for maintenance (version "99999999" in "updatesistema").</summary>
    bool UnderMaintenance();

    /// <summary>The date of the last use, if the computer's date is well before it; otherwise records today.</summary>
    DateOnly? DateBeforeLastUse(DateOnly today);

    /// <summary>The expiry of the digital certificate, if filled in the settings.</summary>
    DateOnly? CertificateExpiry();

    /// <summary>"Usu_Menus": one "1" or "0" for each icon toolbar.</summary>
    string Toolbars();

    /// <summary>Lists this station as connected, adding it again if it was removed.</summary>
    void KeepConnected(string station, string address);

    void Disconnect(string address);

    /// <summary>Id, program, computer, address, user, date, time, status.</summary>
    IReadOnlyList<string[]> Stations();

    /// <summary>Asks a station to answer: it goes back to "CONECTADO" within half a minute if it is running.</summary>
    void Check(int id);

    void Remove(int id);
}
