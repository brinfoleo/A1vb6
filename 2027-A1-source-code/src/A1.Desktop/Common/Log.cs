using A1.Core.Common;

namespace A1.Desktop.Common;

/// <summary>The log of the running program, kept in the "logs" folder next to it when that is writable.</summary>
internal static class Log
{
    private static FileLog _log = Create();

    public static string CurrentFile => _log.CurrentFile;

    public static void SetUser(Session session, Func<string> screen) => _log.Context = () =>
        $"empresa={session.CompanyId} usuario={session.UserId} estacao={Environment.MachineName} tela={screen()}";

    public static void Info(string message) => _log.Write("INFO", message);

    public static void Warning(string message) => _log.Write("WARN", message);

    public static void Error(string message, Exception? exception = null) => _log.Write("ERROR", message, exception);

    private static FileLog Create()
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "logs");
        try
        {
            Directory.CreateDirectory(folder);
            var probe = Path.Combine(folder, $".probe-{Environment.ProcessId}");
            File.WriteAllText(probe, "");
            File.Delete(probe);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "A1", "logs");
        }

        return new FileLog(folder);
    }
}
