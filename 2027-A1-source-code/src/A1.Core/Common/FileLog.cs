using System.Globalization;
using System.Text;

namespace A1.Core.Common;

/// <summary>
/// A daily text log used to investigate problems reported by users. Logging never raises an error of its own.
/// </summary>
public sealed class FileLog
{
    private const string Prefix = "a1-";
    private readonly Lock _lock = new();

    public FileLog(string folder, int daysKept = 30)
    {
        Folder = folder;
        try
        {
            Directory.CreateDirectory(folder);
            foreach (var old in Directory.GetFiles(folder, Prefix + "*.log")
                         .Where(f => File.GetLastWriteTime(f) < DateTime.Now.AddDays(-daysKept)))
            {
                File.Delete(old);
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // A log that cannot be prepared must not stop the program.
        }
    }

    public string Folder { get; }

    /// <summary>Who and where, added to every entry.</summary>
    public Func<string> Context { get; set; } = () => "";

    public string CurrentFile =>
        Path.Combine(Folder, Prefix + DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + ".log");

    public void Write(string level, string message, Exception? exception = null)
    {
        var entry = new StringBuilder()
            .Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture))
            .Append(" [").Append(level).Append("] ").Append(Context()).Append(' ')
            .AppendLine(message.ReplaceLineEndings(" "));
        if (exception is not null)
        {
            entry.AppendLine(exception.ToString());
        }

        try
        {
            lock (_lock)
            {
                File.AppendAllText(CurrentFile, entry.ToString(), Encoding.UTF8);
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // Nothing useful can be done when the log itself cannot be written.
        }
    }
}
