using System.Text;

namespace A1.Data;

/// <summary>The "key=value" lines of A1.cfg; lines starting with # are comments.</summary>
public static class ConfigFile
{
    public static IReadOnlyDictionary<string, string> Load(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        return Parse(File.ReadAllLines(path, Encoding.GetEncoding(1252)));
    }

    public static IReadOnlyDictionary<string, string> Parse(IEnumerable<string> lines) => lines
        .Where(line => !line.StartsWith('#') && line.Contains('='))
        .Select(line => line.Split('=', 2))
        .ToDictionary(pair => pair[0].Trim(), pair => pair[1].Trim(), StringComparer.OrdinalIgnoreCase);
}
