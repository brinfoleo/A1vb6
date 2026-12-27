using System.Text;
using MySqlConnector;

namespace A1.Data;

/// <summary>Connection settings read from the A1.cfg file the VB6 application already uses.</summary>
public sealed record DatabaseSettings(string Server, uint Port, string Database, string User, string Password)
{
    public static DatabaseSettings Load(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        return Parse(File.ReadAllLines(path, Encoding.GetEncoding(1252)));
    }

    public static DatabaseSettings Parse(IEnumerable<string> lines)
    {
        var values = lines
            .Where(line => !line.StartsWith('#') && line.Contains('='))
            .Select(line => line.Split('=', 2))
            .ToDictionary(pair => pair[0].Trim(), pair => pair[1].Trim(), StringComparer.OrdinalIgnoreCase);

        string Required(string key) => values.TryGetValue(key, out var value)
            ? value
            : throw new InvalidDataException($"A chave \"{key}\" não existe no arquivo de configuração.");

        return new DatabaseSettings(
            Required("IP"), uint.Parse(Required("PORT")), Required("nmDatabase"), Required("USU"), Required("Senha"));
    }

    public string ToConnectionString() => new MySqlConnectionStringBuilder
    {
        Server = Server,
        Port = Port,
        Database = Database,
        UserID = User,
        Password = Password,
        // The MySQL 5.1 server in use has no TLS set up.
        SslMode = MySqlSslMode.None,
        AllowZeroDateTime = true,
    }.ConnectionString;
}
