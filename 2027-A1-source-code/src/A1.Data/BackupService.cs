using System.Globalization;
using System.Text;
using A1.Core.Common;

namespace A1.Data;

/// <summary>The VB6 formBackup: dump the whole database to a .sql file, run one back and repair the tables.</summary>
public sealed class BackupService(Database database)
{
    private const int RowsPerInsert = 100;

    /// <summary>The "Backup" folder under the storage folder of the settings, or under the program's.</summary>
    public string Folder()
    {
        var storage = database.Query(
            "SELECT pFileArmazenamento FROM configuracoes ORDER BY Id_Empresa LIMIT 1",
            r => r.Text("pFileArmazenamento")).FirstOrDefault();
        return Path.Combine(string.IsNullOrWhiteSpace(storage) ? AppContext.BaseDirectory : storage.Trim(), "Backup");
    }

    public static string FileName(DateTime now) =>
        "A1 " + now.ToString("yyyy-MM-dd HH';'mm';'ss", CultureInfo.InvariantCulture) + ".sql";

    /// <summary>Writes every table; the file only gets its name once complete.</summary>
    public void Backup(string path, bool data, Action<string> progress)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        var partial = path + ".part";
        var name = database.Query("SELECT DATABASE() AS name", r => r.Text("name")).First();
        using (var file = new StreamWriter(partial, false, new UTF8Encoding(false)))
        {
            file.WriteLine("#");
            file.WriteLine($"# Base de Dados: {name};");
            file.WriteLine($"# Inicio/Hora: {DateTime.Now.ToString("dd/MM/yy HH:mm:ss", CultureInfo.InvariantCulture)}");
            file.WriteLine("#");
            file.WriteLine("SET NAMES utf8mb4;");
            file.WriteLine("SET FOREIGN_KEY_CHECKS=0;");
            foreach (var table in Tables())
            {
                progress(table);
                var create = "";
                database.Each($"SHOW CREATE TABLE {Quoted(table)}", r => create = r.GetString(1));
                file.WriteLine();
                file.WriteLine($"DROP TABLE IF EXISTS {Quoted(table)};");
                file.WriteLine(create + ";");
                if (data)
                {
                    Rows(table, file);
                }
            }

            file.WriteLine("SET FOREIGN_KEY_CHECKS=1;");
            file.WriteLine("# Fim do Backup");
        }

        File.Move(partial, path, overwrite: true);
    }

    // The server writes each value as a SQL literal, so no type is converted here.
    private void Rows(string table, TextWriter file)
    {
        var columns = database.Query(
            $"SHOW COLUMNS FROM {Quoted(table)}", r => (Name: r.Text("Field"), Type: r.Text("Type").ToLowerInvariant()));
        var values = columns.Select(c => c.Type.Contains("blob") || c.Type.Contains("binary") || c.Type.StartsWith("bit")
            ? $"IF({Quoted(c.Name)} IS NULL, 'NULL', CONCAT('X''', HEX({Quoted(c.Name)}), ''''))"
            : $@"REPLACE(REPLACE(QUOTE({Quoted(c.Name)}), '\n', '\\n'), '\r', '\\r')");
        var insert = $"INSERT INTO {Quoted(table)} ({string.Join(",", columns.Select(c => Quoted(c.Name)))}) VALUES";
        var count = 0;
        database.Each($"SELECT {string.Join(",", values)} FROM {Quoted(table)}", r =>
        {
            file.Write(count % RowsPerInsert == 0 ? (count == 0 ? "" : ";" + file.NewLine) + insert + file.NewLine : "," + file.NewLine);
            file.Write('(');
            for (var i = 0; i < r.FieldCount; i++)
            {
                if (i > 0)
                {
                    file.Write(',');
                }

                file.Write(r.GetValue(i) is byte[] bytes ? Encoding.UTF8.GetString(bytes) : Convert.ToString(r.GetValue(i), CultureInfo.InvariantCulture));
            }

            file.Write(')');
            count++;
        });
        if (count > 0)
        {
            file.WriteLine(";");
        }
    }

    /// <summary>Runs every statement of a backup over the database, on one connection.</summary>
    public void Restore(string path, Action<string> progress)
    {
        using var file = new StreamReader(path, EncodingOf(path));
        database.InTransaction("Restaurar backup", connection =>
        {
            var count = 0;
            foreach (var statement in SqlScript.Statements(file))
            {
                connection.Execute(statement);
                if (++count % 20 == 0)
                {
                    progress($"{count} comandos executados");
                }
            }

            return count;
        });
    }

    public void Repair(Action<string> progress)
    {
        foreach (var table in Tables())
        {
            progress(table);
            database.Each($"REPAIR TABLE {Quoted(table)}", _ => { });
        }
    }

    private List<string> Tables() => database.Query(
        "SELECT TABLE_NAME FROM information_schema.TABLES WHERE TABLE_SCHEMA = DATABASE() AND TABLE_TYPE = 'BASE TABLE' ORDER BY TABLE_NAME",
        r => r.Text("TABLE_NAME"));

    private static string Quoted(string name) => "`" + name.Replace("`", "``") + "`";

    // Files written by VB6 are in Windows-1252; ours are UTF-8.
    private static Encoding EncodingOf(string path)
    {
        try
        {
            using var reader = new StreamReader(path, new UTF8Encoding(false, true));
            var buffer = new char[65536];
            while (reader.Read(buffer, 0, buffer.Length) > 0)
            {
            }

            return new UTF8Encoding(false);
        }
        catch (DecoderFallbackException)
        {
            System.Text.Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return System.Text.Encoding.GetEncoding(1252);
        }
    }
}
