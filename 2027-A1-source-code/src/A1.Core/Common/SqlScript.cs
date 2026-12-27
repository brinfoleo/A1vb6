using System.Text;

namespace A1.Core.Common;

/// <summary>Splits a SQL dump into statements.</summary>
public static class SqlScript
{
    /// <summary>
    /// The statements of a script, without their semicolons. Semicolons and comment marks inside quotes are text.
    /// Lines starting with "#" or "--" and "/* */" blocks are comments.
    /// </summary>
    public static IEnumerable<string> Statements(TextReader script)
    {
        var statement = new StringBuilder();
        var quote = '\0';
        var comment = false;
        while (script.ReadLine() is { } line)
        {
            var trimmed = line.TrimStart();
            if (quote == '\0' && !comment && (trimmed.StartsWith('#') || trimmed.StartsWith("--", StringComparison.Ordinal)))
            {
                continue;
            }

            for (var i = 0; i < line.Length; i++)
            {
                var c = line[i];
                var next = i + 1 < line.Length ? line[i + 1] : '\0';
                if (comment)
                {
                    if (c == '*' && next == '/')
                    {
                        comment = false;
                        i++;
                    }
                }
                else if (quote != '\0')
                {
                    statement.Append(c);
                    if (c == '\\' && quote != '`' && next != '\0')
                    {
                        statement.Append(next);
                        i++;
                    }
                    else if (c == quote)
                    {
                        quote = '\0';
                    }
                }
                else if (c == '/' && next == '*' && (i + 2 >= line.Length || line[i + 2] != '!'))
                {
                    comment = true;
                    i++;
                }
                else if (c == ';')
                {
                    if (statement.ToString().Trim() is { Length: > 0 } complete)
                    {
                        yield return complete;
                    }

                    statement.Clear();
                }
                else
                {
                    statement.Append(c);
                    if (c is '\'' or '"' or '`')
                    {
                        quote = c;
                    }
                }
            }

            statement.Append('\n');
        }

        if (statement.ToString().Trim() is { Length: > 0 } last)
        {
            yield return last;
        }
    }
}
