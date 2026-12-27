using A1.Core.Common;

namespace A1.Core.Tests;

public class SqlScriptTests
{
    private static List<string> Split(string script) => [.. SqlScript.Statements(new StringReader(script))];

    [Fact]
    public void Semicolons_and_comment_marks_inside_quotes_are_text()
    {
        var statements = Split("# header;\nSET NAMES utf8mb4;\nINSERT INTO t VALUES ('a;b','it\\'s # --','x''y');\n");

        Assert.Equal(["SET NAMES utf8mb4", "INSERT INTO t VALUES ('a;b','it\\'s # --','x''y')"], statements);
    }

    [Fact]
    public void A_statement_may_take_several_lines_and_blocks_are_skipped()
    {
        var statements = Split("/* old;\n dump */\nCREATE TABLE t (\n  id INT\n);\n-- end\nDROP TABLE t");

        Assert.Equal(["CREATE TABLE t (\n  id INT\n)", "DROP TABLE t"], statements);
    }
}
