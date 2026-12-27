using A1.Desktop.Common;

namespace A1.Desktop;

internal static class Messages
{
    private const string Title = "A1";

    public static void Info(string text) => MessageBox.Show(text, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);

    public static void Error(string text)
    {
        Log.Error(text);
        MessageBox.Show(text, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    public static bool Confirm(string text) => MessageBox.Show(
        text, Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes;

    public static void NotMigrated() => Info("Esta função ainda não está disponível no novo sistema.");
}
