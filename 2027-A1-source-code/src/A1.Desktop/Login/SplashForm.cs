namespace A1.Desktop.Login;

/// <summary>The VB6 frmSplash: its picture, the version and what is being done.</summary>
internal sealed class SplashForm : Form
{
    private readonly Label _message = new()
    {
        Location = new Point(6, 326), AutoSize = true, BackColor = Color.Transparent, ForeColor = Color.White,
    };

    public SplashForm()
    {
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.CenterScreen;
        ShowInTaskbar = false;
        ClientSize = new Size(574, 348);
        Font = new Font("Microsoft Sans Serif", 9F);
        using var stream = typeof(SplashForm).Assembly.GetManifestResourceStream("splash.jpg")!;
        using var picture = Image.FromStream(stream);
        BackgroundImage = new Bitmap(picture, ClientSize);

        Label Caption(string text, int x, int y, float size) => new()
        {
            Text = text, Location = new Point(x, y), AutoSize = true, BackColor = Color.Transparent,
            ForeColor = Color.White, Font = new Font("Microsoft Sans Serif", size),
        };
        var title = Caption("Sistema para Gerenciamento de Empresas", 8, 158, 12F);
        title.BackColor = Color.FromArgb(38, 38, 38);
        var version = Application.ProductVersion.Split('+')[0];
        Controls.AddRange(
        [
            title, Caption(version, 500, 6, 9F), Caption("© A1 – Gerenciamento de empresas", 8, 222, 9F),
            Caption("NF-e 4.0", 308, 316, 9F), _message,
        ]);
    }

    /// <summary>Shows the splash with what is about to happen.</summary>
    public void Say(string message)
    {
        _message.Text = message;
        Show();
        Refresh();
        Application.DoEvents();
    }
}
