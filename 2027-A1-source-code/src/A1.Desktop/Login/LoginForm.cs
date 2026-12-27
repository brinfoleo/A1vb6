using System.Drawing.Drawing2D;
using A1.Core.Users;

namespace A1.Desktop.Login;

/// <summary>Replacement for the VB6 frmlogin, in the colours of the splash screen.</summary>
internal sealed class LoginForm : Form
{
    private const int Banner = 250;
    private static readonly Color Accent = Color.FromArgb(31, 148, 184);
    private static readonly Color Dark = Color.FromArgb(38, 38, 38);
    private static readonly Color Grey = Color.FromArgb(110, 110, 110);

    private readonly IUserRepository _users;
    private readonly ComboBox _company = new()
    {
        Location = new Point(Banner + 40, 100), Width = 300, DropDownWidth = 460, DropDownStyle = ComboBoxStyle.DropDownList,
        FlatStyle = FlatStyle.System,
    };
    private readonly TextBox _login = new() { Location = new Point(Banner + 40, 162), Width = 300 };
    private readonly TextBox _password = new() { Location = new Point(Banner + 40, 224), Width = 300, UseSystemPasswordChar = true };

    public LoginForm(IUserRepository users)
    {
        _users = users;
        Text = "A1 - Login";
        Font = new Font("Segoe UI", 10F);
        BackColor = Color.White;
        DoubleBuffered = true;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(Banner + 380, 360);

        var enter = Flat("&Entrar", new Rectangle(Banner + 40, 278, 196, 38), Accent, Color.White);
        var quit = Flat("&Sair", new Rectangle(Banner + 244, 278, 96, 38), Color.White, Grey);
        quit.FlatAppearance.BorderSize = 1;
        quit.FlatAppearance.BorderColor = Color.FromArgb(200, 200, 200);
        quit.DialogResult = DialogResult.Cancel;
        enter.Click += (_, _) => SignIn();
        AcceptButton = enter;
        CancelButton = quit;

        var title = new Label
        {
            Text = "Acesse sua conta", Location = new Point(Banner + 37, 30), AutoSize = true, ForeColor = Dark,
            Font = new Font("Segoe UI Light", 18F),
        };
        Controls.AddRange(
        [
            title,
            Caption("Empresa", 78), _company,
            Caption("Login", 140), _login,
            Caption("Senha", 202), _password,
            enter, quit,
        ]);

        _company.Items.AddRange([.. users.Companies().Cast<object>()]);
        if (_company.Items.Count == 1)
        {
            _company.SelectedIndex = 0;
            _company.Enabled = false;
        }

        ActiveControl = _company.Items.Count == 1 ? _login : _company;
    }

    private static Label Caption(string text, int y) =>
        new() { Text = text, Location = new Point(Banner + 37, y), AutoSize = true, ForeColor = Grey };

    private static Button Flat(string text, Rectangle bounds, Color back, Color fore)
    {
        var button = new Button
        {
            Text = text, Bounds = bounds, BackColor = back, ForeColor = fore, FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand, UseVisualStyleBackColor = false,
        };
        button.FlatAppearance.BorderSize = 0;
        return button;
    }

    // The banner on the left, drawn so that it stays sharp at any screen scale.
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var graphics = e.Graphics;
        var scale = DeviceDpi / 96F;
        graphics.ScaleTransform(scale, scale);
        var area = new Rectangle(0, 0, Banner, 360);
        using var back = new LinearGradientBrush(area, Color.FromArgb(42, 214, 210), Color.FromArgb(14, 45, 105), 60F);
        graphics.FillRectangle(back, area);
        using var block = new SolidBrush(Color.FromArgb(58, 205, 232));
        graphics.FillRectangle(block, 30, 80, 110, 90);
        graphics.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
        using var name = new Font("Segoe UI Light", 40F);
        using var text = new Font("Segoe UI", 12F);
        using var small = new Font("Segoe UI", 8.25F);
        using var centred = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };

        // Sizes in points already follow the screen scale.
        graphics.ResetTransform();
        RectangleF At(float x, float y, float width, float height) => new(x * scale, y * scale, width * scale, height * scale);
        graphics.DrawString("A1", name, Brushes.White, At(30, 80, 110, 90), centred);
        graphics.DrawString("Sistema para Gerenciamento de Empresas", text, Brushes.White, At(28, 190, 200, 90));
        graphics.DrawString($"Versão {Application.ProductVersion.Split('+')[0]}", small, Brushes.White, At(28, 326, 200, 20));
    }

    public int CompanyId { get; private set; }

    public SignedInUser? User { get; private set; }

    public string Password => _password.Text;

    private void SignIn()
    {
        if (_company.SelectedItem is not Company company)
        {
            Messages.Info("Selecione uma empresa.");
            return;
        }

        User = _users.Authenticate(company.Id, _login.Text, _password.Text);
        if (User is null)
        {
            Messages.Info("LOGIN ou SENHA inválido.");
            return;
        }

        CompanyId = company.Id;
        DialogResult = DialogResult.OK;
    }
}
