using A1.Core.Users;

namespace A1.Desktop.Login;

/// <summary>Replacement for the VB6 frmlogin.</summary>
internal sealed class LoginForm : Form
{
    private readonly IUserRepository _users;
    private readonly ComboBox _company = new() { Location = new Point(90, 16), Width = 290, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox _login = new() { Location = new Point(90, 50), Width = 180 };
    private readonly TextBox _password = new() { Location = new Point(90, 82), Width = 180, UseSystemPasswordChar = true };

    public LoginForm(IUserRepository users)
    {
        _users = users;
        Text = "A1 - Login";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(396, 156);

        var enter = new Button { Text = "&Entrar", Location = new Point(218, 118), Size = new Size(78, 26) };
        var quit = new Button
        {
            Text = "&Sair", Location = new Point(302, 118), Size = new Size(78, 26), DialogResult = DialogResult.Cancel,
        };
        enter.Click += (_, _) => SignIn();
        AcceptButton = enter;
        CancelButton = quit;

        Controls.AddRange(
        [
            new Label { Text = "Empresa:", Location = new Point(16, 19), AutoSize = true }, _company,
            new Label { Text = "Login:", Location = new Point(16, 53), AutoSize = true }, _login,
            new Label { Text = "Senha:", Location = new Point(16, 85), AutoSize = true }, _password,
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
