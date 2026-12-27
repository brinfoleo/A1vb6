using A1.Core.Users;

namespace A1.Desktop.Login;

/// <summary>Replacement for the VB6 formUsuTrocarSenha.</summary>
internal sealed class ChangePasswordForm : Form
{
    public ChangePasswordForm(IUserRepository users, int companyId, int userId)
    {
        Text = "A1 - Trocar senha";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(320, 156);

        TextBox Field(string label, int top)
        {
            var box = new TextBox { Location = new Point(120, top), Width = 180, UseSystemPasswordChar = true };
            Controls.Add(new Label { Text = label, Location = new Point(12, top + 3), AutoSize = true });
            Controls.Add(box);
            return box;
        }

        var old = Field("Senha antiga:", 16);
        var password = Field("Nova senha:", 48);
        var confirmation = Field("Confirmação:", 80);
        var save = new Button { Text = "&Gravar", Location = new Point(222, 118), Size = new Size(78, 26) };
        Controls.Add(save);
        AcceptButton = save;

        save.Click += (_, _) =>
        {
            if (password.Text.Trim() == "" || password.Text != confirmation.Text)
            {
                Messages.Info("Senhas informadas divergentes. Favor verificar!");
            }
            else if (!users.ChangePassword(companyId, userId, old.Text, password.Text))
            {
                Messages.Info("Senha antiga inválida!");
            }
            else
            {
                Messages.Info("Senha alterada com sucesso!");
                DialogResult = DialogResult.OK;
            }
        };
    }
}
