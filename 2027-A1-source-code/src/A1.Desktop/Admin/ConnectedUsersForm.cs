using A1.Core.Users;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>The VB6 formUsuConexaoGerenciador: who has the program open.</summary>
internal sealed class ConnectedUsersForm : Form
{
    private readonly Services _services;
    private readonly DataGridView _grid = Grids.Create(
        new Point(8, 8), new Size(884, 320), ("ID", 45), ("Programa", 90), ("Computador", 130), ("IP", 110),
        ("Usuário", 180), ("Data", 80), ("Hora", 70), ("Status", 150));

    public ConnectedUsersForm(Services services)
    {
        _services = services;
        var permissions = services.Permissions.For("formUsuConexaoGerenciador");
        Text = "Gerenciador de Conexão de Usuarios";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        ClientSize = new Size(900, 370);

        var buttons = new[]
        {
            Grids.Button("&Atualizar", 8, 336, Reload),
            Grids.Button("&Verificar", 114, 336, () => OnSelected(services.Station.Check)),
            Grids.Button("&Excluir", 220, 336, () => OnSelected(id =>
            {
                if (!permissions.Delete)
                {
                    Messages.Error("Acesso NEGADO!");
                }
                else if (Messages.Confirm("Deseja excluir o usuario desta lista?"))
                {
                    services.Station.Remove(id);
                }
            })),
        };
        foreach (var button in buttons)
        {
            button.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
        }

        Controls.Add(_grid);
        Controls.AddRange(buttons);
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Reload();
        };
    }

    private void Reload()
    {
        _grid.Rows.Clear();
        foreach (var station in _services.Station.Stations())
        {
            _grid.Rows.Add(station);
        }
    }

    private void OnSelected(Action<int> action)
    {
        if (_grid.CurrentRow is { } row && int.TryParse(Convert.ToString(row.Cells[0].Value), out var id))
        {
            action(id);
            Reload();
        }
        else
        {
            Messages.Info("Selecione um usuário.");
        }
    }
}
