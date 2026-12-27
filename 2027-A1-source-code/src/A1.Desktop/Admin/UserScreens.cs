using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>Usuários, from the VB6 formUsuGerenciador. Passwords stay as plain text, as VB6 reads them.</summary>
internal sealed class UsersForm(Services services) : EditorForm(services, new(
    "Sistema - Usuários", "usugerenciador", "formUsuGerenciador",
    [
        new("Usu_Nome", "Nome"),
        new("Usu_Login", "Login"),
        new("Usu_Senha", "Senha", EditorKind.Password),
        new("Usu_Grupo", "Grupo", EditorKind.Choice,
            Choices: Lists.Table(services, "usugerenciadorgrupo", Lists.Numbered("grupo_Nome"))),
        new("Usu_TrocaSenha", "Trocar senha no próximo acesso", EditorKind.Check),
        new("Usu_SenhaNuncaExpira", "Senha nunca expira", EditorKind.Check),
        new("Usu_SuperUsuario", "Super usuário", EditorKind.Check),
    ])
{
    Describe = r => r["Usu_Nome"],
    OrderBy = "Usu_Nome",
    Validate = v => v["Usu_Nome"].Trim() == "" || v["Usu_Login"].Trim() == "" || v["Usu_Senha"] == "" ||
        v["Usu_Grupo"] == "" ? "Informe nome, login, senha e grupo." : null,
});

/// <summary>Groups and what each may do on every screen, from the VB6 formUsuGerenciador.</summary>
internal sealed class GroupsForm : EditorForm
{
    private const string Access = "usugerenciadoracessos";

    public GroupsForm(Services services) : this(services, PermissionGrid()) { }

    private GroupsForm(Services services, DataGridView grid) : base(services, new(
        "Sistema - Grupos de Usuários", "usugerenciadorgrupo", "formUsuGerenciador",
        [new("grupo_Nome", "Nome do grupo"), new("grupo_Descricao", "Descrição")])
    {
        Describe = r => r["grupo_Nome"],
        OrderBy = "grupo_Nome",
        Validate = v => v["grupo_Nome"].Trim() == "" ? "Informe o nome do grupo." : null,
        Extra = Extra(services, grid),
    })
    {
    }

    private static DataGridView PermissionGrid()
    {
        var grid = new DataGridView
        {
            RowHeadersVisible = false, BackgroundColor = SystemColors.Window, AllowUserToAddRows = false,
        };
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Tela", Width = 260, ReadOnly = true });
        foreach (var title in new[] { "Novo", "Alterar", "Excluir", "Imprimir", "Consultar" })
        {
            grid.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = title, Width = 65 });
        }

        return grid;
    }

    private static EditorExtra Extra(Services services, DataGridView grid)
    {
        var store = services.Rows;
        IReadOnlyList<IReadOnlyDictionary<string, string>> Stored(int group) =>
            group == 0 ? [] : store.Rows(Access, "Id", false, group, "GrupoId");

        return new EditorExtra(
            "Permissões", grid,
            Load: group =>
            {
                var stored = Stored(group).GroupBy(r => r["Formulario"], StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
                grid.Rows.Clear();
                foreach (var screen in store.Rows("usugerenciadorformularios", "Descricao", shared: true))
                {
                    var name = screen["Formulario"];
                    var line = stored.GetValueOrDefault(name);
                    var flags = line?["Permissao"] ?? "";
                    var index = grid.Rows.Add(
                        [screen["Descricao"] == "" ? name : screen["Descricao"],
                            .. Enumerable.Range(0, 5).Select(i => (object)(i < flags.Length && flags[i] == '1'))]);
                    grid.Rows[index].Tag = (name, line);
                }
            },
            Save: group =>
            {
                grid.EndEdit();
                foreach (DataGridViewRow row in grid.Rows)
                {
                    var (name, line) = ((string, IReadOnlyDictionary<string, string>?))row.Tag!;
                    var flags = string.Concat(Enumerable.Range(1, 5).Select(i => row.Cells[i].Value is true ? "1" : "0"));
                    if (line is null)
                    {
                        if (flags != "00000")
                        {
                            store.Save(Access, 0,
                            [
                                new("GrupoId", group.ToString(CultureInfo.InvariantCulture)), new("Formulario", name, true),
                                new("Permissao", flags),
                            ]);
                        }
                    }
                    else if (line["Permissao"] != flags)
                    {
                        store.Save(Access, int.Parse(line["Id"], CultureInfo.InvariantCulture), [new("Permissao", flags)]);
                    }
                }
            },
            Delete: group =>
            {
                if (store.Rows("usugerenciador").Any(u => u["Usu_Grupo"] == group.ToString(CultureInfo.InvariantCulture)))
                {
                    throw new A1.Core.Invoicing.IssueException("Há usuários neste grupo.");
                }

                foreach (var line in Stored(group))
                {
                    store.Delete(Access, int.Parse(line["Id"], CultureInfo.InvariantCulture));
                }
            });
    }
}
