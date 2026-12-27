using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>
/// Users and groups, migrated from the VB6 formUsuGerenciador. Passwords stay as plain text, as VB6 reads them.
/// </summary>
internal sealed partial class UserManagerForm : Form
{
    private const string UserTable = "usugerenciador";
    private const string GroupTable = "usugerenciadorgrupo";
    private const string AccessTable = "usugerenciadoracessos";
    private const string DefaultPassword = "123";

    private enum Editing
    {
        Nothing,
        User,
        Group,
    }

    /// <summary>In the order of the flags in the Permissao column.</summary>
    private static readonly string[] Rights = ["Incluir", "Alterar", "Excluir", "Imprimir", "Consultar"];

    private readonly Services _services;
    private readonly Permissions _permissions;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private readonly List<ToolStripButton> _browsing = [];
    private readonly List<ToolStripButton> _editingButtons = [];
    private Dictionary<string, string> _loaded = [];
    private Editing _editing;
    private int _userId;
    private int _groupId;
    private bool _checking;

    public UserManagerForm(Services services)
    {
        _services = services;
        _permissions = services.Permissions.For("formUsuGerenciador");
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.Manual;
        Location = Point.Empty;

        InitializeComponent();
        RowForm.StretchTabs(sstGerenciador);
        BuildToolbar();
        ConfigureGrid(msfgUsuarios, ("id", 40), ("Nome", 160), ("Login", 85));
        ConfigureGrid(msfgGrupos, ("id", 40), ("Nome do grupo", 120), ("Descrição", 145));
        ConfigureControls();
        SetEditing(Editing.Nothing);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!_permissions.View)
        {
            Messages.Error("Acesso NEGADO!");
            Close();
            return;
        }

        ListUsers();
        ListGroups();
    }

    private void BuildToolbar()
    {
        ToolStripButton Button(string icon, string tooltip, Action action, List<ToolStripButton>? state)
        {
            using var stream = typeof(CrudForm).Assembly.GetManifestResourceStream($"{icon}.ico")!;
            using var image = new Icon(stream, 16, 16);
            var button = new ToolStripButton(tooltip, image.ToBitmap(), (_, _) => action())
            {
                DisplayStyle = ToolStripItemDisplayStyle.Image,
            };
            _toolbar.Items.Add(button);
            state?.Add(button);
            return button;
        }

        Button("usernew", "Incluir Usuario", NewUser, _browsing);
        Button("useredit", "Alterar Usuario", EditUser, _browsing);
        Button("userdelete", "Excluir Usuario", DeleteUser, _browsing);
        _toolbar.Items.Add(new ToolStripSeparator());
        Button("groupnew", "Incluir Grupo", NewGroup, _browsing);
        Button("groupedit", "Alterar Grupo", EditGroup, _browsing);
        Button("groupdelete", "Excluir Grupo", DeleteGroup, _browsing);
        _toolbar.Items.Add(new ToolStripSeparator());
        Button("save", "Salvar", Save, _editingButtons);
        Button("cancel", "Cancelar", Cancel, _editingButtons);
        _toolbar.Items.Add(new ToolStripSeparator());
        if (_services.ShowTableMaintenance)
        {
            Button("maintenance", "Manutenção da Tabela", Messages.NotMigrated, _browsing);
        }
        Controls.Add(_toolbar);
    }

    private static void ConfigureGrid(DataGridView grid, params (string Title, int Width)[] columns)
    {
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.RowHeadersVisible = false;
        grid.MultiSelect = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.BackgroundColor = SystemColors.Window;
        foreach (var (title, width) in columns)
        {
            grid.Columns[grid.Columns.Add(title, title)].Width = width;
        }
    }

    private void ConfigureControls()
    {
        cboUsuNome.DropDownStyle = cboGrupo.DropDownStyle = ComboBoxStyle.DropDownList;
        cboUsuNome.DropDown += (_, _) => cboUsuNome.Reload(_services.Rows.Rows("rhfuncionariocadastro")
            .Select(r => $"{Number(r["Id"]):000} - {r["xNome"]}"));
        cboGrupo.DropDown += (_, _) =>
        {
            var current = (cboGrupo.SelectedItem as Choice)?.Code;
            cboGrupo.Items.Clear();
            cboGrupo.Items.AddRange([.. _services.Rows.Rows(GroupTable).Select(r => (object)GroupChoice(r))]);
            cboGrupo.SelectedItem = cboGrupo.Items.Cast<Choice>().FirstOrDefault(c => c.Code == current);
        };
        lstUsuMenu.CheckOnClick = true;
        lstUsuMenu.Items.AddRange(["01 - Comercial", "02 - Faturamento", "03 - Financeiro"]);
        chkSenhaPadrao.CheckedChanged += (_, _) =>
        {
            chkTrocarSenha.Checked = chkSenhaPadrao.Checked;
            chkTrocarSenha.Enabled = _editing == Editing.User && !chkSenhaPadrao.Checked;
        };
        trvGrupos.CheckBoxes = true;
        trvGrupos.AfterCheck += (_, e) => Spread(e.Node!);
        msfgUsuarios.SelectionChanged += (_, _) =>
        {
            if (msfgUsuarios.Focused && msfgUsuarios.CurrentRow?.Tag is int id)
            {
                ShowUser(id);
            }
        };
        msfgGrupos.SelectionChanged += (_, _) =>
        {
            if (msfgGrupos.Focused && msfgGrupos.CurrentRow?.Tag is int id)
            {
                ShowGroup(id);
            }
        };
        msfgUsuarios.CellClick += (_, e) => Clicked(msfgUsuarios, e.RowIndex, ShowUser);
        msfgGrupos.CellClick += (_, e) => Clicked(msfgGrupos, e.RowIndex, ShowGroup);

        static void Clicked(DataGridView grid, int index, Action<int> show)
        {
            if (index >= 0 && grid.Rows[index].Tag is int id)
            {
                show(id);
            }
        }
    }

    /// <summary>A screen ticks its rights with it, and a right ticks its screen.</summary>
    private void Spread(TreeNode node)
    {
        if (_checking)
        {
            return;
        }

        _checking = true;
        foreach (TreeNode child in node.Nodes)
        {
            child.Checked = node.Checked;
        }

        if (node.Checked && node.Parent is { } parent)
        {
            parent.Checked = true;
        }

        _checking = false;
    }

    private void SetEditing(Editing editing)
    {
        _editing = editing;
        _browsing.ForEach(b => b.Enabled = editing == Editing.Nothing);
        _editingButtons.ForEach(b => b.Enabled = editing != Editing.Nothing);
        msfgUsuarios.Enabled = msfgGrupos.Enabled = editing == Editing.Nothing;
        foreach (var control in new Control[]
            { cboUsuNome, txtUsuLogin, cboGrupo, chkSenhaPadrao, chkTrocarSenha, chkSenhaNuncaExpira, chkSuperUsuario, lstUsuMenu })
        {
            control.Enabled = editing == Editing.User;
        }

        foreach (var control in new Control[] { txtGrupoNome, txtGrupoDescricao, trvGrupos })
        {
            control.Enabled = editing == Editing.Group;
        }
    }

    private static int Number(string value) => int.Parse(value, CultureInfo.InvariantCulture);

    private static Choice GroupChoice(IReadOnlyDictionary<string, string> row) =>
        new(row["Id"], $"{Number(row["Id"]):0000} - {row["grupo_Nome"]}");

    private void ListUsers() => List(msfgUsuarios, UserTable, "Usu_Nome", "Usu_Login");

    private void ListGroups() => List(msfgGrupos, GroupTable, "grupo_Nome", "grupo_Descricao");

    private void List(DataGridView grid, string table, string first, string second)
    {
        grid.Rows.Clear();
        foreach (var row in _services.Rows.Rows(table))
        {
            var index = grid.Rows.Add(row["Id"], row[first], row[second]);
            grid.Rows[index].Tag = Number(row["Id"]);
        }

        grid.ClearSelection();
    }

    private void ClearUser()
    {
        _userId = 0;
        _loaded = [];
        cboUsuNome.Items.Clear();
        cboGrupo.Items.Clear();
        txtUsuLogin.Clear();
        chkSenhaPadrao.Checked = chkTrocarSenha.Checked = chkSenhaNuncaExpira.Checked = chkSuperUsuario.Checked = false;
        for (var i = 0; i < lstUsuMenu.Items.Count; i++)
        {
            lstUsuMenu.SetItemChecked(i, false);
        }
    }

    private void ShowUser(int id)
    {
        ClearUser();
        if (_services.Rows.Get(UserTable, id) is not { } row)
        {
            return;
        }

        _userId = id;
        cboUsuNome.ShowOnly(row["Usu_Nome"]);
        txtUsuLogin.Text = row["Usu_Login"];
        if (_services.Rows.Rows(GroupTable).FirstOrDefault(g => Number(g["Id"]).ToString() == row["Usu_Grupo"]) is { } group)
        {
            cboGrupo.ShowOnly(GroupChoice(group));
        }

        chkTrocarSenha.Checked = row["Usu_TrocaSenha"] is "1" or "True";
        chkSenhaNuncaExpira.Checked = row["Usu_SenhaNuncaExpira"] is "1" or "True";
        chkSuperUsuario.Checked = row["Usu_SuperUsuario"] is "1" or "True";
        var menus = row.GetValueOrDefault("Usu_Menus") ?? "";
        for (var i = 0; i < lstUsuMenu.Items.Count; i++)
        {
            lstUsuMenu.SetItemChecked(i, i < menus.Length && menus[i] == '1');
        }

        _loaded = UserValues();
    }

    private Dictionary<string, string> UserValues() => new()
    {
        ["Usu_Nome"] = cboUsuNome.Value(),
        ["Usu_Login"] = txtUsuLogin.Text.Trim(),
        ["Usu_Grupo"] = (cboGrupo.SelectedItem as Choice)?.Code ?? "",
        ["Usu_TrocaSenha"] = chkTrocarSenha.Checked ? "1" : "0",
        ["Usu_SenhaNuncaExpira"] = chkSenhaNuncaExpira.Checked ? "1" : "0",
        ["Usu_SuperUsuario"] = chkSuperUsuario.Checked ? "1" : "0",
        ["Usu_Menus"] = string.Concat(
            Enumerable.Range(0, lstUsuMenu.Items.Count).Select(i => lstUsuMenu.GetItemChecked(i) ? "1" : "0")),
    };

    private void ClearGroup()
    {
        _groupId = 0;
        _loaded = [];
        txtGrupoNome.Clear();
        txtGrupoDescricao.Clear();
        trvGrupos.Nodes.Clear();
    }

    private IReadOnlyList<IReadOnlyDictionary<string, string>> Accesses(int group) =>
        group == 0 ? [] : _services.Rows.Rows(AccessTable, "Id", false, group, "GrupoId");

    private void ShowGroup(int id)
    {
        ClearGroup();
        if (id != 0)
        {
            if (_services.Rows.Get(GroupTable, id) is not { } row)
            {
                return;
            }

            _groupId = id;
            txtGrupoNome.Text = row["grupo_Nome"];
            txtGrupoDescricao.Text = row["grupo_Descricao"];
            _loaded = GroupValues();
        }

        ShowTree();
    }

    private void ShowTree()
    {
        var stored = Accesses(_groupId).GroupBy(r => r["Formulario"], StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        _checking = true;
        trvGrupos.BeginUpdate();
        trvGrupos.Nodes.Clear();
        foreach (var screen in _services.Rows.Rows("usugerenciadorformularios", "Descricao", shared: true))
        {
            var name = screen["Formulario"];
            var line = stored.GetValueOrDefault(name);
            var flags = line?["Permissao"] ?? "";
            var node = trvGrupos.Nodes.Add(screen["Descricao"] == "" ? name : screen["Descricao"]);
            node.Tag = (name, line);
            for (var i = 0; i < Rights.Length; i++)
            {
                node.Nodes.Add(Rights[i]).Checked = i < flags.Length && flags[i] == '1';
            }

            node.Checked = flags.Contains('1');
        }

        trvGrupos.EndUpdate();
        _checking = false;
    }

    private Dictionary<string, string> GroupValues() => new()
    {
        ["grupo_Nome"] = txtGrupoNome.Text.Trim(),
        ["grupo_Descricao"] = txtGrupoDescricao.Text.Trim(),
    };

    private static bool Allowed(bool allowed)
    {
        if (!allowed)
        {
            Messages.Error("Acesso NEGADO!");
        }

        return allowed;
    }

    private void NewUser()
    {
        if (!Allowed(_permissions.Create))
        {
            return;
        }

        sstGerenciador.SelectedIndex = 0;
        ClearUser();
        SetEditing(Editing.User);
    }

    private void EditUser()
    {
        if (!Allowed(_permissions.Edit))
        {
            return;
        }

        sstGerenciador.SelectedIndex = 0;
        if (_userId == 0)
        {
            Messages.Info("Selecione um Usuario.");
            return;
        }

        SetEditing(Editing.User);
        cboUsuNome.Enabled = false;
    }

    private void DeleteUser()
    {
        if (!Allowed(_permissions.Delete))
        {
            return;
        }

        sstGerenciador.SelectedIndex = 0;
        if (_userId == 0)
        {
            Messages.Info("Selecione um Usuario.");
        }
        else if (_userId == _services.UserId)
        {
            Messages.Info("O usuário em uso não pode ser excluído.");
        }
        else if (Messages.Confirm($"Deseja realmente excluir o Usuario {cboUsuNome.Value()}."))
        {
            _services.Rows.Delete(UserTable, _userId);
            ClearUser();
            ListUsers();
        }
    }

    private void NewGroup()
    {
        if (!Allowed(_permissions.Create))
        {
            return;
        }

        sstGerenciador.SelectedIndex = 1;
        ShowGroup(0);
        SetEditing(Editing.Group);
    }

    private void EditGroup()
    {
        if (!Allowed(_permissions.Edit))
        {
            return;
        }

        sstGerenciador.SelectedIndex = 1;
        if (_groupId == 0)
        {
            Messages.Info("Selecione um Grupo.");
            return;
        }

        SetEditing(Editing.Group);
    }

    private void DeleteGroup()
    {
        if (!Allowed(_permissions.Delete))
        {
            return;
        }

        sstGerenciador.SelectedIndex = 1;
        if (_groupId == 0)
        {
            Messages.Info("Selecione um Grupo.");
        }
        else if (_services.Rows.Rows(UserTable).Any(u => u["Usu_Grupo"] == _groupId.ToString(CultureInfo.InvariantCulture)))
        {
            Messages.Info("Há usuários neste grupo.");
        }
        else if (Messages.Confirm($"Deseja realmente excluir o grupo {txtGrupoNome.Text}."))
        {
            foreach (var line in Accesses(_groupId))
            {
                _services.Rows.Delete(AccessTable, Number(line["Id"]));
            }

            _services.Rows.Delete(GroupTable, _groupId);
            ClearGroup();
            ListGroups();
        }
    }

    private static List<ColumnValue> Changed(Dictionary<string, string> values, Dictionary<string, string> loaded, int id) =>
    [
        .. values.Where(v => id == 0 || v.Value != loaded.GetValueOrDefault(v.Key))
            .Select(v => new ColumnValue(v.Key, v.Value)),
    ];

    private void Save()
    {
        if (_editing == Editing.User)
        {
            SaveUser();
        }
        else
        {
            SaveGroup();
        }
    }

    private void SaveUser()
    {
        var values = UserValues();
        var problem =
            values["Usu_Nome"] == "" || values["Usu_Login"] == "" ? "Informe o nome e o login." :
            values["Usu_Grupo"] == "" ? "Selecione um grupo." :
            _userId == 0 && !chkSenhaPadrao.Checked ? "Marque \"Senha padrão\" para o novo usuário poder entrar." : null;
        if (problem is not null)
        {
            Messages.Info(problem);
            return;
        }

        var changed = Changed(values, _loaded, _userId);
        if (chkSenhaPadrao.Checked)
        {
            changed.Add(new ColumnValue("Usu_Senha", DefaultPassword, true));
        }

        if (changed.Count > 0)
        {
            _services.Rows.Save(UserTable, _userId, changed);
        }

        SetEditing(Editing.Nothing);
        ClearUser();
        ListUsers();
    }

    private void SaveGroup()
    {
        var values = GroupValues();
        if (values["grupo_Nome"] == "")
        {
            Messages.Info("Informe o nome do grupo.");
            return;
        }

        var changed = Changed(values, _loaded, _groupId);
        if (changed.Count > 0)
        {
            _groupId = _services.Rows.Save(GroupTable, _groupId, changed);
        }

        foreach (TreeNode node in trvGrupos.Nodes)
        {
            var (name, line) = ((string, IReadOnlyDictionary<string, string>?))node.Tag!;
            var flags = string.Concat(node.Nodes.Cast<TreeNode>().Select(n => n.Checked ? "1" : "0"));
            if (line is null)
            {
                if (flags.Contains('1'))
                {
                    _services.Rows.Save(AccessTable, 0,
                    [
                        new("GrupoId", _groupId.ToString(CultureInfo.InvariantCulture)), new("Formulario", name, true),
                        new("Permissao", flags),
                    ]);
                }
            }
            else if (line["Permissao"] != flags)
            {
                _services.Rows.Save(AccessTable, Number(line["Id"]), [new("Permissao", flags)]);
            }
        }

        SetEditing(Editing.Nothing);
        ClearGroup();
        ListGroups();
    }

    private void Cancel()
    {
        SetEditing(Editing.Nothing);
        ClearUser();
        ClearGroup();
    }
}
