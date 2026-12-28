using System.ComponentModel;
using System.Diagnostics;
using A1.Core.Common;
using A1.Core.Registers;
using A1.Core.Stock;
using A1.Desktop.Common;
using A1.Desktop.Registers;

namespace A1.Desktop.Products;

/// <summary>Product register, migrated from the VB6 formEstoqueProduto.</summary>
internal sealed partial class ProductForm : TableForm
{
    private const string UnknownNcm = "<<< Codigo NCM invalido. >>>";
    private static readonly ChildTableDefinition Kit = new("estoqueprodutokit", "idProduto", ["idItemKit", "qtd"]);
    private static readonly TableDefinition Products = new("estoqueproduto",
    [
        "Deposito", "Referencia", "CodigoBarras", "Descricao", "Status", "Grupo", "SubGrupo", "Fabricante",
        "Unidade", "QtdMinima", "QtdMedia", "Saldo", "InformacoesComplementares", "NCM", "MVA", "IPIAliquota",
        "IPICodEnquadramento", "IPICST", "ICMSOrigem", "ICMSCST", "Custo", "VlIPI", "Outros", "MarkUP", "Preco",
        "CalcAutomCusto", "CalcAutomIPI", "CalcAutomOutros", "CalcAutomMarkup", "CalcAutomPreco", "IncluirBalanco",
    ], DefaultWarehouseOnly: true);

    private readonly IProductRepository _products;
    private readonly StockSettings _settings;
    private decimal _shownBalance;
    private bool _loading;
    private int _historyOf;

    public ProductForm(Services services) : base(services, Products)
    {
        InitializeComponent();
        _products = services.Products;
        _settings = _products.Settings();

        foreach (var box in new[] { txtID, txtNCM, txtKitId, txtKitQtd, txtIPICodEnquadramento })
        {
            Kind(box, FieldKind.Digits);
        }

        foreach (var box in new[]
        {
            txtIPIAliquota, txtMVA, txtQtdMinima, txtQtdMedia, txtSaldo, txtCusto, txtVlIPI, txtOutros, txtMarkup,
            txtPreco,
        })
        {
            Numeric(box);
        }

        txtInformacoesComplementares.Multiline = true;
        txtInformacoesComplementares.ScrollBars = ScrollBars.Vertical;
        SetUpLists(services);
        SetUpPrices();
        SetUpGrids();
        SetUpKit();
        sstProdutos.SelectedIndexChanged += (_, _) => ShowHistory();
        txtNCM.TextChanged += (_, _) => ShowNcm();
        txtNCM.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.F3 && IsEditing)
            {
                SearchNcm(services);
            }
        };
        txtID.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.F3 && !IsEditing)
            {
                OnSearch();
            }
        };
        btoGerarReferencia.Click += (_, _) => GenerateReference();

        // Adding and removing attached files is not migrated yet.
        foreach (var control in new Control[] { btoFileBuscar, btoFileIncluir, btoFileExcluir, txtFile, txtFileDescricao })
        {
            control.Visible = false;
        }

        Start();
        AddToolbarButton("refresh", "Clonar Produto", Clone);
    }

    protected override string LegacyName => "formEstoqueProduto";

    // ---- lists ----

    private void SetUpLists(Services services)
    {
        Items(cboStatus, "Ativo", "Inativo");
        // A product is registered in the default warehouse, as in VB6, or it could not be found again.
        cboDeposito.DropDown += (_, _) => cboDeposito.Reload(Coded("estoquedeposito")
            .Where(c => _settings.DefaultWarehouse == 0 || Identifier(c) == _settings.DefaultWarehouse.ToString()));
        cboGrupo.DropDown += (_, _) => cboGrupo.Reload(Coded("estoquegrupos"));
        cboSubGrupo.DropDown += (_, _) => cboSubGrupo.Reload(Coded("estoquesubgrupo"));
        cboFabricante.DropDown += (_, _) => cboFabricante.Reload(Coded("estoquefabricante"));
        cboUnidade.DropDown += (_, _) => cboUnidade.Reload(_products.Units());
        cboICMSOrigem.DropDown += (_, _) => cboICMSOrigem.Reload(CodeList("ICMSOrigem"));
        cboICMSCST.DropDown += (_, _) => cboICMSCST.Reload(CodeList("ICMSCST"));
        cboIPICST.DropDown += (_, _) => cboIPICST.Reload(CodeList("IPICST"));
        foreach (var combo in new[] { cboICMSOrigem, cboICMSCST, cboIPICST })
        {
            combo.DropDownWidth = 420;
        }
    }

    private IEnumerable<string> Coded(string table) => Services
        .Table(new TableDefinition(table, ["Descricao"]))
        .List("Descricao")
        .Select(r => $"{r.Id:00000} - {r.Get("Descricao")}");

    private string CstTable(string column) => column switch
    {
        "ICMSOrigem" => "A",
        "IPICST" => "I",
        _ => _products.IsSimplesNacional() ? "C" : "B",
    };

    private IEnumerable<string> CodeList(string column) => _products.TaxCodes(CstTable(column))
        .Select(c => $"{(column == "IPICST" ? c.Code.PadLeft(2, '0') : c.Code)} - {c.Description}");

    protected override void ShowChoice(ComboBox combo, string column, string value)
    {
        var list = column switch
        {
            "Deposito" => Coded("estoquedeposito"),
            "Grupo" => Coded("estoquegrupos"),
            "SubGrupo" => Coded("estoquesubgrupo"),
            "Fabricante" => Coded("estoquefabricante"),
            "ICMSOrigem" or "ICMSCST" or "IPICST" => CodeList(column),
            _ => null,
        };
        // Manufacturer is optional and stored as 0 when not chosen; 0 is a real code elsewhere.
        if (column == "Fabricante" && value == "0")
        {
            value = "";
        }

        if (list is null || value == "")
        {
            combo.ShowOnly(value);
            return;
        }

        var numeric = int.TryParse(value, out var number);
        combo.ShowOnly(list.FirstOrDefault(item =>
            Code(item).Equals(value, StringComparison.OrdinalIgnoreCase)
            || (numeric && int.TryParse(Code(item), out var other) && other == number)) ?? value);
    }

    private static string Code(string item)
    {
        var dash = item.IndexOf(" - ", StringComparison.Ordinal);
        return (dash < 0 ? item : item[..dash]).Trim();
    }

    private static string Identifier(string item) =>
        int.TryParse(Code(item), out var id) ? id.ToString() : "";

    // ---- values ----

    protected override void Adjust(Row row)
    {
        foreach (var column in new[] { "Deposito", "Grupo", "SubGrupo", "Fabricante" })
        {
            row[column] = Identifier(row.Get(column));
        }

        foreach (var column in new[] { "ICMSOrigem", "ICMSCST", "IPICST" })
        {
            row[column] = Code(row.Get(column));
        }

        row["Status"] = row.Get("Status").ToUpperInvariant();
        row["Unidade"] = row.Get("Unidade").ToUpperInvariant();

        // The balance only changes through the Kardex.
        if (row.Id == 0)
        {
            row["Saldo"] = "0";
        }
        else
        {
            row.Remove("Saldo");
        }
    }

    protected override string? Validate(Row row)
    {
        if (row.Get("Deposito") == "") return "Depósito inválido. Favor verificar.";
        if (row.Get("Status") == "") return "Status inválido. Favor verificar.";
        if (_products.FindNcm(row.Get("NCM")) is not { } ncm) return "NCM inválido. Favor verificar.";
        if (row.Get("Grupo") == "") return "Grupo inválido. Favor verificar.";
        if (row.Get("SubGrupo") == "") return "Subgrupo inválido. Favor verificar.";
        if (!_products.Units().Contains(row.Get("Unidade"), StringComparer.OrdinalIgnoreCase))
            return "Unidade de armazenamento inválida. Favor verificar.";
        if (row.Get("IPICST") == "") return "Código de Situação Tributária IPI (CST) inválido. Favor verificar.";
        if (!_products.TaxCodes(CstTable("ICMSCST")).Any(c => c.Code == row.Get("ICMSCST")))
            return "Código de Situação Tributária ICMS (CST) inválido. Favor verificar.";
        if (ProductRules.Number(ncm.Ipi) != ProductRules.Number(row.Get("IPIAliquota"))
            && !Messages.Confirm("Alíquota de IPI difere da cadastrada no sistema! Deseja continuar?"))
            return "Gravação não realizada.";
        return null;
    }

    protected override void SaveLines(int id)
    {
        Repository.SaveChildren(Kit, id, msfgKit.Rows.Cast<DataGridViewRow>().Select(r => new Row
        {
            ["idItemKit"] = r.Cells[1].Value?.ToString() ?? "",
            ["qtd"] = r.Cells[3].Value?.ToString() ?? "",
        }));

        var change = ProductRules.Number(txtSaldo.Text) - _shownBalance;
        var warehouse = int.TryParse(Identifier(cboDeposito.Value()), out var chosen) ? chosen : _settings.DefaultWarehouse;
        _products.Move(id, warehouse, change, ProductRules.Number(txtCusto.Text),
            "AJUSTE AUTOMATICO DE SALDO NO KARDEX - [Cadastro Produto]");
    }

    protected override void LoadLines(int id)
    {
        _shownBalance = ProductRules.Number(txtSaldo.Text);
        txtID.Text = id.ToString();
        ClearKitEntry();

        foreach (var line in Repository.Children(Kit, id))
        {
            var item = int.TryParse(line.Get("idItemKit"), out var n) ? n : 0;
            msfgKit.Rows.Add(line.Id, item, _products.Description(item), line.Get("qtd"));
        }

        _historyOf = id;
        ShowHistory();

        foreach (var file in _products.Files(id))
        {
            var index = msfgDocAnexo.Rows.Add(file.Id, file.Description, "< Armazenado >");
            msfgDocAnexo.Rows[index].Tag = file.FileName;
        }
    }

    /// <summary>The invoice history is read only when its tab is looked at.</summary>
    private void ShowHistory()
    {
        if (_historyOf == 0 || sstProdutos.SelectedTab != sstProdutosPage3)
        {
            return;
        }

        foreach (var (grid, moves) in new[]
        {
            (msfgUltEntradas, _products.LastEntries(_historyOf)), (msfgUltSaidas, _products.LastExits(_historyOf)),
        })
        {
            grid.Rows.Clear();
            foreach (var move in moves)
            {
                grid.Rows.Add(move.Invoice, move.IssueDate, move.Party, move.UnitPrice, move.Quantity);
            }
        }

        _historyOf = 0;
    }

    protected override bool Display(int id)
    {
        _loading = true;
        try
        {
            return base.Display(id);
        }
        finally
        {
            _loading = false;
        }
    }

    // ---- states ----

    protected override void Prepare()
    {
        _historyOf = 0;
        _shownBalance = 0;
        ClearKitEntry();
        sstProdutos.SelectedIndex = 0;
        txtIPICodEnquadramento.Text = "999";
        cboStatus.ShowOnly("Ativo");
        chkIncluirBalanco.Checked = true;
        if (_settings.DefaultWarehouse != 0)
        {
            ShowChoice(cboDeposito, "Deposito", _settings.DefaultWarehouse.ToString());
        }
    }

    protected override void OnEdit()
    {
        base.OnEdit();
        if (IsEditing)
        {
            cboDeposito.Enabled = false;
        }
    }

    protected override void OnEditingChanged()
    {
        base.OnEditingChanged();
        txtID.Enabled = !IsEditing;
        foreach (var grid in new[] { msfgUltEntradas, msfgUltSaidas, msfgDocAnexo })
        {
            grid.Enabled = true;
        }

        ApplyPriceLocks();
    }

    protected override bool OnEnter()
    {
        if (FocusedControl() == txtID && !IsEditing && int.TryParse(txtID.Text, out var id))
        {
            ShowRecord(id);
            if (CurrentId == 0)
            {
                Messages.Info("Nenhum Registro encontrado!");
            }

            return true;
        }

        if (FocusedControl() == txtKitId && int.TryParse(txtKitId.Text, out var item))
        {
            lblKitDescr.Text = _products.Description(item);
        }

        return false;
    }

    protected override void OnDelete()
    {
        // VB6 only deletes products of the warehouse in use.
        if (CurrentId != 0 && _settings.DefaultWarehouse != 0
            && Identifier(cboDeposito.Value()) is var warehouse && warehouse != _settings.DefaultWarehouse.ToString())
        {
            Messages.Info("Este produto pertence a outro depósito e não pode ser excluído.");
            return;
        }

        base.OnDelete();
    }

    protected override void DeleteRecord(int id)
    {
        base.DeleteRecord(id);
        _products.DeleteDependents(id);
    }

    private void Clone()
    {
        if (CurrentId == 0 || IsEditing)
        {
            Messages.Info("Favor selecionar um produto.");
            return;
        }

        if (!Services.Permissions.For(LegacyName).Create)
        {
            Messages.Error("Acesso NEGADO!");
            return;
        }

        if (!Messages.Confirm($"Deseja realmente Clonar o produto: {txtDescricao.Text}?")
            || Repository.FindById(CurrentId) is not { } copy)
        {
            return;
        }

        var lines = Repository.Children(Kit, CurrentId);
        copy.Id = 0;
        // Unlike VB6, the copy starts without stock.
        copy["Saldo"] = "0";
        var id = Repository.Insert(copy);
        Repository.SaveChildren(Kit, id, lines);
        ShowRecord(id);
        Messages.Info($"Produto clonado com sucesso. Novo produto {id:000000}.");
    }

    protected override SearchResult Search(string? column, string text, SearchMode mode) => Services
        .Table(new TableDefinition("estoqueproduto",
            ["Descricao", "Referencia", "CodigoBarras", "NCM", "Status", "Saldo", "Unidade"],
            DefaultWarehouseOnly: true))
        .Search(column, text, mode);

    // ---- prices ----

    /// <summary>A number typed with a comma or a dot, kept as typed.</summary>
    private static void Numeric(TextBox box) => box.KeyPress += (_, e) =>
        e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar)
            && e.KeyChar is not (',' or '.') && !(e.KeyChar == '-' && box.SelectionStart == 0);

    private void SetUpPrices()
    {
        foreach (var check in new[]
        {
            chkCalcAutomCusto, chkCalcAutomIPI, chkCalcAutomOutros, chkCalcAutomMarkup, chkCalcAutomPreco,
        })
        {
            check.CheckedChanged += (_, _) =>
            {
                ApplyPriceLocks();
                Recalculate();
            };
        }

        foreach (var box in new[] { txtCusto, txtIPIAliquota, txtVlIPI, txtOutros, txtMarkup, txtPreco })
        {
            // Modified is set only by typing, so loading a record never rewrites its prices.
            box.Leave += (_, _) =>
            {
                if (IsEditing && box.Modified)
                {
                    if (box != txtIPIAliquota && box != txtMarkup && box.Text.Trim() != "")
                    {
                        box.Text = MoneyText.Format(ProductRules.Number(box.Text));
                    }

                    box.Modified = false;
                    Recalculate();
                }
            };
        }
    }

    private void ApplyPriceLocks()
    {
        txtCusto.Enabled = IsEditing && chkCalcAutomCusto.Checked;
        txtVlIPI.Enabled = IsEditing && chkCalcAutomIPI.Checked;
        txtOutros.Enabled = IsEditing && chkCalcAutomOutros.Checked;
        txtMarkup.Enabled = IsEditing && chkCalcAutomMarkup.Checked;
        txtPreco.Enabled = IsEditing && chkCalcAutomPreco.Checked;
    }

    private void Recalculate()
    {
        if (!IsEditing || _loading)
        {
            return;
        }

        var result = ProductRules.Price(new PriceInput(
            ProductRules.Number(txtCusto.Text), ProductRules.Number(txtIPIAliquota.Text),
            ProductRules.Number(txtVlIPI.Text), ProductRules.Number(txtOutros.Text),
            ProductRules.Number(txtMarkup.Text), ProductRules.Number(txtPreco.Text),
            chkCalcAutomIPI.Checked, chkCalcAutomPreco.Checked));
        if (!chkCalcAutomIPI.Checked)
        {
            txtVlIPI.Text = MoneyText.Format(result.IpiValue);
        }

        if (!chkCalcAutomPreco.Checked)
        {
            txtPreco.Text = MoneyText.Format(result.Price);
        }
    }

    // ---- NCM, reference, kit, files ----

    private void ShowNcm()
    {
        var code = txtNCM.Text.Trim();
        var found = code == "" ? null : _products.FindNcm(code);
        lblDescrNCM.Text = code == "" ? ""
            : found is { } ncm ? $"{ncm.Description} - IPI: {(ncm.Ipi == "" ? "0" : ncm.Ipi)}%"
                + (ncm.Cest == "" ? "" : $" - CEST: {ncm.Cest}")
            : UnknownNcm;
        lblDescrNCM.ForeColor = lblDescrNCM.Text == UnknownNcm ? Color.Red : Color.Blue;
    }

    private void SearchNcm(Services services)
    {
        var table = services.Table(new TableDefinition("tributacaoncm", ["Descricao", "NCM", "IPI", "CEST"]));
        using var search = new SearchForm(table.Search);
        if (search.ShowDialog(this) == DialogResult.OK && table.FindById(search.SelectedId) is { } ncm)
        {
            txtNCM.Text = ncm.Get("NCM").Trim();
        }
    }

    private void GenerateReference()
    {
        var group = int.TryParse(Identifier(cboGrupo.Value()), out var g) ? g : 0;
        var subgroup = int.TryParse(Identifier(cboSubGrupo.Value()), out var s) ? s : 0;
        txtReferencia.Text = ProductRules.Reference(txtDescricao.Text, group, subgroup, _products.Millimetres);
    }

    private void SetUpGrids()
    {
        static void Columns(DataGridView grid, params (string Title, int Width)[] columns)
        {
            Configure(grid);
            foreach (var (title, width) in columns)
            {
                grid.Columns[grid.Columns.Add(title, title)].Width = width;
            }
        }

        foreach (var grid in new[] { msfgUltEntradas, msfgUltSaidas })
        {
            Columns(grid, ("NFe", 60), ("Emissão", 80), ("Fornecedor", 220), ("Valor Unitario", 80), ("Quantidade", 90));
        }

        Columns(msfgDocAnexo, ("Id", 50), ("Descrição", 250), ("Arquivo", 150));
        Columns(msfgKit, ("Id", 50), ("Produto", 60), ("Descrição", 300), ("Qtd", 60));
        msfgDocAnexo.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                OpenFile(msfgDocAnexo.Rows[e.RowIndex].Tag as string ?? "");
            }
        };
    }

    /// <summary>Opens an attached document. The name comes from the database, so programs are refused.</summary>
    private void OpenFile(string name)
    {
        var file = Path.GetFileName(name).ToLowerInvariant();
        string[] documents = [".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".doc", ".docx", ".xls", ".xlsx", ".txt", ".dwg", ".dxf"];
        var path = Path.Combine(_settings.FileFolder, "EstoqueProdutos", file);
        if (!documents.Contains(Path.GetExtension(file)) || !File.Exists(path))
        {
            Messages.Info($"Não foi possível abrir o arquivo.\n\n{path}");
            return;
        }

        try
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Win32Exception e)
        {
            Messages.Error(e.Message);
        }
    }

    private void ClearKitEntry()
    {
        txtKitId.Text = "";
        txtKitQtd.Text = "";
        lblKitDescr.Text = "";
    }

    private void SetUpKit()
    {
        // VB6 labels the quantity box "Descrição".
        Label25.Text = "Quantidade:";
        btKitAdd.Text = "+";
        btKitDel.Text = "-";
        btPesqKitItem.Text = "...";
        btPesqKitItem.Click += (_, _) =>
        {
            using var search = new SearchForm(Search);
            if (search.ShowDialog(this) == DialogResult.OK)
            {
                txtKitId.Text = search.SelectedId.ToString();
                lblKitDescr.Text = _products.Description(search.SelectedId);
            }
        };
        msfgKit.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                txtKitId.Text = msfgKit.Rows[e.RowIndex].Cells[1].Value?.ToString();
                lblKitDescr.Text = msfgKit.Rows[e.RowIndex].Cells[2].Value?.ToString();
                txtKitQtd.Text = msfgKit.Rows[e.RowIndex].Cells[3].Value?.ToString();
            }
        };
        btKitAdd.Click += (_, _) => AddKitItem();
        btKitDel.Click += (_, _) =>
        {
            if (msfgKit.CurrentRow is { } row)
            {
                msfgKit.Rows.Remove(row);
                ClearKitEntry();
            }
        };
    }

    private void AddKitItem()
    {
        if (!int.TryParse(txtKitId.Text, out var item) || !int.TryParse(txtKitQtd.Text, out var quantity) || quantity <= 0)
        {
            Messages.Info("Não pode haver campos em branco. Por favor verifique!");
            return;
        }

        var description = _products.Description(item);
        if (description == "")
        {
            Messages.Info("Produto não encontrado.");
            return;
        }

        if (item == CurrentId)
        {
            Messages.Info("O item não pode ser incluso nele mesmo!");
            return;
        }

        if (_products.IsKit(item))
        {
            Messages.Info("Este item não pode ser incluso pois já se trata de um KIT!");
            return;
        }

        var row = msfgKit.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => Equals(r.Cells[1].Value, item));
        if (row is null)
        {
            msfgKit.Rows.Add(0, item, description, quantity);
        }
        else
        {
            row.Cells[3].Value = quantity;
        }

        ClearKitEntry();
    }
}
