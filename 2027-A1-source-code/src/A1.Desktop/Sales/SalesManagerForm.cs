using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Core.Sales;
using A1.Core.Users;
using A1.Desktop.Common;
using A1.Desktop.Invoicing;

namespace A1.Desktop.Sales;

/// <summary>
/// The VB6 "Gerenciador de Clientes" (formComercialGerenciadorClientes), which the menu calls "Gerenciador de
/// Pré-Venda": the customers of a seller with their quotations, overdue titles, contacts, invoices and products.
/// </summary>
internal sealed class SalesManagerForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private readonly Services _services;
    private readonly Permissions _permissions;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private readonly ComboBox _seller = Grids.Combo(new Point(84, 34), 480);
    private readonly GroupBox _filter = new() { Text = "Filtrar por:", Bounds = new Rectangle(580, 26, 381, 37) };
    private readonly RadioButton _byCustomer = new() { Text = "Cliente", Location = new Point(8, 14), AutoSize = true };
    private readonly RadioButton _byInvoice = new() { Text = "Nota Fiscal", Location = new Point(116, 14), AutoSize = true };
    private readonly RadioButton _byProduct = new() { Text = "Produto Faturado", Location = new Point(236, 14), AutoSize = true };
    private readonly Panel _customerView = new();
    private readonly Panel _invoiceView = new();
    private readonly Panel _productView = new();

    private readonly TextBox _customerName = new() { Location = new Point(52, 16), Width = 445 };
    private readonly DataGridView _customers = Table(
        ("ID", 45), ("Cliente", 250), ("Documento", 110), ("Telefone", 100), ("Ultimo Contato", 95),
        ("Ultima Compra", 95), ("Titulos Vencidos", 95), ("Titulos a vencer", 90));
    private readonly ComboBox _year = new() { Location = new Point(120, -2), Width = 65, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly DataGridView _preSales = Table(("PV", 55), ("Emissão PV", 80), ("Valor", 80), ("Validade", 55), ("NFe", 360));
    private readonly DataGridView _titles = Table(
        ("ID", 45), ("Titulo", 90), ("Valor", 80), ("Vencimento", 80), ("Atraso", 50), ("Valor Atualizado", 100));
    private readonly DataGridView _contacts = Table(("id", 45), ("Data", 140), ("Histórico", 700));
    private readonly TextBox _contact = new() { Width = 505, MaxLength = 5000 };
    private readonly Label _contactCaption = new() { Text = "Descrição:", AutoSize = true };
    private readonly Button _saveContact;
    private readonly Button _deleteContact;

    private readonly TextBox _invoiceName = new() { Location = new Point(52, 16), Width = 445 };
    private readonly DataGridView _invoices = Table(
        ("ID", 55), ("Cliente", 300), ("Emissão", 80), ("Número", 70), ("Chave de Acesso", 300), ("PV", 60));
    private readonly DataGridView _items = Table(
        ("ID", 45), ("Cod.Produto", 80), ("Descrição do Produto", 260), ("NCM", 70), ("CST", 40), ("CFOP", 45),
        ("Unid.", 40), ("Quant.", 60), ("Valor Unit.", 70), ("Valor Total", 75), ("BCICMS", 70), ("Valor ICMS", 70),
        ("Valor IPI", 65), ("ICMS(%)", 55), ("IPI(%)", 50));

    private readonly DataGridView _products = Table(
        ("Chave de Acesso", 290), ("Emissão", 80), ("Número", 70), ("Cliente", 250), ("Produto", 260));
    private readonly TextBox _productWords = new() { Width = 615 };

    private readonly GroupBox _customerBox = new() { Text = "Clientes" };
    private readonly GroupBox _preSaleBox = new() { Text = "Pré-Vendas do ano " };
    private readonly GroupBox _titleBox = new() { Text = "Titulos Vencidos" };
    private readonly GroupBox _contactBox = new() { Text = "Ultimos Contatos" };
    private readonly GroupBox _invoiceBox = new() { Text = "Notas Fiscais" };
    private readonly GroupBox _itemBox = new() { Text = "Descrição dos Produtos" };
    private readonly GroupBox _productBox = new() { Text = "Produto Faturado" };

    private int _customerId;
    private int _contactId;
    private int _preSaleId;
    private string _accessKey = "";

    /// <param name="newPreSale">Opens the pre-sale screen, as the "Incluir PV" button does.</param>
    public SalesManagerForm(Services services, Action newPreSale)
    {
        _services = services;
        _permissions = services.Permissions.For("formComercialGerenciadorClientes");
        Text = "Gerenciador de Clientes";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        StartPosition = FormStartPosition.Manual;
        ClientSize = new Size(985, 610);
        MinimumSize = new Size(1000, 560);

        Tool("sales-new", "Incluir PV", newPreSale);
        Tool("sales-view", "Visualizar PV", ShowPreSale);
        Tool("sales-danfe", "Imprimir DANFe", ShowDanfe);
        Tool("sales-overdue", "Titulos Vencidos", ShowOverdue);
        if (services.ShowTableMaintenance)
        {
            Tool("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }

        _saveContact = Grids.Button("&Incluir", 0, 0, SaveContact, 70);
        _deleteContact = Grids.Button("&Excluir", 0, 0, DeleteContact, 62);
        _saveContact.Height = _deleteContact.Height = 22;
        _year.Items.AddRange([.. Enumerable.Range(0, 51).Select(i => (object)(DateTime.Today.Year - i))]);
        _year.SelectedIndex = 0;

        _customerBox.Controls.AddRange([Grids.Caption("Nome:", 8, 19), _customerName, _customers]);
        _preSaleBox.Controls.AddRange([_year, _preSales]);
        _titleBox.Controls.Add(_titles);
        _contactBox.Controls.AddRange([_contacts, _contactCaption, _contact, _saveContact, _deleteContact]);
        _customerView.Controls.AddRange([_customerBox, _preSaleBox, _titleBox, _contactBox]);
        _invoiceBox.Controls.AddRange([Grids.Caption("Nome:", 8, 19), _invoiceName, _invoices]);
        _itemBox.Controls.Add(_items);
        _invoiceView.Controls.AddRange([_invoiceBox, _itemBox]);
        var prompt = Grids.Caption("Digite o material que deseja consultar:", 8, 0);
        prompt.Name = "prompt";
        _productBox.Controls.Add(_products);
        _productView.Controls.AddRange([_productBox, prompt, _productWords]);
        _filter.Controls.AddRange([_byCustomer, _byInvoice, _byProduct]);
        Controls.AddRange([Grids.Caption("Funcionario:", 8, 38), _seller, _filter, _customerView, _invoiceView, _productView, _toolbar]);

        SelectUser();
        _seller.SelectedIndexChanged += (_, _) => Refill();
        _byCustomer.CheckedChanged += (_, _) => ShowView();
        _byInvoice.CheckedChanged += (_, _) => ShowView();
        _byProduct.CheckedChanged += (_, _) => ShowView();
        _customerName.TextChanged += (_, _) => Guard(ListCustomers);
        _invoiceName.TextChanged += (_, _) => Guard(ListInvoices);
        _year.SelectedIndexChanged += (_, _) => Guard(ListPreSales);
        _productWords.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter && _productWords.Text.Trim() != "")
            {
                e.SuppressKeyPress = true;
                Guard(ListProducts);
            }
        };
        _customers.CellClick += (_, e) => Guard(() => PickCustomer(e.RowIndex));
        _preSales.CellClick += (_, e) => PickPreSale(e.RowIndex);
        _contacts.CellClick += (_, e) => PickContact(e.RowIndex);
        _invoices.CellClick += (_, e) => Guard(() => PickInvoice(e.RowIndex));
        _products.CellClick += (_, e) => Guard(() => PickProduct(e.RowIndex));

        _byCustomer.Checked = true;
        Arrange();
    }

    private int SellerId => Grids.Id(_seller);

    private static DataGridView Table(params (string Title, int Width)[] columns)
    {
        var grid = Grids.Create(Point.Empty, new Size(100, 100), columns);
        grid.Anchor = AnchorStyles.Top | AnchorStyles.Left;
        grid.BackgroundColor = SystemColors.Window;
        return grid;
    }

    private void Tool(string icon, string tooltip, Action action)
    {
        using var stream = typeof(SalesManagerForm).Assembly.GetManifestResourceStream($"{icon}.ico")!;
        using var image = new Icon(stream, 16, 16);
        _toolbar.Items.Add(new ToolStripButton(tooltip, image.ToBitmap(), (_, _) => Guard(action))
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        });
    }

    private static void Guard(Action action)
    {
        try
        {
            action();
        }
        catch (Exception problem)
        {
            Messages.Error(problem.Message);
        }
    }

    // The seller starts as the employee of the signed-in user; only some users may choose another.
    private void SelectUser()
    {
        _seller.Items.AddRange([.. _services.SalesDesk.Sellers()]);
        var user = _services.PreSales.Seller();
        if (PreSaleRules.EmployeeCode(user.UserName) is { } code)
        {
            Grids.Select(_seller, code);
        }

        _seller.Enabled = user.IsSuperUser || _services.PreSales.Settings().SeeOtherReps;
    }

    private void ShowView()
    {
        _customerView.Visible = _byCustomer.Checked;
        _invoiceView.Visible = _byInvoice.Checked;
        _productView.Visible = _byProduct.Checked;
        Guard(Refill);
    }

    private void Refill()
    {
        _products.Rows.Clear();
        if (_byCustomer.Checked)
        {
            ListCustomers();
        }
        else if (_byInvoice.Checked)
        {
            ListInvoices();
        }
    }

    private static void Fill(DataGridView grid, IEnumerable<string[]> rows)
    {
        grid.Rows.Clear();
        foreach (var row in rows)
        {
            grid.Rows.Add(row);
        }

        grid.ClearSelection();
    }

    private static string Cell(DataGridView grid, int row, int column) =>
        Convert.ToString(grid.Rows[row].Cells[column].Value) ?? "";

    private static int Whole(string text) => int.TryParse(text, out var number) ? number : 0;

    private void ListCustomers()
    {
        (_customerId, _contactId, _preSaleId, _accessKey) = (0, 0, 0, "");
        _preSales.Rows.Clear();
        _titles.Rows.Clear();
        _contacts.Rows.Clear();
        _contact.Clear();
        Fill(_customers, SellerId == 0 ? [] : _services.SalesDesk.Customers(SellerId, _customerName.Text));
    }

    private void PickCustomer(int row)
    {
        if (row < 0)
        {
            return;
        }

        (_customerId, _contactId, _preSaleId, _accessKey) = (Whole(Cell(_customers, row, 0)), 0, 0, "");
        _contact.Clear();
        ListPreSales();
        var today = DateOnly.FromDateTime(DateTime.Today);
        Fill(_titles, _services.SalesDesk.OwedByCustomer(_customerId, today).Select(t => Line(t, today)));
        ListContacts();
    }

    // As the VB6 panel: the fine on the value, then daily interest on value and fine.
    private static string[] Line(OwedTitle title, DateOnly today)
    {
        var days = today.DayNumber - title.DueDate.DayNumber;
        var fine = Math.Round(Rate(title.FineRate) * title.Value / 100, 2);
        var interest = Math.Round(Rate(title.InterestRate) * days * (title.Value + fine) / 100, 2);
        return
        [
            title.Id.ToString(CultureInfo.InvariantCulture), title.Number, Money(title.Value), Day(title.DueDate),
            days.ToString(CultureInfo.InvariantCulture), Money(title.Value + fine + interest),
        ];
    }

    private static decimal Rate(string stored) => A1.Core.Stock.ProductRules.Number(stored);

    private static string Money(decimal value) => value.ToString("#,##0.00", Brazil);

    private static string Day(DateOnly date) => date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

    private void ListPreSales()
    {
        _preSaleId = 0;
        Fill(_preSales, _customerId == 0 ? [] : _services.SalesDesk.PreSales(_customerId, (int)_year.SelectedItem!));
    }

    private void PickPreSale(int row)
    {
        if (row < 0)
        {
            return;
        }

        _preSaleId = Whole(Cell(_preSales, row, 0));
        var invoice = Cell(_preSales, row, 4);
        var open = invoice.IndexOf('[');
        _accessKey = open < 0 ? "" : invoice[(open + 1)..].TrimEnd(']');
    }

    private void ListContacts() => Fill(_contacts, _services.SalesDesk.Contacts(_customerId));

    private void PickContact(int row)
    {
        if (row >= 0)
        {
            (_contactId, _contact.Text) = (Whole(Cell(_contacts, row, 0)), Cell(_contacts, row, 2));
        }
    }

    // With a line of the history picked, "Incluir" changes it, as in VB6.
    private void SaveContact() => Guard(() =>
    {
        if (_customerId == 0 || _contact.Text.Trim() == "")
        {
            Messages.Info("Selecione um cliente e digite a descrição do contato.");
            return;
        }

        _services.SalesDesk.SaveContact(_contactId, _customerId, _contact.Text);
        _contactId = 0;
        _contact.Clear();
        ListContacts();
    });

    private void DeleteContact() => Guard(() =>
    {
        if (_contactId == 0 || !Messages.Confirm($"Deseja realmente EXCLUIR este registro?\n\nDescrição: {_contact.Text}"))
        {
            return;
        }

        _services.SalesDesk.DeleteContact(_contactId);
        _contactId = 0;
        _contact.Clear();
        ListContacts();
    });

    private void ListInvoices()
    {
        (_preSaleId, _accessKey) = (0, "");
        _items.Rows.Clear();
        Fill(_invoices, SellerId == 0 ? [] : _services.SalesDesk.Invoices(SellerId, _invoiceName.Text));
    }

    private void PickInvoice(int row)
    {
        if (row < 0)
        {
            return;
        }

        (_accessKey, _preSaleId) = (Cell(_invoices, row, 4), Whole(Cell(_invoices, row, 5)));
        Fill(_items, _accessKey == "" ? [] : _services.SalesDesk.InvoiceItems(_accessKey));
    }

    private void ListProducts()
    {
        (_preSaleId, _accessKey) = (0, "");
        var rows = SellerId == 0 ? [] : _services.SalesDesk.InvoicedProducts(SellerId, _productWords.Text);
        Fill(_products, rows);
        _productBox.Text = $"Produto Faturado - [ {rows.Count:000000} Registro(s) encontrado(s)]";
    }

    private void PickProduct(int row)
    {
        if (row >= 0)
        {
            _accessKey = Cell(_products, row, 0);
            _preSaleId = _services.InvoiceEvents.Load(_accessKey) is { } context ? Whole(context.Invoice["ger_idPV"]) : 0;
        }
    }

    private void ShowPreSale()
    {
        if (_preSaleId == 0)
        {
            Messages.Info("Selecione uma pré-venda.");
            return;
        }

        var preSale = _services.PreSales.Find(_preSaleId)
            ?? throw new IssueException("Pré-venda não encontrada.");
        new PreSalePrinter(_services, preSale, true).Preview(this);
    }

    // As VB6 does here, the DANFE drawn from the stored invoice.
    private void ShowDanfe()
    {
        if (_accessKey == "")
        {
            Messages.Info("Selecione uma NF-e.");
            return;
        }

        var document = _services.Invoices.Load(_accessKey, needsCharges: false)
            ?? throw new IssueException("NF-e não encontrada.");
        var company = _services.Rows.Get("empresas", _services.CompanyId, shared: true);
        new DanfePrinter(document, company?.GetValueOrDefault("fLogotipo") ?? "").Preview(this);
    }

    private void ShowOverdue()
    {
        if (SellerId == 0)
        {
            Messages.Info("Selecione o funcionário.");
            return;
        }

        var today = DateOnly.FromDateTime(DateTime.Today);
        var titles = _services.SalesDesk.OwedToSeller(SellerId, today.AddDays(-1));
        if (titles.Count == 0)
        {
            Messages.Info("Nenhuma Duplicata em atraso!");
            return;
        }

        var total = 0M;
        var rows = new List<string[]>();
        foreach (var t in titles)
        {
            var late = TitleRules.Late(t.Value, t.DueDate, today, t.FineRate, t.InterestRate, t.Addition, t.Rebate, t.Deduction);
            total += late.Total;
            rows.Add([t.CustomerName, t.Number, Day(t.DueDate), Day(today), late.Days.ToString(CultureInfo.InvariantCulture), Money(late.Total)]);
        }

        Grids.Print(
            this, [("Nome", 280), ("Duplicata", 90), ("Vencimento", 85), ("Calc. para", 85), ("Dias", 45), ("Valor atualizado", 100)],
            rows, "Listagem de Titulos Vencidos", [$"Total: R$ {Money(total)}"]);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!_permissions.View)
        {
            Messages.Error("Acesso NEGADO!");
            Close();
        }
    }

    protected override void OnResize(EventArgs e)
    {
        base.OnResize(e);
        Arrange();
    }

    // The frames share the window in the proportions the VB6 form uses when resized.
    private void Arrange()
    {
        // Setting the size in the constructor raises this before the controls are built.
        if (_deleteContact is null || WindowState == FormWindowState.Minimized)
        {
            return;
        }

        var area = new Rectangle(8, 68, ClientSize.Width - 16, ClientSize.Height - 74);
        _customerView.Bounds = _invoiceView.Bounds = _productView.Bounds = area;
        var (width, row) = (area.Width, (area.Height - 12) / 3);

        static void Place(GroupBox box, Control inside, Rectangle bounds, int top, int bottom = 8)
        {
            box.Bounds = bounds;
            inside.Bounds = new Rectangle(8, top, bounds.Width - 16, bounds.Height - top - bottom);
        }

        Place(_customerBox, _customers, new Rectangle(0, 0, width, row), 42);
        Place(_preSaleBox, _preSales, new Rectangle(0, row + 6, width / 2 - 3, row), 22);
        Place(_titleBox, _titles, new Rectangle(width / 2 + 3, row + 6, width - width / 2 - 3, row), 22);
        Place(_contactBox, _contacts, new Rectangle(0, 2 * row + 12, width, area.Height - 2 * row - 12), 18, 34);
        var line = _contactBox.Height - 28;
        _contactCaption.Location = new Point(8, line + 4);
        _contact.Location = new Point(72, line);
        _saveContact.Location = new Point(_contact.Right + 6, line - 1);
        _deleteContact.Location = new Point(_saveContact.Right + 6, line - 1);

        var upper = area.Height / 2;
        Place(_invoiceBox, _invoices, new Rectangle(0, 0, width, upper), 42);
        Place(_itemBox, _items, new Rectangle(0, upper + 6, width, area.Height - upper - 6), 20);

        Place(_productBox, _products, new Rectangle(0, 0, width, area.Height - 52), 20);
        _productView.Controls["prompt"]!.Location = new Point(8, area.Height - 44);
        _productWords.Location = new Point(8, area.Height - 26);
    }
}
