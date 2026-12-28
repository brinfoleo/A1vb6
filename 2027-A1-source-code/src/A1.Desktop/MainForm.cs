using A1.Desktop.Carriers;
using A1.Desktop.Common;
using A1.Desktop.Customers;
using A1.Desktop.Products;
using A1.Desktop.Registers;
using A1.Desktop.Suppliers;

namespace A1.Desktop;

/// <summary>
/// The main window, with the menu of the VB6 MDIFormA1. Screens not migrated yet are listed but
/// disabled, so that users can see what still has to be done in the old application.
/// </summary>
internal sealed class MainForm : Form
{
    private ToolStrip _toolbar = null!;
    private readonly System.Windows.Forms.Timer _heartbeat = new() { Interval = 30_000 };
    private readonly Services _services;

    public MainForm(Services services)
    {
        _services = services;
        Text = "A1 - Aplicativo de Gestão Empresarial";
        IsMdiContainer = true;
        WindowState = FormWindowState.Maximized;
        Font = new Font("Microsoft Sans Serif", 8.25F);

        // Kept apart so that the toolbar opens the same windows as the menu.
        var preSale = Screen("Emissão", s => new A1.Desktop.Sales.PreSaleForm(s));
        var salesDesk = Screen("Gerenciador de Pré-Venda", s => new A1.Desktop.Sales.SalesManagerForm(s, preSale.PerformClick));
        var issue = Screen("Emitir NF-e", s => new A1.Desktop.Invoicing.NfeIssueForm(s));
        var invoices = Screen("Gerenciador de NF-e", s => new A1.Desktop.Invoicing.NfeListForm(s));
        var correction = Screen("Carta de Correção", s => new A1.Desktop.Invoicing.CorrectionForm(s));
        var cancellation = Screen("Cancelar NF-e", s => new A1.Desktop.Invoicing.CancellationForm(s));
        var finance = Screen("Gerenciador Financeiro", s => new A1.Desktop.Finance.TitleListForm(s));
        var title = Screen("Contas a Pagar/Receber", s => new A1.Desktop.Finance.TitleForm(s));
        var batch = Screen("Baixa automática de títulos", s => new A1.Desktop.Finance.BatchSettleForm(s));

        var menu = new MenuStrip();
        menu.Items.AddRange(
        [
            SubMenu("&Empresa", Screen("Cadastro", s => new A1.Desktop.Admin.CompanyForm(s)), Pending("Exportar Dados")),
            SubMenu("&Clientes", Screen("Cadastro", s => new CustomerForm(s)), Screen("Listagem", A1.Desktop.Reports.ListingReports.Customers)),
            SubMenu("&Fornecedores", Screen("Cadastro", s => new SupplierForm(s))),
            SubMenu("&Transportadoras", Screen("Cadastro", s => new CarrierForm(s))),
            SubMenu("F&inanceiro",
                SubMenu("Cadastro",
                    title, Screen("Contas a Pagar/Receber Fixas", s => new A1.Desktop.Admin.RecurringForm(s)), new ToolStripSeparator(),
                    Screen("Condições de Pagamento", s => new PaymentTermsForm(s)),
                    Screen("Tipo de Documento", s => new DocumentTypeForm(s)),
                    Screen("Banco", s => new BankForm(s)),
                    Screen("Conta", s => new BankAccountForm(s)),
                    Screen("Plano de Contas", s => new ChartOfAccountsForm(s)),
                    Screen("Centro de Custos", s => new CostCentreForm(s))),
                finance, batch,
                SubMenu("Livro Caixa",
                    Screen("Lançamento de Conta", s => new A1.Desktop.Finance.AccountEntryForm(s)),
                    Screen("Extrato de Conta", s => new A1.Desktop.Finance.AccountStatementForm(s))),
                Screen("DRE", s => new A1.Desktop.Reports.ReportForm(
                    "DRE - Demonstrativo por Plano de Contas", s.Permissions.For("formFinanceiroContasPRGerenciador"), true, false, (from, to, _) => s.Reports.IncomeStatement(from, to)))),
            SubMenu("Est&oque",
                SubMenu("Cadastro",
                    Screen("Depósito", s => new WarehouseForm(s)), Screen("Produto", s => new ProductForm(s)), new ToolStripSeparator(),
                    Screen("Grupo de Produtos", s => new ProductGroupForm(s)),
                    Screen("Subgrupo", s => new ProductSubgroupForm(s)),
                    Screen("Fabricante", s => new ManufacturerForm(s)),
                    Screen("Movimento", s => new MovementTypeForm(s)),
                    Screen("Unidades de Medidas", s => new UnitOfMeasureForm(s))),
                Screen("Gerenciador de Estoque", s => new A1.Desktop.Stock.StockManagerForm(s)), Screen("Manutenção", s => new A1.Desktop.Stock.StockMovementForm(s)),
                Screen("Kardex", s => new A1.Desktop.Stock.KardexForm(s)), Screen("Relatório", A1.Desktop.Reports.AnalysisForm.Stock),
                SubMenu("Ordem de Compras", Pending("Pedido de Compra"), Pending("Relatório"))),
            SubMenu("Fat&uramento",
                SubMenu("Contrato", Pending("Gerenciador de Contratos")),
                SubMenu("Pré Venda", preSale, salesDesk,
                    Pending("Gerar Pré-venda em Lote"), Screen("Relatório", A1.Desktop.Reports.ListingReports.PreSales)),
                SubMenu("Nota Fiscal",
                    invoices, correction, cancellation,
                    Screen("Inutilizar Número NF", s => new A1.Desktop.Invoicing.DisableNumbersForm(s)), new ToolStripSeparator(),
                    SubMenu("Entrada", Screen("Cadastro de Nota Fiscal", s => new A1.Desktop.Invoicing.EntryForm(s))),
                    SubMenu("Saída", issue, Screen("Consultar NFe", s => new A1.Desktop.Invoicing.NfeQueryForm(s))),
                    SubMenu("Relatório",
                        Screen("Análise de Faturas/NF-e", A1.Desktop.Reports.AnalysisForm.Invoicing),
                        Screen("Notas Fiscais", s => new A1.Desktop.Reports.ReportForm(
                            "Notas Fiscais - Relatório", s.Permissions.For("formFaturamentoNFeGerenciador"), true, true, s.Reports.Invoices))),
                    Screen("Tipo de Nota Fiscal", s => new A1.Desktop.Admin.InvoiceTypeForm(s)))),
            SubMenu("&Departamento Pessoal",
                Screen("Funcionários", s => new EmployeeForm(s)), Screen("Cargos e Funções", s => new JobTitleForm(s)),
                SubMenu("Folha de Pagamento", Screen("Folha de Pagamento", s => new A1.Desktop.Payroll.PayrollForm(s)),
                    Screen("Ajustar/Calcular Comissão", s => new A1.Desktop.Payroll.CommissionForm(s))),
                Screen("Folha de Ponto", s => new A1.Desktop.Payroll.TimesheetForm(s))),
            SubMenu("T&ributos",
                Screen("Gerenciador de Tributos", s => new A1.Desktop.Taxes.TaxManagerForm(s)),
                SubMenu("Cadastro",
                    Screen("Código País", s => new CountryForm(s)),
                    Screen("Código UF e ICMS", s => new StateTaxForm(s)),
                    Screen("Código do Município", s => new CityForm(s)),
                    Screen("CST - Código de Situação Fiscal", s => new CstForm(s)),
                    Screen("NCM - Nomenclatura Comum no Mercosul", s => new NcmForm(s)),
                    Screen("CFOPs", s => new CfopForm(s)))),
            SubMenu("&Sistema",
                Screen("Configurações", s => new A1.Desktop.Admin.SettingsForm(s)), Screen("Usuários Conectados", s => new A1.Desktop.Admin.ConnectedUsersForm(s)), Pending("Importar e Exportar Dados"),
                Screen("Backup", s => new A1.Desktop.Admin.BackupForm(s.Backup, s.Permissions.For("formBackup"))), Screen("Usuário / Grupo de Usuários", s => new A1.Desktop.Admin.UserManagerForm(s))),
        ]);
        MainMenuStrip = menu;

        // The three toolbars of the VB6 window, in its order. The last docked control goes on top.
        var toolbar = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden, ImageScalingSize = new Size(32, 32) };
        toolbar.Items.AddRange(
        [
            Shortcut("presale", "Pré-Venda", preSale.PerformClick),
            Shortcut("sales", "Gerenciador de Vendas", salesDesk.PerformClick),
            new ToolStripSeparator(),
            Shortcut("nfelist", "Gerenciador de NFe", invoices.PerformClick),
            Shortcut("nfeissue", "Emissão de NFe", issue.PerformClick),
            Shortcut("nfecorrection", "Carta correção", correction.PerformClick),
            Shortcut("nfecancel", "Cancelar NFe", cancellation.PerformClick),
            new ToolStripSeparator(),
            Shortcut("financemanager", "Gerenciador Financeiro", finance.PerformClick),
            Shortcut("titles", "Contas Pagar / Receber", title.PerformClick),
            Shortcut("batchsettle", "Baixa Automatica", batch.PerformClick),
        ]);
        _toolbar = toolbar;
        Controls.Add(toolbar);
        Controls.Add(menu);
    }

    private static ToolStripButton Shortcut(string icon, string tooltip, Action action)
    {
        using var stream = typeof(MainForm).Assembly.GetManifestResourceStream($"main-{icon}.ico")!;
        using var image = new Icon(stream, 32, 32);
        return new ToolStripButton(tooltip, image.ToBitmap(), (_, _) => action())
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
            Padding = new Padding(3),
        };
    }

    private static ToolStripMenuItem SubMenu(string title, params ToolStripItem[] items)
    {
        var menu = new ToolStripMenuItem(title);
        menu.DropDownItems.AddRange(items);
        return menu;
    }

    // The VB6 window has three toolbars; a user may have some of them turned off ("Usu_Menus").
    private void ShowToolbars(string menus)
    {
        var band = 0;
        var any = false;
        foreach (ToolStripItem item in _toolbar.Items)
        {
            var visible = band >= menus.Length || menus[band] != '0';
            if (item is ToolStripSeparator)
            {
                item.Visible = any;
                band++;
            }
            else
            {
                item.Visible = visible;
                any |= visible;
            }
        }
    }

    // What the VB6 window does on opening and then every half minute.
    private void StartStation()
    {
        Guard("ler as barras do usuário", () => ShowToolbars(_services.Station.Toolbars()));
        var today = DateOnly.FromDateTime(DateTime.Today);
        Guard("conferir a data do computador", () =>
        {
            if (_services.Station.DateBeforeLastUse(today) is { } last)
            {
                Messages.Info($"A data do seu equipamento pode estar errada (o último uso foi em {last:dd/MM/yyyy}). Favor verificar antes de continuar!");
            }
        });
        Guard("conferir o certificado digital", () =>
        {
            if (_services.Station.CertificateExpiry() is { } expiry && expiry.DayNumber - today.DayNumber is var days and <= 10)
            {
                Messages.Info(days < 0 ? $"Seu certificado digital expirou em {expiry:dd/MM/yyyy}!" : $"Seu certificado digital expira em {days} dias!");
            }
        });

        var station = Environment.MachineName;
        var address = LocalAddress();
        Heartbeat(station, address);
        _heartbeat.Tick += (_, _) => Heartbeat(station, address);
        _heartbeat.Start();
        FormClosed += (_, _) =>
        {
            _heartbeat.Stop();
            try
            {
                _services.Station.Disconnect(address);
            }
            catch (Exception problem)
            {
                Log.Error("Disconnect", problem);
            }
        };
    }

    // Runs on a timer, so a lost connection is logged rather than shown every half minute.
    private void Heartbeat(string station, string address)
    {
        try
        {
            if (_services.Station.UnderMaintenance())
            {
                _heartbeat.Stop();
                Messages.Info("Sistema temporariamente indisponível para manutenção! O programa será fechado; tente novamente em alguns minutos.");
                Close();
                return;
            }

            _services.Station.KeepConnected(station, address);
        }
        catch (Exception problem)
        {
            Log.Error("Heartbeat", problem);
        }
    }

    private static string LocalAddress() => System.Net.Dns.GetHostAddresses(Environment.MachineName)
        .FirstOrDefault(a => a.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork)?.ToString() ?? "127.0.0.1";

    private static void Guard(string task, Action action)
    {
        try
        {
            action();
        }
        catch (Exception problem)
        {
            Log.Error(task, problem);
        }
    }

    // As VB6 does at sign-in: creates this month's recurring payables and receivables that are missing.
    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        StartStation();
        try
        {
            _services.Recurring.Generate(DateOnly.FromDateTime(DateTime.Today));
        }
        catch (Exception problem)
        {
            Messages.Error("Não foi possível gerar as contas fixas do mês: " + problem.Message);
        }
    }

    private static ToolStripMenuItem Pending(string title) => new(title) { Enabled = false };

    /// <summary>A menu entry that opens one instance of a screen, or brings it to the front.</summary>
    private ToolStripMenuItem Screen(string title, Func<Services, Form> create)
    {
        // Held per entry, not per title: several entries are called "Cadastro".
        Form? screen = null;
        return new ToolStripMenuItem(title, null, (_, _) =>
        {
            if (screen is null || screen.IsDisposed)
            {
                screen = create(_services);
                screen.MdiParent = this;
                screen.Show();
            }

            screen.Activate();
        });
    }
}
