using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Core.Payroll;
using A1.Core.Stock;
using A1.Desktop.Common;
using A1.Desktop.Invoicing;

namespace A1.Desktop.Payroll;

/// <summary>
/// Commission of the sellers, and its posting to the payroll, laid out as the VB6 formRHFuncionarioComissao: the
/// sellers with their totals above, and the invoice items of the seller clicked below.
/// </summary>
internal sealed class CommissionForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private readonly IPayrollRepository _payroll;
    private readonly Core.Common.Permissions _permissions;
    private readonly Services _services;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private readonly RadioButton _byNumber = new() { Text = "Num. Nota:", Location = new Point(8, 28), AutoSize = true };
    private readonly RadioButton _byDate = new() { Text = "Data Emissão:", Location = new Point(210, 30), AutoSize = true };
    private readonly TextBox _first = Number(new Point(100, 16));
    private readonly TextBox _last = Number(new Point(100, 38));
    private readonly DateTimePicker _from = Date(new Point(316, 16));
    private readonly DateTimePicker _to = Date(new Point(316, 40));
    private readonly CheckBox _fiscal = new() { Text = "Mov. Fisco", Location = new Point(12, 16), AutoSize = true, Checked = true };
    private readonly CheckBox _financial = new() { Text = "Mov. Financeiro", Location = new Point(12, 34), AutoSize = true, Checked = true };
    private readonly ListView _sellers = new()
    {
        View = View.Details, CheckBoxes = true, FullRowSelect = true, GridLines = true, MultiSelect = false,
        HideSelection = false, Bounds = new Rectangle(8, 18, 763, 176),
        Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
    };
    private readonly DataGridView _items = Grids.Create(
        new Point(8, 316), new Size(779, 249),
        ("ID", 40), ("NFe", 50), ("Nota Fiscal", 70), ("Emissão", 70), ("Destinatario", 190), ("Produto", 250),
        ("Valor do Item", 80), ("Comissão", 60), ("Valor da Comissão", 100));
    private IReadOnlyList<Seller> _found = [];

    public CommissionForm(Services services)
        : this(services.Payroll, services.Permissions.For("formRHFuncionarioComissao"), services)
    {
    }

    private CommissionForm(IPayrollRepository payroll, Core.Common.Permissions permissions, Services services)
    {
        (_payroll, _permissions, _services) = (payroll, permissions, services);
        Text = "RH - Comissão";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(795, 573);
        WindowState = FormWindowState.Maximized;

        Button("commission-refresh", "Atualizar", Reload);
        Button("commission-generate", "Gerar Comissão", Generate);
        Button("commission-print", "Imprimir Relatorio", PrintReport);
        _toolbar.Items.Add(new ToolStripSeparator());
        Button("commission-danfe", "Imprimir DANFe", PrintDanfe);
        _toolbar.Items.Add(new ToolStripSeparator());
        Button("commission-seller", "Trocar Comissionado", ChangeSeller);

        var listing = Box("Listagem por:", new Rectangle(4, 32, 417, 66));
        listing.Controls.AddRange([_byNumber, _first, _last, _byDate, _from, _to]);
        var kind = Box("Tipo de Notas Fiscais", new Rectangle(428, 36, 189, 58));
        kind.Controls.AddRange([_fiscal, _financial]);
        var sellers = Box("Vendedores", new Rectangle(4, 104, 779, 204));
        sellers.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
        sellers.Controls.Add(_sellers);
        foreach (var title in new[]
            { "Codigo", "Nome", "Salario", "Total Vendido", "Valor da Comissão", "Num. Documento", "Nota(s) Fiscal(is)" })
        {
            _sellers.Columns.Add(title, title == "Nome" ? 180 : 100);
        }

        _items.BackgroundColor = SystemColors.ControlDark;
        _items.AllowUserToResizeRows = false;
        foreach (var column in new[] { 6, 7, 8 })
        {
            _items.Columns[column].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        }

        foreach (DataGridViewColumn column in _items.Columns)
        {
            // The rows are shaded and grouped by invoice, which another order would break.
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
            column.ToolTipText = "Duplo click para mudar a comissão...";
        }

        Controls.AddRange([listing, kind, sellers, _items, _toolbar]);

        _byDate.Checked = true;
        EnableFilters();
        _byDate.CheckedChanged += (_, _) => EnableFilters();
        foreach (var box in new[] { _first, _last })
        {
            box.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
            box.TextChanged += (_, _) => Forget();
        }

        // The totals belong to the filter they were read with: changing it discards them.
        _byDate.CheckedChanged += (_, _) => Forget();
        _from.ValueChanged += (_, _) => Forget();
        _to.ValueChanged += (_, _) => Forget();
        _fiscal.CheckedChanged += (_, _) => Forget();
        _financial.CheckedChanged += (_, _) => Forget();
        _sellers.ItemSelectionChanged += (_, e) =>
        {
            if (e.IsSelected)
            {
                ShowItems((Seller)e.Item!.Tag!);
            }
        };
        _items.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                Guard(ChangeCommission);
            }
        };
        Shown += (_, _) =>
        {
            if (!_permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
            }
        };
    }

    private static GroupBox Box(string title, Rectangle bounds)
    {
        var box = new GroupBox { Text = title, Bounds = bounds, Font = new Font("Microsoft Sans Serif", 8.25F, FontStyle.Bold) };
        // Only the caption is bold, as in VB6: the controls inside keep the normal type.
        box.ControlAdded += (_, e) => e.Control!.Font = new Font("Microsoft Sans Serif", 8.25F);
        return box;
    }

    private static TextBox Number(Point location) => new()
    {
        Location = location, Width = 89, MaxLength = 9, Text = "0",
    };

    private static DateTimePicker Date(Point location) => new()
    {
        Location = location, Width = 89, Format = DateTimePickerFormat.Short,
    };

    private static string Money(decimal amount) => "R$ " + amount.ToString("#,##0.00", Brazil);

    private void Button(string icon, string tooltip, Action action)
    {
        using var stream = typeof(CommissionForm).Assembly.GetManifestResourceStream($"{icon}.ico")!;
        using var image = new Icon(stream, 16, 16);
        _toolbar.Items.Add(new ToolStripButton(tooltip, image.ToBitmap(), (_, _) => Guard(action))
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        });
    }

    private void Guard(Action action)
    {
        try
        {
            action();
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
        catch (Exception problem)
        {
            Messages.Error(problem.Message);
        }
    }

    private static void Require(bool allowed)
    {
        if (!allowed)
        {
            throw new IssueException("Acesso NEGADO!");
        }
    }

    private void EnableFilters()
    {
        _first.Enabled = _last.Enabled = _byNumber.Checked;
        _from.Enabled = _to.Enabled = _byDate.Checked;
    }

    private void Forget()
    {
        _found = [];
        _sellers.Items.Clear();
        _items.Rows.Clear();
    }

    private CommissionFilter Filter(int employeeId) => new(
        employeeId,
        _byNumber.Checked ? int.TryParse(_first.Text, out var first) ? first : 0 : null,
        _byNumber.Checked ? int.TryParse(_last.Text, out var last) ? last : 0 : null,
        DateOnly.FromDateTime(_from.Value), DateOnly.FromDateTime(_to.Value), _fiscal.Checked, _financial.Checked);

    private void Reload()
    {
        Forget();
        UseWaitCursor = true;
        try
        {
            _found =
            [
                .. _payroll.Sellers().Select(e => new Seller(e, _payroll.Commission(Filter(e.Id)))),
            ];
        }
        finally
        {
            UseWaitCursor = false;
        }

        var stamp = DateTime.Now.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture);
        foreach (var seller in _found)
        {
            var (employee, invoices) = seller;
            _sellers.Items.Add(new ListViewItem(
            [
                employee.Id.ToString("0000", CultureInfo.InvariantCulture), employee.Name, Money(employee.Salary),
                Money(invoices.Sum(i => i.Products)), Money(seller.Total),
                stamp + employee.Id.ToString("0000", CultureInfo.InvariantCulture), seller.Notes,
            ])
            {
                Tag = seller,
            });
        }
    }

    private void ShowItems(Seller seller)
    {
        _items.Rows.Clear();
        var grey = true;
        foreach (var invoice in seller.Invoices)
        {
            foreach (var item in invoice.Items)
            {
                var row = _items.Rows[_items.Rows.Add(
                    item.Id, invoice.AccessKey, invoice.Number, invoice.Date, invoice.Customer, item.Description,
                    item.Value.ToString("0.00", Brazil), item.Rate.ToString("0.000", Brazil), Money(item.Commission))];
                row.DefaultCellStyle.BackColor = grey ? Color.Silver : Color.White;
                row.Tag = (seller.Employee.Id, invoice, item);
            }

            grey = !grey;
        }
    }

    /// <summary>Reads everything again, keeping the sellers ticked and the one being looked at.</summary>
    private void ReloadKeeping(int employeeId)
    {
        var ticked = Ticked().Select(s => s.Employee.Id).ToHashSet();
        Reload();
        foreach (ListViewItem line in _sellers.Items)
        {
            var id = ((Seller)line.Tag!).Employee.Id;
            line.Checked = ticked.Contains(id);
            line.Selected = id == employeeId;
        }
    }

    private List<Seller> Ticked() => [.. _sellers.CheckedItems.Cast<ListViewItem>().Select(i => (Seller)i.Tag!)];

    private (int EmployeeId, CommissionInvoice Invoice, CommissionItem Item) SelectedItem() =>
        _items.CurrentRow?.Tag is ValueTuple<int, CommissionInvoice, CommissionItem> found
            ? found
            : throw new IssueException("Selecione uma Nota Fiscal.");

    // As VB6, a double click on an item changes its percentage, stored on the invoice item.
    private void ChangeCommission()
    {
        Require(_permissions.Edit);
        var (employeeId, _, item) = SelectedItem();
        if (Prompts.Text(this, "Informe o novo percentual de comissão.", item.Rate.ToString("0.000", Brazil))
            is not { } typed || typed.Trim() == "")
        {
            return;
        }

        if (!MoneyText.TryParse(typed.Trim(), out var rate) || rate < 0 || rate > 100)
        {
            throw new IssueException("Percentual inválido.");
        }

        _payroll.ChangeCommission(item.Id, rate, CommissionRules.ItemValue(item.Value, rate));
        ReloadKeeping(employeeId);
    }

    private void Generate()
    {
        Require(_permissions.Create);
        var ticked = Ticked();
        if (ticked.Count == 0)
        {
            throw new IssueException("Marque pelo menos um vendedor.");
        }

        if (!Messages.Confirm("Deseja gerar comissão no contas a pagar agora?"))
        {
            return;
        }

        var current = DateTime.Today.ToString("MM/yyyy", CultureInfo.InvariantCulture);
        if (Prompts.Text(this, "Informe o Mês/Ano (MM/AAAA) referente às comissões.", current) is not { } month)
        {
            return;
        }

        if (!DateOnly.TryParseExact("01/" + month.Trim(), "dd/MM/yyyy", out _))
        {
            throw new IssueException("Favor informar MM/AAAA.");
        }

        var posted = 0;
        foreach (var seller in ticked)
        {
            if (seller.Total <= 0)
            {
                Messages.Info(
                    $"Valor da comissão do funcionário {seller.Employee.Name} não pode ser igual a zero (R$ 0,00).");
                continue;
            }

            _payroll.Save(
                seller.Employee.Id, month.Trim(),
                new PayrollLine(0, $"Comissão Ref.: {seller.Notes}", seller.Total, true),
                DateTime.Now.ToString("yyMMddHHmmss", CultureInfo.InvariantCulture));
            posted++;
        }

        if (posted > 0)
        {
            Messages.Info("Comissão gerada com sucesso!");
        }
    }

    // As VB6, one report for each seller ticked.
    private void PrintReport()
    {
        Require(_permissions.Print);
        var ticked = Ticked();
        if (ticked.Count == 0)
        {
            throw new IssueException("Marque pelo menos um vendedor.");
        }

        var period = _byNumber.Checked
            ? $"De: {_first.Text}   Até: {_last.Text}"
            : $"De: {_from.Value:dd/MM/yyyy}   Até: {_to.Value:dd/MM/yyyy}";
        foreach (var seller in ticked)
        {
            if (seller.Invoices.Count == 0)
            {
                Messages.Info($"Nenhuma NOTA FISCAL de {seller.Employee.Name} no intervalo selecionado.");
                continue;
            }

            var rows = seller.Invoices.Select(i => new[]
            {
                i.Number, i.Date, i.Customer, Money(i.Products),
                (i.Items.Count == 0 ? 0 : i.Items.Average(x => x.Rate)).ToString("0.000", Brazil), Money(i.Commission),
            }).ToList();
            Grids.Print(
                this,
                [("NF", 70), ("Emissão", 75), ("Destinatário", 280), ("Produtos", 100), ("%", 50), ("Comissão", 90)],
                rows, $"Comissão - {seller.Employee.Name}",
                [
                    period,
                    $"Total dos produtos: {Money(seller.Invoices.Sum(i => i.Products))}    " +
                        $"Total da comissão: {Money(seller.Total)}",
                ]);
        }
    }

    private void PrintDanfe()
    {
        Require(_permissions.Print);
        InvoiceActions.PrintDanfe(this, _services, SelectedItem().Invoice.AccessKey);
    }

    private void ChangeSeller()
    {
        Require(_permissions.Edit);
        var (employeeId, invoice, _) = SelectedItem();
        if (InvoiceActions.ChangeSeller(this, _services, invoice.AccessKey, invoice.Number))
        {
            ReloadKeeping(employeeId);
        }
    }

    private sealed record Seller(Employee Employee, IReadOnlyList<CommissionInvoice> Invoices)
    {
        public decimal Total => Math.Round(Invoices.Sum(i => i.Commission), 2, MidpointRounding.AwayFromZero);

        public string Notes => string.Concat(Invoices.Select(i => i.Number + "/"));
    }
}
