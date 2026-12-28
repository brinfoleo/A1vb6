using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Sales;
using A1.Desktop.Common;

namespace A1.Desktop.Sales;

/// <summary>Quotations and orders, migrated from the VB6 formFaturamentoPV.</summary>
internal sealed partial class PreSaleForm : RecordForm
{
    private const string LegacyName = "formFaturamentoPV";
    private static readonly string[] Statuses = ["01 - Orçamento", "02 - Pedido"];

    private readonly Services _services;
    private readonly IPreSaleRepository _preSales;
    private readonly PreSaleSettings _settings;
    private readonly Permissions _permissions;
    private readonly int _opening;
    private readonly List<PreSaleItem> _items = [];
    private List<Instalment> _instalments = [];
    private int _customerId;
    private bool _loading;
    private TextBox _ibsBox = null!, _cbsBox = null!, _taxBaseBox = null!;
    // For the PIS, COFINS, IBS and CBS rates.
    private readonly NfeRow _company;

    /// <param name="id">The pre-sale to show on opening, or zero for none.</param>
    public PreSaleForm(Services services, int id = 0) : base(services.Audit)
    {
        (_services, _opening) = (services, id);
        _preSales = services.PreSales;
        _settings = _preSales.Settings();
        _company = new NfeRow(
            (services.Rows.Get("empresas", services.CompanyId, shared: true) ?? new Dictionary<string, string>())
            .ToDictionary(c => c.Key, c => (string?)c.Value, StringComparer.OrdinalIgnoreCase));
        _permissions = services.Permissions.For(LegacyName);
        InitializeComponent();
        SetUpHeader();
        SetUpItems();
        SetUpTotals();
        AddPrintMenu(("Pedido", () => Print(true)), ("Romaneio", () => Print(false)));
        AddToolbarButton("clone", "Clonar Pré-Venda", Clone, beforeSearch: true);
        AddSeparatorBeforeSearch();
        Initialise(_permissions);
        ResetOptions();
    }

    protected override string RecordKind => "pré-venda";

    protected override string DeletionDetails => $"Pre Venda.: {CurrentId}";

    protected override Control[] BrowsingOnly => [txtID];

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!IsDisposed && _opening != 0)
        {
            ShowRecord(_opening);
        }
    }

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        _preSales.Search(column, text, mode);

    protected override void DeleteRecord(int id) => _preSales.Delete(id);

    protected override void Prepare()
    {
        ResetOptions();
        cboStatusPV.ShowOnly(Statuses[0]);
        var user = _preSales.Seller().UserName.Trim();
        cboVendedor.ShowOnly(new SalesRepChoice(user[..Math.Min(4, user.Length)].Trim(), user));
        cboCliente.Focus();
    }

    protected override bool Display(int id)
    {
        ResetOptions();
        if (_preSales.Find(id) is not { } preSale)
        {
            Messages.Info("Registro nao encontrado.");
            return false;
        }

        if (!MayView(preSale))
        {
            return false;
        }

        _loading = true;
        CurrentId = preSale.Id;
        txtID.Text = preSale.Id.ToString();
        cboStatusPV.ShowOnly(preSale.Status is 1 or 2 ? Statuses[preSale.Status - 1] : null);
        dtpEmissao.Value = preSale.IssueDate == default ? DateTime.Today : preSale.IssueDate.ToDateTime(default);
        _customerId = preSale.CustomerId;
        cboCliente.Text = preSale.CustomerName;
        txtTel.Text = preSale.Phone;
        txtDoc.Text = preSale.TaxId;
        cboUF.ShowOnly(preSale.State.Trim());
        optMaterialPara_0.Checked = preSale.MaterialUse == MaterialUse.Industrialisation;
        optMaterialPara_1.Checked = preSale.MaterialUse == MaterialUse.Consumption;
        (preSale.Delivered ? optEntrega_1 : optEntrega_0).Checked = true;
        (preSale.FreightPaidByRecipient ? optFrete_1 : optFrete_0).Checked = true;
        cboTransportadora.ShowOnly(_services.Lookups.Find(LookupKind.Carrier, preSale.CarrierId));
        var salesRep = PreSaleRules.EmployeeCode(preSale.SalesRep) is { } code
            ? _services.Lookups.Find(LookupKind.SalesRep, code)?.Text
            : null;
        cboVendedor.ShowOnly(preSale.SalesRep == ""
            ? null
            : new SalesRepChoice(preSale.SalesRep, salesRep ?? preSale.SalesRep));
        cboCondicoesPagamento.ShowOnly(_services.Lookups.Find(LookupKind.PaymentTerms, preSale.PaymentTermsId));
        cboFormaPagamento.ShowOnly(_services.Lookups.Find(LookupKind.DocumentType, preSale.DocumentTypeId));
        txtPrazoEntrega.Text = preSale.DeliveryTime;
        txtRefCliente.Text = preSale.CustomerReference;
        txtValidade.Text = preSale.ValidityDays;
        txtObs.Text = preSale.Notes;
        txtVol.Text = preSale.VolumeQuantity;
        txtEsp.Text = preSale.VolumeKind;
        txtMarca.Text = preSale.VolumeBrand;
        txtNumVol.Text = preSale.VolumeNumber;
        txtPesoL.Text = preSale.NetWeight;
        txtPesoB.Text = preSale.GrossWeight;
        txtFrete.Text = MoneyText.Format(preSale.Freight);
        txtSeguro.Text = MoneyText.Format(preSale.Insurance);
        txtOutros.Text = MoneyText.Format(preSale.OtherCosts);
        _items.AddRange(preSale.Items);
        _instalments = [.. preSale.Instalments];
        ShowItems();
        ShowTotals(preSale.Totals);
        _loading = false;
        return true;
    }

    protected override void OnEdit()
    {
        if (CurrentId != 0 && !_settings.InvoicesAllowChanges && _preSales.HasInvoice(CurrentId))
        {
            Messages.Info("Pré-venda não poderá ser alterada, pois possui Nota Fiscal vinculada.");
            if (_permissions.Create && Messages.Confirm("Deseja gerar novo pedido tendo como base este?"))
            {
                StartCopy();
            }

            return;
        }

        base.OnEdit();
    }

    protected override bool TrySave()
    {
        var preSale = ReadScreen();
        if (Problem(preSale) is { } problem)
        {
            Messages.Info(problem);
            return false;
        }

        if (_instalments.Count == 0 || _instalments.Any(i => i.Value == 0))
        {
            Recalculate();
            preSale = ReadScreen();
            if (_instalments.Count == 0)
            {
                Messages.Info("Erro ao encontrar indice financeiro da(s) parcela(s).");
                return false;
            }
        }

        CurrentId = _preSales.Save(preSale);
        return true;
    }

    protected override void OnPrint() => Print(true);

    /// <summary>With prices it is the quotation or order; without them, the packing list.</summary>
    private void Print(bool priced)
    {
        if (CurrentId == 0 || _preSales.Find(CurrentId) is not { } preSale)
        {
            Messages.Info("Selecione um Registro.");
            return;
        }

        new PreSalePrinter(_services, preSale, priced).Preview(this);
    }

    protected override bool OnEnter()
    {
        if (!IsEditing && FocusedControl() == txtID)
        {
            if (int.TryParse(txtID.Text, out var id))
            {
                ShowRecord(id);
            }
            else
            {
                OnSearch();
            }

            return true;
        }

        if (IsEditing && FocusedControl() == txtDoc && txtDoc.Text.Trim() != "")
        {
            if (_services.Customers.FindIdByTaxId(txtDoc.Text.Trim()) is { } customer)
            {
                PickCustomer(customer);
            }
            else
            {
                Messages.Info("Registro nao encontrado");
            }
        }

        return false;
    }

    protected override void OnEditingChanged()
    {
        base.OnEditingChanged();
        // The lines can be scrolled and the instalments seen while browsing.
        msfgItens.Enabled = true;
        btocobrVisualizarParcelas.Enabled = true;
        dtpEmissao.Enabled = IsEditing;
        foreach (var option in new[] { optMaterialPara_0, optMaterialPara_1, optEntrega_0, optEntrega_1, optFrete_0, optFrete_1 })
        {
            option.Enabled = IsEditing;
        }

        cboTransportadora.Enabled = IsEditing && !optEntrega_0.Checked;
    }

    private bool MayView(PreSale preSale)
    {
        var seller = _preSales.Seller();
        if (seller.IsSuperUser || _settings.SeeOtherReps
            || PreSaleRules.EmployeeCode(preSale.SalesRep) == PreSaleRules.EmployeeCode(seller.UserName))
        {
            return true;
        }

        var owner = PreSaleRules.EmployeeCode(preSale.SalesRep) is { } code
            ? _services.Lookups.Find(LookupKind.SalesRep, code)?.Text
            : preSale.SalesRep;
        Messages.Info($"Somente sera permitido visualizar os dados da pre-venda pelo seu emissor ({owner})!");
        return false;
    }

    private void SetUpHeader()
    {
        foreach (var box in new[] { txtID, txtValidade, txtVol })
        {
            box.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        }

        // As VB6, only digits are typed in the CNPJ/CPF box.
        txtDoc.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        txtID.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.F3 && !IsEditing)
            {
                OnSearch();
            }
        };
        txtPrazoEntrega.MaxLength = 60;
        txtRefCliente.MaxLength = 50;
        txtValidade.MaxLength = 10;
        txtTel.MaxLength = 30;
        txtDoc.MaxLength = 30;
        txtVol.MaxLength = txtPesoL.MaxLength = txtPesoB.MaxLength = 15;
        txtEsp.MaxLength = txtMarca.MaxLength = txtNumVol.MaxLength = 60;
        txtObs.Multiline = true;
        txtObs.ScrollBars = ScrollBars.Vertical;

        cboCliente.MaxLength = 100;
        cboCliente.DropDown += (_, _) => cboCliente.Reload(_preSales.Customers(cboCliente.Text.Trim()));
        cboCliente.TextUpdate += (_, _) => _customerId = 0;
        // The box still holds the list entry at this point, so the name is set afterwards.
        cboCliente.SelectionChangeCommitted += (_, _) =>
        {
            if (cboCliente.SelectedItem is LookupItem item)
            {
                BeginInvoke(() => PickCustomer(item.Id));
            }
        };
        cboCliente.KeyDown += SearchCustomerOnF3;
        txtDoc.KeyDown += SearchCustomerOnF3;

        cboStatusPV.DropDown += (_, _) => cboStatusPV.Reload(Statuses);
        cboUF.DropDown += (_, _) => cboUF.Reload(_services.Lookups.States());
        cboVendedor.DropDown += (_, _) => cboVendedor.Reload(_services.Lookups.SalesReps()
            .Select(r => new SalesRepChoice(r.Id.ToString("0000"), r.Text)));
        cboCondicoesPagamento.DropDown += (_, _) => cboCondicoesPagamento.Reload(_services.Lookups.PaymentTerms());
        cboCondicoesPagamento.SelectionChangeCommitted += (_, _) => BeginInvoke(Recalculate);
        cboFormaPagamento.DropDown += (_, _) => cboFormaPagamento.Reload(_services.Lookups.DocumentTypes());
        cboTransportadora.DropDown += (_, _) =>
            cboTransportadora.Reload(_services.Lookups.Carriers(cboTransportadora.SelectedItem is null
                ? cboTransportadora.Text.Trim()
                : ""));
        cboTransportadora.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.F3 && IsEditing)
            {
                using var search = new SearchForm(_services.Carriers.Search);
                if (search.ShowDialog(this) == DialogResult.OK)
                {
                    cboTransportadora.ShowOnly(_services.Lookups.Find(LookupKind.Carrier, search.SelectedId));
                }
            }
        };

        dtpEmissao.ValueChanged += (_, _) => Recalculate();
        optEntrega_0.Click += (_, _) =>
        {
            cboTransportadora.ShowOnly(null);
            cboTransportadora.Enabled = false;
            optFrete_1.Checked = true;
        };
        optEntrega_1.Click += (_, _) =>
        {
            cboTransportadora.Enabled = true;
            optFrete_0.Checked = true;
        };
        chkAutoSoma.CheckedChanged += (_, _) => SumWeights();
    }

    private void SetUpItems()
    {
        // VB6 used "&" for the Alt shortcuts, which a tab page shows literally.
        sstDadosPage1.Text = "1 - Produtos";
        sstDadosPage2.Text = "2 - Transporte";
        // The VB6 size is too small for the text of a Windows button.
        btocobrVisualizarParcelas.Size = new Size(24, cboCondicoesPagamento.Height);
        btocobrVisualizarParcelas.Padding = Padding.Empty;
        btocobrVisualizarParcelas.UseCompatibleTextRendering = true;
        btocobrVisualizarParcelas.Text = "...";
        btocobrVisualizarParcelas.BringToFront();
        msfgItens.ReadOnly = true;
        msfgItens.AllowUserToAddRows = msfgItens.AllowUserToDeleteRows = msfgItens.AllowUserToResizeRows = false;
        msfgItens.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        msfgItens.MultiSelect = false;
        msfgItens.RowHeadersWidth = 24;
        foreach (var (title, width) in new[]
        {
            ("ID", 45), ("Referência", 80), ("Descrição", 260), ("NCM", 65), ("CST", 35), ("Unid.", 40),
            ("Qtd.", 55), ("Vl. Unitário", 80), ("Subtotal", 80), ("IPI", 70), ("Desconto", 70), ("Total", 85),
            ("IPI %", 45), ("ICMS %", 50), ("Base ST", 70), ("ICMS ST", 70), ("FCP %", 45), ("Pedido", 70),
            ("Item", 40), ("Obs.", 120), ("Compl. NFe", 120), ("No total", 55), ("IBS", 65), ("CBS", 65),
        })
        {
            msfgItens.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = title, Width = width, SortMode = DataGridViewColumnSortMode.NotSortable,
            });
        }

        var tips = new ToolTip();
        Disposed += (_, _) => tips.Dispose();
        foreach (var (button, icon, tip) in new[]
        {
            (btoNovoItem, "itemadd", "Novo item..."), (btpExcluirItem, "itemremove", "Excluir item..."),
            (btoMovAcima, "moveup", "Mover item para cima..."), (btoMovAbaixo, "movedown", "Mover item para baixo..."),
        })
        {
            button.Text = "";
            button.Image = IconImage(icon);
            button.AccessibleName = tip;
            tips.SetToolTip(button, tip);
        }

        msfgItens.CellMouseEnter += (_, e) => DescribeProduct(e.RowIndex, e.ColumnIndex);

        btoNovoItem.Click += (_, _) => EditItem(null, _items.Count);
        btpExcluirItem.Click += (_, _) => RemoveItem();
        btoMovAcima.Click += (_, _) => MoveItem(-1);
        btoMovAbaixo.Click += (_, _) => MoveItem(1);
        msfgItens.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                EditItem(e.RowIndex, e.RowIndex);
            }
        };
        msfgItens.KeyDown += (_, e) =>
        {
            var row = SelectedRow;
            switch (e.KeyCode)
            {
                case Keys.Insert:
                    EditItem(null, row ?? _items.Count);
                    break;
                case Keys.Delete:
                    RemoveItem();
                    break;
                case Keys.F7 when IsEditing && row is { } source:
                    _items.Add(_items[source]);
                    ItemsChanged(_items.Count - 1);
                    break;
                default:
                    return;
            }

            e.Handled = true;
        };
    }

    // As VB6, the first column tells what the product register calls the line's product.
    private void DescribeProduct(int row, int column)
    {
        if (column != 0 || row < 0 || row >= _items.Count || _items[row].ProductId == 0)
        {
            return;
        }

        var cell = msfgItens.Rows[row].Cells[column];
        if (cell.ToolTipText == Convert.ToString(cell.Value) && _preSales.Product(_items[row].ProductId) is { } product)
        {
            cell.ToolTipText =
                $"Descrição: {product.Description.ToUpperInvariant()}  Unidade: {product.Unit.ToUpperInvariant()}";
        }
    }

    // IBS and CBS, which the VB6 screen does not have, on a third line of the totals.
    private void AddTaxReformTotals()
    {
        // The designer positions may have been scaled; the freight box, 125 wide, gives the factor.
        var scale = txtFrete.Width / 125f;
        TextBox Add(string caption, int x, int labelWidth, TextBox above)
        {
            var label = new Label
            {
                Text = caption, TextAlign = ContentAlignment.TopRight,
                Location = new Point((int)(x * scale), (int)(71 * scale)),
                Size = new Size((int)(labelWidth * scale), (int)(13 * scale)),
            };
            var box = new TextBox
            {
                Location = new Point(above.Left, (int)(68 * scale)), Size = above.Size,
            };
            Frame3.Controls.AddRange([label, box]);
            return box;
        }

        (_ibsBox, _cbsBox) = (Add("IBS:", 0, 49, txtFrete), Add("CBS:", 188, 65, txtSeguro));
        _taxBaseBox = Add("Base IBS/CBS:", 380, 85, txtDesconto);
    }

    private IbsCbsAmounts TaxReform(PreSaleItem item) => PreSaleRules.TaxReform(
        item, SelectedUse, _company);

    private void SetUpTotals()
    {
        AddTaxReformTotals();
        // The use of the material changes the ICMS and so the IBS/CBS base.
        optMaterialPara_1.CheckedChanged += (_, _) =>
        {
            if (!_loading && IsEditing)
            {
                ShowItems();
                Recalculate();
            }
        };
        foreach (var box in new[]
        {
            txtItens, txtMercadoria, txtIPI, txtDesconto, txtvICMSST, txtTotalPV, _ibsBox, _cbsBox, _taxBaseBox,
        })
        {
            box.ReadOnly = true;
            box.TabStop = false;
            box.TextAlign = HorizontalAlignment.Right;
        }

        foreach (var box in new[] { txtFrete, txtSeguro, txtOutros })
        {
            box.TextAlign = HorizontalAlignment.Right;
            box.KeyPress += (_, e) => e.Handled =
                !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar) && e.KeyChar is not (',' or '.');
            box.Enter += (_, _) => box.SelectAll();
            box.Leave += (_, _) => box.Text = MoneyText.Format(Amount(box));
            box.TextChanged += (_, _) => Recalculate();
        }

        foreach (var box in new[] { txtPesoL, txtPesoB })
        {
            box.Leave += (_, _) =>
            {
                if (box.Text.Trim() != "")
                {
                    box.Text = PreSaleRules.Stored(Amount(box), 3);
                }
            };
        }

        btocobrVisualizarParcelas.Click += (_, _) => ShowInstalments();
    }

    /// <summary>Clears what the base class does not: options, the date and the lines.</summary>
    private void ResetOptions()
    {
        _loading = true;
        _items.Clear();
        _instalments = [];
        _customerId = 0;
        foreach (var option in new[] { optMaterialPara_0, optMaterialPara_1, optEntrega_0, optEntrega_1, optFrete_0, optFrete_1 })
        {
            option.Checked = false;
        }

        dtpEmissao.Value = DateTime.Today;
        sstDados.SelectedIndex = 0;
        ShowItems();
        ShowTotals(new PreSaleTotals(0, 0, 0, 0, 0));
        _loading = false;
    }

    private void SearchCustomerOnF3(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode != Keys.F3 || !IsEditing)
        {
            return;
        }

        using var search = new SearchForm(_services.Customers.Search);
        if (search.ShowDialog(this) == DialogResult.OK)
        {
            PickCustomer(search.SelectedId);
        }
    }

    /// <summary>Copies the customer's details, and their usual choices into the boxes still empty.</summary>
    private void PickCustomer(int id)
    {
        if (_services.Customers.FindById(id) is not { } customer
            || !customer.Status.StartsWith("ATIVO", StringComparison.OrdinalIgnoreCase))
        {
            Messages.Info("Registro nao encontrado");
            return;
        }

        _customerId = customer.Id;
        cboCliente.Items.Clear();
        cboCliente.Text = customer.Name.Trim();
        txtDoc.Text = customer.TaxId;
        txtTel.Text = customer.Phone;
        cboUF.ShowOnly(customer.Address.State.Trim());

        var lookups = _services.Lookups;
        if (cboVendedor.SelectedItem is null && lookups.Find(LookupKind.SalesRep, customer.SalesRepId) is { } rep)
        {
            cboVendedor.ShowOnly(new SalesRepChoice(rep.Id.ToString("0000"), rep.Text));
        }

        if (cboCondicoesPagamento.SelectedItem is null)
        {
            cboCondicoesPagamento.ShowOnly(lookups.Find(LookupKind.PaymentTerms, customer.PaymentTermsId));
        }

        if (cboFormaPagamento.SelectedItem is null)
        {
            cboFormaPagamento.ShowOnly(lookups.Find(LookupKind.DocumentType, customer.DocumentTypeId));
        }

        if (cboTransportadora.SelectedItem is null && !optEntrega_0.Checked)
        {
            cboTransportadora.ShowOnly(lookups.Find(LookupKind.Carrier, customer.CarrierId));
        }

        Recalculate();
    }

    private int? SelectedRow => msfgItens.CurrentRow?.Index is { } row && row < _items.Count ? row : null;

    private void EditItem(int? row, int position)
    {
        if (!IsEditing)
        {
            return;
        }

        if (cboUF.Value() == "")
        {
            Messages.Info("Antes de incluir um item, selecione uma UF!");
            return;
        }

        var context = new ItemContext(
            _settings, _customerId, cboUF.Value(), _preSales.Company().State, SelectedUse);
        using var dialog = new PreSaleItemForm(_services, context, row is { } index ? _items[index] : null);
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        if (row is { } edited)
        {
            _items[edited] = dialog.Result!;
        }
        else
        {
            _items.Insert(position, dialog.Result!);
        }

        ItemsChanged(position);
    }

    private void RemoveItem()
    {
        if (IsEditing && SelectedRow is { } row && Messages.Confirm("Deseja realmente remover este item?"))
        {
            _items.RemoveAt(row);
            ItemsChanged(row);
        }
    }

    private void MoveItem(int step)
    {
        if (!IsEditing || SelectedRow is not { } row || row + step < 0 || row + step >= _items.Count)
        {
            return;
        }

        (_items[row], _items[row + step]) = (_items[row + step], _items[row]);
        ShowItems();
        Select(row + step);
    }

    private void ItemsChanged(int row)
    {
        ShowItems();
        Select(row);
        Recalculate();
        SumWeights();
    }

    private void Select(int row)
    {
        if (msfgItens.Rows.Count > 0)
        {
            msfgItens.CurrentCell = msfgItens.Rows[Math.Min(row, msfgItens.Rows.Count - 1)].Cells[2];
        }
    }

    private void ShowItems()
    {
        msfgItens.Rows.Clear();
        foreach (var i in _items)
        {
            msfgItens.Rows.Add(
                i.ProductId == 0 ? "" : i.ProductId.ToString(), i.Reference, i.Description, i.Ncm, i.Cst, i.Unit,
                i.Quantity.ToString("0.#####"), MoneyText.Format(i.UnitPrice), MoneyText.Format(i.Subtotal),
                MoneyText.Format(i.IpiValue), MoneyText.Format(i.Discount), MoneyText.Format(i.Total),
                i.IpiRate.ToString("0.#####"), i.IcmsRate.ToString("0.#####"), MoneyText.Format(i.SubstitutionBase),
                MoneyText.Format(i.SubstitutionValue), i.FcpRate.ToString("0.#####"), i.OrderNumber, i.OrderLine,
                i.Notes, i.InvoiceDescription, i.CountsInTotal ? "S" : "N",
                MoneyText.Format(TaxReform(i).State + TaxReform(i).City), MoneyText.Format(TaxReform(i).Cbs));
        }
    }

    private void SumWeights()
    {
        if (!_loading && IsEditing && chkAutoSoma.Checked)
        {
            txtPesoB.Text = txtPesoL.Text = PreSaleRules.SummedWeight(_items);
        }
    }

    private static decimal Amount(Control box) => MoneyText.TryParse(box.Text, out var value) ? value : 0;

    private PreSaleTotals CurrentTotals() => PreSaleRules.Totals(
        _items, Amount(txtFrete), Amount(txtSeguro), Amount(txtOutros), _settings.MoneyDecimals);

    /// <summary>Totals and instalments, redone after every change that affects them.</summary>
    private void Recalculate()
    {
        if (_loading || !IsEditing)
        {
            return;
        }

        var totals = CurrentTotals();
        ShowTotals(totals);
        var terms = cboCondicoesPagamento.LookupId();
        _instalments = terms == 0
            ? []
            : PreSaleRules.Instalments(
                _preSales.Terms(terms), DateOnly.FromDateTime(dtpEmissao.Value), totals.Total, _settings.MoneyDecimals);
    }

    private void ShowTotals(PreSaleTotals totals)
    {
        txtItens.Text = _items.Count.ToString("00000");
        txtMercadoria.Text = MoneyText.Format(totals.Goods);
        txtIPI.Text = MoneyText.Format(totals.Ipi);
        txtDesconto.Text = MoneyText.Format(totals.Discount);
        txtvICMSST.Text = MoneyText.Format(totals.Substitution);
        txtTotalPV.Text = MoneyText.Format(totals.Total);
        var taxes = _items.Select(TaxReform).ToList();
        _ibsBox.Text = MoneyText.Format(taxes.Sum(t => t.State + t.City));
        _cbsBox.Text = MoneyText.Format(taxes.Sum(t => t.Cbs));
        _taxBaseBox.Text = MoneyText.Format(taxes.Sum(t => t.Base));
    }

    private void ShowInstalments()
    {
        if (_instalments.Count == 0)
        {
            Messages.Info("Não há parcelas. Selecione uma condição de pagamento.");
            return;
        }

        var total = IsEditing ? CurrentTotals().Total : Amount(txtTotalPV);
        using var dialog = new InstalmentsForm(_instalments, total, _settings.MoneyDecimals, IsEditing);
        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            _instalments = dialog.Result;
        }
    }

    private MaterialUse? SelectedUse =>
        optMaterialPara_0.Checked ? MaterialUse.Industrialisation
        : optMaterialPara_1.Checked ? MaterialUse.Consumption
        : null;

    private PreSale ReadScreen()
    {
        var preSale = new PreSale
        {
            Id = CurrentId,
            Status = Array.IndexOf(Statuses, cboStatusPV.Value()) == 1 ? 2 : 1,
            IssueDate = DateOnly.FromDateTime(dtpEmissao.Value),
            CustomerId = _customerId,
            CustomerName = cboCliente.Text.Trim(),
            Phone = txtTel.Text,
            TaxId = txtDoc.Text,
            State = cboUF.Value(),
            MaterialUse = SelectedUse,
            CarrierId = cboTransportadora.LookupId(),
            SalesRep = (cboVendedor.SelectedItem as SalesRepChoice)?.Code ?? "",
            PaymentTermsId = cboCondicoesPagamento.LookupId(),
            DocumentTypeId = cboFormaPagamento.LookupId(),
            DeliveryTime = txtPrazoEntrega.Text,
            CustomerReference = txtRefCliente.Text,
            Notes = txtObs.Text.ReplaceLineEndings(" "),
            ValidityDays = txtValidade.Text,
            Delivered = optEntrega_1.Checked,
            FreightPaidByRecipient = !optFrete_0.Checked,
            VolumeQuantity = txtVol.Text,
            VolumeKind = txtEsp.Text,
            VolumeBrand = txtMarca.Text,
            VolumeNumber = txtNumVol.Text,
            NetWeight = txtPesoL.Text,
            GrossWeight = txtPesoB.Text,
            Freight = Amount(txtFrete),
            Insurance = Amount(txtSeguro),
            OtherCosts = Amount(txtOutros),
            Totals = CurrentTotals(),
        };
        preSale.Items.AddRange(_items);
        preSale.Instalments.AddRange(_instalments);
        return preSale;
    }

    /// <summary>The first thing missing, in the order the VB6 screen checked.</summary>
    private string? Problem(PreSale preSale)
    {
        if (preSale.CustomerName == "")
        {
            return "Favor informar o NOME/RAZÃO SOCIAL do cliente!";
        }

        if (preSale.CustomerId != 0 && _services.Customers.FindById(preSale.CustomerId) is { } customer
            && customer.TaxId.Trim() != preSale.TaxId.Trim())
        {
            return "O CNPJ do cliente não condiz com o CNPJ Informado!";
        }

        return preSale switch
        {
            { State: "" } => "Favor selecionar uma UF!",
            { SalesRep: "" } => "Favor selecionar um vendedor!",
            { PaymentTermsId: 0 } => "Favor selecionar uma condicao de pagamento!",
            { DocumentTypeId: 0 } => "Favor selecionar um forma de pagamento!",
            { ValidityDays: "" } => "Favor informar o prazo de Validade.",
            { Items.Count: 0 } => "Favor informar pelo menos um item.",
            { MaterialUse: null } => "Favor selecionar o uso final para o material!",
            { CarrierId: 0 } when cboTransportadora.Text.Trim() != "" =>
                "Favor informar transportadora cadastrada no sistema.",
            _ => null,
        };
    }

    private void Clone()
    {
        if (!_permissions.Create)
        {
            Messages.Error("Acesso NEGADO!");
        }
        else if (CurrentId == 0)
        {
            Messages.Info("Favor selecionar uma pré-venda.");
        }
        else if (Messages.Confirm($"Deseja realmente Clonar a Pré-Venda n. {CurrentId:000000}?"))
        {
            StartCopy();
        }
    }

    /// <summary>Turns the record on the screen into a new, unsaved one.</summary>
    private void StartCopy()
    {
        CurrentId = 0;
        txtID.Clear();
        SetEditing(true);
        if (dtpEmissao.Value.Date != DateTime.Today
            && Messages.Confirm($"Deseja alterar a data de emissão da prevenda para hoje({DateTime.Today:dd/MM/yyyy})?"))
        {
            dtpEmissao.Value = DateTime.Today;
        }
    }

    /// <summary>A sales representative as listed, with the code to be stored.</summary>
    private sealed record SalesRepChoice(string Code, string Text)
    {
        public override string ToString() => Text;
    }
}
