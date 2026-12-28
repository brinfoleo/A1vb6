using A1.Core.Common;
using A1.Core.Sales;
using A1.Core.Stock;
using A1.Desktop.Common;

namespace A1.Desktop.Sales;

/// <summary>What the item screen needs to know about the pre-sale it was opened from.</summary>
internal sealed record ItemContext(
    PreSaleSettings Settings, int CustomerId, string CustomerState, string CompanyState, MaterialUse? MaterialUse);

/// <summary>One line of a pre-sale, migrated from the VB6 formFaturamentoPVItem.</summary>
internal sealed partial class PreSaleItemForm : Form
{
    private readonly IPreSaleRepository _preSales;
    private readonly IProductRepository _products;
    private readonly ItemContext _context;
    private readonly ListBox _matches = new() { Visible = false };
    private bool _loading = true;
    private int _productId;

    public PreSaleItemForm(Services services, ItemContext context, PreSaleItem? item)
    {
        _preSales = services.PreSales;
        _products = services.Products;
        _context = context;
        InitializeComponent();
        Text = "Item da Pré-Venda";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        KeyPreview = true;
        lblvICMSSTtotal.Text = "";
        txtUltPreco.Multiline = true;
        txtUltPreco.ReadOnly = true;
        txtUltPreco.Visible = false;
        txtDescricao.MaxLength = 120;
        foreach (var box in new[] { txtSubTotalProduto, txtValorIPI, txtTotalProduto, txtCSTDescricao, txtNCMDescricao })
        {
            box.ReadOnly = true;
            box.TabStop = false;
        }

        foreach (var box in new[]
        {
            txtQuantidade, txtValorUnitario, txtAliquotaIPI, txtpICMS, txtpFCP, txtDescItem, txtvBCICMSST, txtvICMSST,
        })
        {
            box.KeyPress += (_, e) => e.Handled =
                !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar) && e.KeyChar is not (',' or '.');
            box.TextChanged += (_, _) => Calculate();
            box.Enter += (_, _) => box.SelectAll();
        }

        SetUpProductSearch(services);
        cboUnidade.DropDown += (_, _) => cboUnidade.Reload(_products.Units());
        cboCSTICMS.DropDown += (_, _) =>
            cboCSTICMS.Reload(_products.TaxCodes(_products.IsSimplesNacional() ? "C" : "B").Select(c => c.Code));
        cboCSTICMS.SelectedIndexChanged += (_, _) => DescribeCst();
        txtNCM.TextChanged += (_, _) => DescribeNcm();
        btoAdicionarItem.Click += (_, _) => Accept();
        btoCancelar.Click += (_, _) => Close();
        CancelButton = btoCancelar;

        Show(item ?? new PreSaleItem());
        _loading = false;
        Calculate();
    }

    public PreSaleItem? Result { get; private set; }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        // Enter moves to the next field, as in the VB6 screen.
        if (keyData == Keys.Enter && ActiveControl != txtItemID && ActiveControl != _matches
            && ActiveControl is not Button)
        {
            var current = ActiveControl;
            while (current is ContainerControl { ActiveControl: { } child })
            {
                current = child;
            }

            SelectNextControl(current, true, true, true, true);
            return true;
        }

        return base.ProcessCmdKey(ref msg, keyData);
    }

    private static decimal Number(Control box) => MoneyText.TryParse(box.Text, out var value) ? value : 0;

    private void SetUpProductSearch(Services services)
    {
        Controls.Add(_matches);
        _matches.DoubleClick += (_, _) => PickMatch();
        _matches.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                PickMatch();
            }
        };
        _matches.LostFocus += (_, _) => HideMatchesUnlessFocused();
        txtDescricao.LostFocus += (_, _) => HideMatchesUnlessFocused();
        txtDescricao.TextChanged += (_, _) => SuggestProducts();
        txtDescricao.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Down && _matches.Visible)
            {
                _matches.SelectedIndex = 0;
                _matches.Focus();
            }
        };
        txtItemID.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        txtItemID.KeyDown += (_, e) =>
        {
            if (e.KeyCode != Keys.Enter)
            {
                return;
            }

            e.SuppressKeyPress = true;
            if (int.TryParse(txtItemID.Text, out var id))
            {
                LoadProduct(id);
            }
            else
            {
                SearchProduct();
            }
        };
        foreach (var box in new[] { txtItemID, txtProdutoID, txtDescricao })
        {
            box.KeyDown += (_, e) =>
            {
                if (e.KeyCode == Keys.F3)
                {
                    SearchProduct();
                }
            };
        }
    }

    private void SuggestProducts()
    {
        if (_loading || !txtDescricao.Focused || txtDescricao.Text.Trim() == "")
        {
            _matches.Visible = false;
            return;
        }

        var found = _preSales.Products(txtDescricao.Text.Trim(), _context.Settings.DefaultWarehouse);
        _matches.Items.Clear();
        _matches.Items.AddRange([.. found]);
        var below = PointToClient(txtDescricao.Parent!.PointToScreen(new Point(txtDescricao.Left, txtDescricao.Bottom)));
        _matches.SetBounds(below.X, below.Y, txtDescricao.Width, 8 * txtDescricao.Height);
        _matches.Visible = found.Count > 0;
        _matches.BringToFront();
    }

    private void HideMatchesUnlessFocused() => BeginInvoke(() =>
    {
        if (!_matches.Focused && !txtDescricao.Focused)
        {
            _matches.Visible = false;
        }
    });

    private void PickMatch()
    {
        if (_matches.SelectedItem is A1.Core.Customers.LookupItem match)
        {
            _matches.Visible = false;
            txtDescricao.Clear();
            LoadProduct(match.Id);
            txtQuantidade.Focus();
        }
    }

    private void SearchProduct()
    {
        using var search = new SearchForm(_preSales.SearchProducts);
        if (search.ShowDialog(this) == DialogResult.OK)
        {
            LoadProduct(search.SelectedId);
        }
    }

    /// <summary>Fills the line from the product register, with the taxes for the customer's state.</summary>
    private void LoadProduct(int id)
    {
        if (_preSales.Product(id) is not { } product)
        {
            Messages.Info("Produto não encontrado.");
            return;
        }

        if (txtDescricao.Text.Trim() != "" && !Messages.Confirm("Dados do produto já preenchido deseja substituir?"))
        {
            // The typed data is kept, but the line is now of the new product, as in VB6.
            UseProduct(product.Id);
            return;
        }

        var rates = _preSales.Rates(_context.CustomerState);
        var icms = PreSaleRules.IcmsRate(
            rates, _context.CustomerState, _context.CompanyState,
            _preSales.NcmRate(product.Ncm, _context.CustomerState), product.Cst);

        _loading = true;
        Show(new PreSaleItem
        {
            ProductId = product.Id,
            Reference = product.Reference,
            Description = product.Description,
            Unit = product.Unit,
            Ncm = product.Ncm,
            Cst = product.Cst,
            UnitPrice = product.Price,
            IpiRate = product.IpiRate,
            IcmsRate = icms,
            FcpRate = icms == 0 ? 0 : rates?.Fcp ?? 0,
        });
        _loading = false;
        Calculate();
    }

    private void UseProduct(int id)
    {
        _productId = id;
        txtItemID.Text = id == 0 ? "" : id.ToString();
        ShowLastSale();
    }

    private void Show(PreSaleItem item)
    {
        var decimals = _context.Settings.MoneyDecimals;
        _productId = item.ProductId;
        txtItemID.Text = item.ProductId == 0 ? "" : item.ProductId.ToString();
        txtProdutoID.Text = item.Reference;
        txtDescricao.Text = item.Description;
        txtNCM.Text = item.Ncm;
        cboCSTICMS.ShowOnly(item.Cst.Trim());
        cboUnidade.ShowOnly(item.Unit.Trim());
        txtQuantidade.Text = item.Quantity.ToString("0.#####");
        txtValorUnitario.Text = item.UnitPrice.ToString("F" + decimals);
        txtAliquotaIPI.Text = item.IpiRate.ToString("0.#####");
        txtpICMS.Text = item.IcmsRate.ToString("0.#####");
        txtpFCP.Text = item.FcpRate.ToString("0.#####");
        txtDescItem.Text = item.Discount.ToString("F" + decimals);
        txtvBCICMSST.Text = item.SubstitutionBase.ToString("F2");
        txtvICMSST.Text = item.SubstitutionValue.ToString("F2");
        txtnPedido.Text = item.OrderNumber;
        txtiPedido.Text = item.OrderLine;
        txtComplDescricaoPV.Text = item.Notes;
        txtComplDescricaoNFe.Text = item.InvoiceDescription;
        chkIndTot.Checked = !item.CountsInTotal;
        DescribeCst();
        DescribeNcm();
        ShowLastSale();
    }

    private PreSaleItem Read() => new()
    {
        ProductId = _productId,
        Reference = txtProdutoID.Text.Trim(),
        Description = txtDescricao.Text.Trim(),
        Ncm = txtNCM.Text.Trim(),
        Cst = cboCSTICMS.Value(),
        Unit = cboUnidade.Value(),
        Quantity = PreSaleRules.Round(Number(txtQuantidade), _context.Settings.QuantityDecimals),
        UnitPrice = PreSaleRules.Round(Number(txtValorUnitario), _context.Settings.MoneyDecimals),
        IpiRate = Number(txtAliquotaIPI),
        IcmsRate = Number(txtpICMS),
        FcpRate = Number(txtpFCP),
        Discount = Number(txtDescItem),
        SubstitutionBase = Number(txtvBCICMSST),
        SubstitutionValue = Number(txtvICMSST),
        OrderNumber = txtnPedido.Text.Trim(),
        OrderLine = txtiPedido.Text.Trim(),
        Notes = txtComplDescricaoPV.Text.Trim(),
        InvoiceDescription = txtComplDescricaoNFe.Text.Trim(),
        CountsInTotal = !chkIndTot.Checked,
    };

    private void Calculate()
    {
        if (_loading)
        {
            return;
        }

        var amounts = PreSaleRules.Item(Read(), _context.MaterialUse, _context.Settings.MoneyDecimals);
        txtSubTotalProduto.Text = MoneyText.Format(amounts.Subtotal);
        txtValorIPI.Text = MoneyText.Format(amounts.Ipi);
        txtTotalProduto.Text = MoneyText.Format(amounts.Total);
        lblvIPI.Text = MoneyText.Format(amounts.Ipi);
        lblvICMS.Text = MoneyText.Format(amounts.Icms);
        lblvICMSFCP.Text = MoneyText.Format(amounts.Fcp);
        lblvICMSSTtotal.Text = MoneyText.Format(Number(txtvICMSST));
    }

    private void DescribeCst() => txtCSTDescricao.Text = _products.TaxCodes(_products.IsSimplesNacional() ? "C" : "B")
        .FirstOrDefault(c => c.Code == cboCSTICMS.Value())?.Description.ToUpperInvariant() ?? "";

    private void DescribeNcm()
    {
        var found = txtNCM.Text.Trim() == "" ? null : _products.FindNcm(txtNCM.Text.Trim());
        txtNCMDescricao.Text = found is not { } ncm
            ? ""
            : ncm.Description
                + (ncm.Ipi.Trim() == "" ? "" : $" [{ncm.Ipi}%]")
                + (ncm.Cest.Trim() == "" ? "" : $" [CEST: {ncm.Cest}]");
    }

    private void ShowLastSale()
    {
        var sale = _preSales.LastSale(_context.CustomerId, _productId);
        txtUltPreco.Visible = sale is not null;
        txtUltPreco.Text = sale is null
            ? ""
            : $"Venda em : {sale.IssueDate}\r\nDescrição: {sale.Description}\r\n"
                + $"Qtd/Unid.: {sale.Quantity}/{sale.Unit}              Val.Unit.: {sale.UnitPrice}";
    }

    private void Accept()
    {
        // A code typed and not confirmed with Enter also changes the product of the line.
        var typed = int.TryParse(txtItemID.Text, out var id) ? id : 0;
        if (typed != _productId)
        {
            if (typed != 0 && _preSales.Product(typed) is null)
            {
                Messages.Info("Produto não encontrado.");
                txtItemID.Focus();
                return;
            }

            UseProduct(typed);
        }

        var item = Read();
        if (item.Description == "")
        {
            Messages.Info("Favor informar a descrição do item.");
            txtDescricao.Focus();
            return;
        }

        var amounts = PreSaleRules.Item(item, _context.MaterialUse, _context.Settings.MoneyDecimals);
        Result = item with { Subtotal = amounts.Subtotal, IpiValue = amounts.Ipi, Total = amounts.Total };
        DialogResult = DialogResult.OK;
    }
}
