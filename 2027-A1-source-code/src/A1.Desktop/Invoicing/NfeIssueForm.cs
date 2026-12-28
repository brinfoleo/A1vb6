using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Desktop.Common;
using A1.Desktop.Sales;

namespace A1.Desktop.Invoicing;

/// <summary>
/// Issues an invoice from a pre-sale, laid out as the VB6 formFaturamentoNFe: choose the invoice type, type the
/// pre-sale and press Enter to check it, then send. Nothing goes to SEFAZ from here; the text file is saved where
/// the user chooses.
/// </summary>
internal sealed partial class NfeIssueForm : Form
{
    private readonly Services _services;
    private readonly INfeIssueRepository _issue;
    private readonly Permissions _permissions;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private readonly ToolStripButton _send;

    private int _typeId;
    private int _preSaleId;
    private IssueDraft? _draft;
    private IssueSource? _source;

    public NfeIssueForm(Services services)
    {
        _services = services;
        _issue = services.Issue;
        _permissions = services.Permissions.For("formFaturamentoNFe");
        Font = new Font("Microsoft Sans Serif", 8.25F);
        InitializeComponent();
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.Manual;
        Location = Point.Empty;

        AddButton("preview", "Vizualizar pré-venda", ViewPreSale);
        AddButton("presaleedit", "Editar pré-venda", EditPreSale);
        _send = AddButton("authorise", "Envia NF-e", Send);
        _toolbar.Items.Add(new ToolStripSeparator());
        if (services.ShowTableMaintenance)
        {
            AddButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }
        Controls.Add(_toolbar);

        SetUpControls();
        Reset();
    }

    private void SetUpControls()
    {
        // VB6 writes the frame captions and the descriptions in bold, and everything else in the normal weight.
        var bold = new Font(Font, FontStyle.Bold);
        foreach (var frame in new[] { Frame1, Frame2 })
        {
            frame.Font = bold;
            foreach (Control control in frame.Controls)
            {
                control.Font = Font;
            }
        }

        foreach (var label in new[] { lblTipoNF, lblNome, lblEmissao, lblValor })
        {
            label.Font = bold;
            label.AutoSize = false;
            label.UseMnemonic = false;
        }

        lblTipoNF.AutoEllipsis = true;
        Frame2.TabIndex = 0;
        Frame1.TabIndex = 1;

        using (var search = Picture("search"))
        {
            btoPesqTipoNF.Image = new Bitmap(search);
            btoPesqPedido.Image = new Bitmap(search);
        }

        txtObs.ScrollBars = ScrollBars.Vertical;
        txtMsg.ReadOnly = true;
        txtMsg.ScrollBars = ScrollBars.Vertical;
        txtMsg.Font = new Font("Consolas", 8.25F);

        DigitsOnly(txtTpNF, txtPedido, txtNumNota, txtrefNFe);
        txtObs.KeyPress += (_, e) => e.Handled = e.KeyChar == '\r';
        txtNumNota.Leave += (_, _) => PadNumber();

        btoPesqTipoNF.Click += (_, _) => SearchType();
        btoPesqPedido.Click += (_, _) => SearchPreSale();
        txtTpNF.TextChanged += (_, _) =>
        {
            if (_typeId != 0 && txtTpNF.Text != _typeId.ToString(CultureInfo.InvariantCulture))
            {
                _typeId = 0;
                lblTipoNF.Text = "";
                EnableFields(null);
                Forget();
            }
        };
        txtPedido.TextChanged += (_, _) =>
        {
            if (_preSaleId != 0 && txtPedido.Text != _preSaleId.ToString(CultureInfo.InvariantCulture))
            {
                ForgetPreSale();
            }
        };
        foreach (var box in new[] { txtNumNota, txtObs, txtrefNFe })
        {
            box.TextChanged += (_, _) => Forget();
        }

        dtpEmissao.ValueChanged += (_, _) => Forget();
        dtpSaida.ValueChanged += (_, _) => Forget();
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

        txtTpNF.Focus();
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        switch (keyData)
        {
            case Keys.Enter when txtTpNF.Focused:
                if (int.TryParse(txtTpNF.Text, out var type))
                {
                    ChooseType(type);
                }

                return true;
            case Keys.Enter when txtPedido.Focused:
                EnterPreSale();
                return true;
            case Keys.F3 when txtTpNF.Focused:
                SearchType();
                return true;
            case Keys.F3 when txtPedido.Focused:
                SearchPreSale();
                return true;
            case Keys.F3 when txtrefNFe.Focused:
                SearchReference();
                return true;
            default:
                return base.ProcessCmdKey(ref msg, keyData);
        }
    }

    private static Bitmap Picture(string name)
    {
        using var stream = typeof(NfeIssueForm).Assembly.GetManifestResourceStream($"{name}.ico")!;
        using var icon = new Icon(stream, 16, 16);
        return icon.ToBitmap();
    }

    private ToolStripButton AddButton(string icon, string tooltip, Action action)
    {
        var button = new ToolStripButton(tooltip, Picture(icon), (_, _) => action())
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        };
        _toolbar.Items.Add(button);
        return button;
    }

    private static void DigitsOnly(params TextBox[] boxes)
    {
        foreach (var box in boxes)
        {
            box.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        }
    }

    // As VB6, only the invoice type can be filled in until one is chosen.
    private void EnableFields(NfeRow? type)
    {
        var chosen = type is not null;
        foreach (var control in new Control[] { txtObs, dtpEmissao, txtPedido, btoPesqPedido })
        {
            control.Enabled = chosen;
        }

        txtNumNota.Enabled = chosen && !NumberIsAutomatic();
        dtpSaida.Enabled = type?["ImprDataSaida"] == "1";
        txtrefNFe.Enabled = type?["ChaveAcessoRef"] == "1";
    }

    private bool NumberIsAutomatic() =>
        _issue.Config()?["BloqueionNFManual"] is { } locked && locked is not ("" or "0");

    private void Reset()
    {
        _typeId = 0;
        foreach (var box in new[] { txtTpNF, txtNumNota, txtObs, txtrefNFe, txtPedido, txtMsg })
        {
            box.Clear();
        }

        lblTipoNF.Text = "";
        dtpEmissao.Value = dtpSaida.Value = DateTime.Today;
        ForgetPreSale();
        EnableFields(null);
    }

    private void Forget()
    {
        _draft = null;
        _send.Enabled = false;
    }

    private void ForgetPreSale()
    {
        _preSaleId = 0;
        lblNome.Text = lblEmissao.Text = lblValor.Text = "";
        Forget();
    }

    private void SearchType()
    {
        using var search = new SearchForm((column, text, mode) => Admin.RowForm.Find(
            _issue.InvoiceTypes().Select(t => (IReadOnlyDictionary<string, string>)new Dictionary<string, string>
            {
                ["Id"] = t.Id.ToString(CultureInfo.InvariantCulture),
                ["Descricao"] = t.Text,
            }),
            ["Id", "Descricao"], column, text, mode));
        if (search.ShowDialog(this) == DialogResult.OK)
        {
            ChooseType(search.SelectedId);
        }
    }

    private void ChooseType(int id)
    {
        txtMsg.Clear();
        if (_issue.InvoiceType(id) is not { } type)
        {
            Reset();
            Messages.Info("Nenhum Registro encontrado.");
            return;
        }

        ForgetPreSale();
        _typeId = id;
        txtTpNF.Text = id.ToString(CultureInfo.InvariantCulture);
        lblTipoNF.Text = type["Descricao"];
        EnableFields(type);
        ShowNextNumber(type);
        txtObs.Text = type["ImprCampoObs"] == "0" ? "" : type["Obs"].Trim();
        txtPedido.Focus();
    }

    private void ShowNextNumber(NfeRow type)
    {
        txtNumNota.Text = _issue.NextNumber(type).ToString(CultureInfo.InvariantCulture);
        PadNumber();
    }

    private void PadNumber()
    {
        var number = txtNumNota.Text.Trim();
        if (number != "")
        {
            txtNumNota.Text = number.PadLeft(9, '0');
        }
    }

    private void SearchPreSale()
    {
        using var search = new SearchForm(_services.PreSales.Search);
        if (search.ShowDialog(this) == DialogResult.OK)
        {
            LoadPreSale(search.SelectedId);
            txtPedido.Focus();
        }
    }

    // Enter loads the pre-sale and checks it. On the one already shown it only checks, so typed notes are kept.
    private void EnterPreSale()
    {
        txtMsg.Clear();
        if (!int.TryParse(txtPedido.Text, out var id) || id == 0)
        {
            return;
        }

        if (id == _preSaleId || LoadPreSale(id))
        {
            Check();
        }
    }

    private bool LoadPreSale(int id)
    {
        txtMsg.Clear();
        ForgetPreSale();
        if (_issue.PreSale(id) is not { } sale || _issue.InvoiceType(_typeId) is not { } type)
        {
            Messages.Info("Nenhum registro encontrado!");
            return false;
        }

        txtPedido.Text = id.ToString(CultureInfo.InvariantCulture);
        _preSaleId = id;
        var total = decimal.TryParse(sale["VlTotalPV"], NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value : 0;
        var recipient = _issue.Config()?["Ambiente"] == "2"
            ? "NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL"
            : sale["Cliente"];
        var issued = DateTime.TryParse(sale["Emissao"], CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            : sale["Emissao"];
        lblNome.Text = "Dest.: " + recipient;
        lblEmissao.Text = "Emissão: " + issued;
        lblValor.Text = "Valor Total: R$ " + total.ToString("#,##0.00", CultureInfo.GetCultureInfo("pt-BR"));
        var customer = int.TryParse(sale["IdCliente"], out var buyer) ? _issue.Customer(buyer) : null;
        txtObs.Text = NfeIssueRules.ProposedNotes(sale, type, customer ?? new NfeRow(new Dictionary<string, string?>()));
        return true;
    }

    // VB6 F3 on the reference key: pick one of the stored invoices.
    private void SearchReference()
    {
        var keys = new Dictionary<int, string>();
        List<IReadOnlyDictionary<string, string>>? rows = null;
        using var search = new SearchForm((column, text, mode) =>
        {
            rows ??= [.. _services.Invoices
                .List(new NfeListFilter(
                    NfeListBy.IssueDate, new DateOnly(2000, 1, 1), DateOnly.FromDateTime(DateTime.Today), "", "", "",
                    false))
                .Select(invoice =>
                {
                    keys[invoice.Id] = invoice.AccessKey;
                    return new Dictionary<string, string>
                    {
                        ["Id"] = invoice.Id.ToString(CultureInfo.InvariantCulture),
                        ["Numero"] = invoice.Number,
                        ["Destinatario"] = invoice.Recipient,
                        ["Chave"] = invoice.AccessKey,
                    };
                })];
            return Admin.RowForm.Find(rows, ["Id", "Numero", "Destinatario", "Chave"], column, text, mode);
        });
        if (search.ShowDialog(this) == DialogResult.OK && keys.TryGetValue(search.SelectedId, out var key))
        {
            txtrefNFe.Text = key;
        }
    }

    private void Check()
    {
        Forget();
        if (!_permissions.Create)
        {
            Messages.Error("Acesso NEGADO!");
            return;
        }

        if (NumberIsAutomatic() && _issue.InvoiceType(_typeId) is { } type)
        {
            ShowNextNumber(type);
        }

        if (!int.TryParse(txtNumNota.Text, out var number) || number == 0)
        {
            Messages.Info("Informe o número da nota.");
            return;
        }

        try
        {
            var source = _issue.Source(_preSaleId, _typeId);
            if (source.Config["EmissaoNFesPV"] != "1" && _issue.IsAlreadyInvoiced(_preSaleId))
            {
                throw new IssueException("Pré-venda já possui Nota Fiscal vinculada.");
            }

            var request = new IssueRequest(
                DateOnly.FromDateTime(dtpEmissao.Value), DateOnly.FromDateTime(dtpSaida.Value), DateTime.Now, number,
                txtObs.Text, txtrefNFe.Text);
            var draft = NfeIssueRules.Build(source, request, new Questions(this));
            if (_issue.NumberExists(source.InvoiceType["Serie"], draft.Number))
            {
                throw new IssueException($"Número de nota fiscal {draft.Number} já cadastrado.");
            }

            (_draft, _source) = (draft, source);
            Report(draft);
            _send.Enabled = true;
        }
        catch (IssueException problem)
        {
            txtMsg.Text = problem.Message + Environment.NewLine +
                "<<<<<<<<<<<<<<< NF-e NÃO AUTORIZADA >>>>>>>>>>>>>>>";
            Messages.Info(problem.Message);
        }
    }

    private void Report(IssueDraft draft)
    {
        var lines = new List<string>(draft.Log)
        {
            $"Destinatário : {draft["dest_xNome"]}  ({draft["dest_UF"]})",
            $"Natureza     : {draft["ide_natOp"]}   Ambiente: {(draft["ide_tpAmb"] == "1" ? "PRODUÇÃO" : "Homologação")}",
            $"Produtos     : {draft["total_vProd"],12}   Frete    : {draft["total_vFrete"],12}",
            $"BC ICMS      : {draft["total_vBC"],12}   ICMS     : {draft["total_vICMS"],12}",
            $"ICMS ST      : {draft["total_vICMSST"],12}   IPI      : {draft["total_vIPI"],12}",
            $"PIS          : {draft["total_vPIS"],12}   COFINS   : {draft["total_vCOFINS"],12}",
            $"IBS          : {draft["total_IBSvIBS"],12}   CBS      : {draft["total_CBSvCBS"],12}",
            $"Desconto     : {draft["total_vDesc"],12}   TOTAL    : {draft["total_vNF"],12}",
            "Parcelas     : " + string.Join("; ", draft.Charges.Select(c => $"{c.DueDate:dd/MM/yyyy} R$ {c.Value}")),
            "",
            "###################  NF-e AUTORIZADA  ###################",
        };
        txtMsg.Lines = [.. lines];

        // Show the verdict, which is the last line.
        txtMsg.SelectionStart = txtMsg.TextLength;
        txtMsg.ScrollToCaret();
    }

    private void Send()
    {
        if (_draft is not { } draft || _source is not { } source)
        {
            return;
        }

        var production = draft["ide_tpAmb"] == "1" ? " de PRODUÇÃO" : "";
        if (!Messages.Confirm($"Gravar a Nota Fiscal{production} {draft.Number} na base de dados?"))
        {
            return;
        }

        try
        {
            _issue.Save(draft, source);
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
            return;
        }

        Forget();
        if (_services.Invoices.Load(draft.AccessKey) is { } document)
        {
            Messages.Info($"NF-e {draft.Number} gravada.");
            Deliver(document, source);
        }

        Reset();
        txtTpNF.Focus();
    }

    // As VB6 EnviarNFe: the text file, then the send folder when the invoice type asks for it.
    private void Deliver(NfeDocument document, IssueSource source)
    {
        var send = NfeExport.Ticked(source.InvoiceType["EnvioRF"]);
        var path = NfeExport.SaveFile(
            this, _services, NfeText.FileName(document.Header), NfeText.Lines(document), toSend: send);
        if (!send || path is null)
        {
            return;
        }

        if (NfeExport.Ticked(source.Config["PreviewDanfe"]))
        {
            new DanfePrinter(Danfe.FromStored(document), source.Company["fLogotipo"]).Preview(this);
            if (!Messages.Confirm(
                "Depois de solicitada a autorização à SEFAZ, a Nota Fiscal não poderá ser modificada.\n\n" +
                "Deseja realmente enviar esta solicitação?"))
            {
                Messages.Info($"A NF-e não foi enviada. O arquivo está em:\n{path}");
                return;
            }
        }

        NfeExport.Send(path, source.Config["pEnvio"], "NF-e");
    }

    private void ViewPreSale()
    {
        if (int.TryParse(txtPedido.Text, out var id) && _services.PreSales.Find(id) is { } preSale)
        {
            new PreSalePrinter(_services, preSale, true).Preview(this);
        }
    }

    private void EditPreSale()
    {
        if (_preSaleId == 0)
        {
            Messages.Info("Selecione uma Pré-venda!");
            return;
        }

        var screen = new PreSaleForm(_services, _preSaleId) { MdiParent = MdiParent };
        Reset();
        screen.Show();
    }

    private sealed class Questions(IWin32Window owner) : IIssueQuestions
    {
        public bool Confirm(string question) => MessageBox.Show(
            owner, question, "Aviso", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

        public string? Ask(string question, string proposal) => Prompts.Text(owner, question, proposal);
    }
}
