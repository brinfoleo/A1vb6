using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>
/// Issues an invoice from a pre-sale (VB6 formFaturamentoNFe): choose the invoice type and the pre-sale,
/// validate, then store. Nothing is sent to SEFAZ from here; the text file is saved where the user chooses.
/// </summary>
internal sealed class NfeIssueForm : Form
{
    private readonly INfeIssueRepository _issue;
    private readonly INfeRepository _invoices;
    private readonly Permissions _permissions;

    private readonly ComboBox _type = new() { Location = new Point(96, 10), Width = 330, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox _preSale = new() { Location = new Point(96, 38), Width = 90, MaxLength = 9 };
    private readonly Label _recipient = new() { Location = new Point(196, 41), Size = new Size(470, 16), UseMnemonic = false };
    private readonly TextBox _number = new() { Location = new Point(96, 66), Width = 90, MaxLength = 9 };
    private readonly DateTimePicker _issued = new() { Location = new Point(262, 66), Width = 100, Format = DateTimePickerFormat.Short };
    private readonly DateTimePicker _leaves = new() { Location = new Point(452, 66), Width = 100, Format = DateTimePickerFormat.Short };
    private readonly TextBox _reference = new() { Location = new Point(96, 94), Width = 330, MaxLength = 44 };
    private readonly TextBox _notes = new() { Location = new Point(96, 122), Size = new Size(570, 70), Multiline = true, ScrollBars = ScrollBars.Vertical };
    private readonly TextBox _messages = new()
    {
        Location = new Point(8, 200), Size = new Size(658, 200), Multiline = true, ReadOnly = true,
        ScrollBars = ScrollBars.Vertical, Font = new Font("Consolas", 8.25F),
    };
    private readonly Button _validate = new() { Text = "&Validar", Location = new Point(436, 408), Size = new Size(110, 30) };
    private readonly Button _store = new() { Text = "&Gravar NF-e", Location = new Point(556, 408), Size = new Size(110, 30), Enabled = false };

    private IssueDraft? _draft;
    private IssueSource? _source;

    public NfeIssueForm(Services services)
    {
        _issue = services.Issue;
        _invoices = services.Invoices;
        _permissions = services.Permissions.For("formFaturamentoNFe");
        Text = "Emissão de Nota Fiscal";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(676, 446);

        Label Caption(string text, int x, int y) => new() { Text = text, Location = new Point(x, y), AutoSize = true };
        Controls.AddRange(
        [
            Caption("Tipo de NF:", 8, 13), _type, Caption("Pré-venda:", 8, 41), _preSale, _recipient,
            Caption("Número NF:", 8, 69), _number, Caption("Emissão:", 208, 69), _issued, Caption("Saída:", 410, 69), _leaves,
            Caption("Chave ref.:", 8, 97), _reference, Caption("Observações:", 8, 125), _notes, _messages, _validate, _store,
        ]);

        foreach (var digits in new[] { _preSale, _number })
        {
            digits.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        }

        _type.SelectedIndexChanged += (_, _) => TypeChosen();
        _preSale.Leave += (_, _) => PreSaleChosen();
        foreach (Control input in new Control[] { _number, _issued, _leaves, _notes, _reference, _preSale, _type })
        {
            input.TextChanged += (_, _) => Forget();
        }

        _issued.ValueChanged += (_, _) => Forget();
        _validate.Click += (_, _) => Check(true);
        _store.Click += (_, _) => Store();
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

        foreach (var type in _issue.InvoiceTypes())
        {
            _type.Items.Add(type);
        }

        _type.DisplayMember = nameof(Core.Customers.LookupItem.Text);
    }

    private int TypeId => (_type.SelectedItem as Core.Customers.LookupItem)?.Id ?? 0;

    private int PreSaleId => int.TryParse(_preSale.Text, out var id) ? id : 0;

    private void Forget()
    {
        _draft = null;
        _store.Enabled = false;
    }

    private void TypeChosen()
    {
        if (_issue.InvoiceType(TypeId) is not { } type)
        {
            return;
        }

        _number.Text = _issue.NextNumber(type).ToString(CultureInfo.InvariantCulture);
        _leaves.Enabled = type["ImprDataSaida"] == "1";
        _reference.Enabled = type["ChaveAcessoRef"] == "1";
        PreSaleChosen();
    }

    private void PreSaleChosen()
    {
        _recipient.Text = "";
        if (TypeId == 0 || PreSaleId == 0)
        {
            return;
        }

        if (_issue.PreSale(PreSaleId) is not { } sale || _issue.InvoiceType(TypeId) is not { } type)
        {
            Messages.Info("Nenhum registro encontrado!");
            return;
        }

        var total = decimal.TryParse(sale["VlTotalPV"], NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;
        _recipient.Text = $"{sale["Cliente"]}  -  R$ {total:#,##0.00}";
        var customer = int.TryParse(sale["IdCliente"], out var id) ? _issue.Customer(id) : null;
        _notes.Text = NfeIssueRules.ProposedNotes(sale, type, customer ?? new NfeRow(new Dictionary<string, string?>()));
    }

    private bool Check(bool report)
    {
        _messages.Clear();
        Forget();
        if (!_permissions.Create)
        {
            Messages.Error("Acesso NEGADO!");
            return false;
        }

        if (TypeId == 0 || PreSaleId == 0 || !int.TryParse(_number.Text, out var number) || number == 0)
        {
            Messages.Info("Informe o tipo de nota, a pré-venda e o número da nota.");
            return false;
        }

        try
        {
            var source = _issue.Source(PreSaleId, TypeId);
            if (source.Config["EmissaoNFesPV"] != "1" && _issue.IsAlreadyInvoiced(PreSaleId))
            {
                throw new IssueException("Pré-venda já possui Nota Fiscal vinculada.");
            }

            var request = new IssueRequest(
                DateOnly.FromDateTime(_issued.Value), DateOnly.FromDateTime(_leaves.Value), DateTime.Now, number,
                _notes.Text, _reference.Text);
            var draft = NfeIssueRules.Build(source, request, new Questions(this));
            if (_issue.NumberExists(source.InvoiceType["Serie"], draft.Number))
            {
                throw new IssueException($"Número de nota fiscal {draft.Number} já cadastrado.");
            }

            (_draft, _source) = (draft, source);
            Report(draft);
            _store.Enabled = true;
            return true;
        }
        catch (IssueException problem)
        {
            _messages.Text = problem.Message + Environment.NewLine + "<<<<<< NF-e NÃO AUTORIZADA >>>>>>";
            if (report)
            {
                Messages.Info(problem.Message);
            }

            return false;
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
            "################### Conferida. Use Gravar NF-e. ###################",
        };
        _messages.Lines = [.. lines];
    }

    private void Store()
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

        _store.Enabled = false;
        _draft = null;
        if (_invoices.Load(draft.AccessKey) is { } document)
        {
            Messages.Info($"NF-e {draft.Number} gravada. Escolha onde salvar o arquivo TXT.");
            NfeExport.Save(this, document);
        }

        _preSale.Clear();
        _recipient.Text = "";
        _notes.Clear();
        TypeChosen();
    }

    private sealed class Questions(IWin32Window owner) : IIssueQuestions
    {
        public bool Confirm(string question) => MessageBox.Show(
            owner, question, "Aviso", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

        public string? Ask(string question, string proposal) => Prompts.Text(owner, question, proposal);
    }
}
