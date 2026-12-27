using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>The VB6 formFaturamentoNFeCancelada: asks SEFAZ to cancel an invoice and shows the protocol.</summary>
internal sealed class CancellationForm : CrudForm
{
    private readonly Services _services;
    private readonly Core.Common.Permissions _rights;
    private readonly TextBox _key = Field(12, 58, 620);
    private readonly Button _find;
    private readonly TextBox _protocol = Field(12, 34, 240);
    private readonly TextBox _date = Field(268, 34, 110);
    private readonly TextBox _time = Field(394, 34, 110);
    private readonly TextBox _reason = new()
    {
        Location = new Point(12, 178), Size = new Size(656, 90), Multiline = true, MaxLength = 255, ReadOnly = true,
    };
    private readonly TextBox _cancellation = Field(12, 300, 656);

    public CancellationForm(Services services)
    {
        _services = services;
        _rights = services.Permissions.For("formFaturamentoNFeCancelada");
        Text = "Faturamento - Cancelamento de NF-e";
        ClientSize = new Size(682, 334);
        _find = Grids.Button("...", 638, 57, PickInvoice, 30);
        _find.Height = 22;
        var authorisation = new GroupBox { Text = "Autorização de Uso", Bounds = new Rectangle(12, 88, 656, 64) };
        Controls.AddRange(
        [
            Grids.Caption("Chave de acesso:", 12, 40), _key, _find,
            authorisation,
            Grids.Caption("Justificativa:", 12, 160), _reason, Grids.Caption("Protocolo de cancelamento:", 12, 282), _cancellation,
        ]);
        authorisation.Controls.AddRange(
        [
            Grids.Caption("Protocolo:", 12, 18), _protocol, Grids.Caption("Data:", 268, 18), _date,
            Grids.Caption("Hora:", 394, 18), _time,
        ]);
        foreach (var box in new[] { _key, _protocol })
        {
            box.KeyDown += (_, e) =>
            {
                if (e.KeyCode == Keys.F3)
                {
                    PickInvoice();
                }
            };
        }

        AddPrintMenu(("NF-e", OnPrint), ("Protocolo de Cancelamento", PrintProtocol));
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }

        HideEditButtons();
        Initialise(_rights);
    }

    private static TextBox Field(int x, int y, int width) => new() { Location = new Point(x, y), Width = width, ReadOnly = true };

    protected override void OnEditingChanged()
    {
        if (_reason is not null)
        {
            _reason.ReadOnly = !IsEditing;
        }
    }

    protected override void OnNew()
    {
        Show(null);
        SetEditing(true);
        PickInvoice();
    }

    protected override void OnCancel()
    {
        Show(null);
        SetEditing(false);
    }

    protected override void OnSearch() => PickInvoice();

    protected override void OnSave() => Guard(() =>
    {
        if (_key.Text == "")
        {
            Messages.Info("Selecione uma Nota Fiscal.");
            return;
        }

        var context = Context();
        if (NfeEvents.WhyNotCancel(context, _reason.Text, DateTime.Now) is { } problem)
        {
            throw new IssueException(problem);
        }

        if (!Messages.Confirm(
            $"Cancelar a NF-e {context.Invoice["ide_nNF"]}? O estoque é estornado e as contas a receber são excluídas."))
        {
            return;
        }

        var file = NfeEvents.Cancellation(context, _reason.Text);
        _services.InvoiceEvents.Cancel(context, _reason.Text);
        SetEditing(false);
        Messages.Info("Cancelamento registrado. Salve o arquivo na pasta de envio do UniNFe para enviá-lo à SEFAZ.");
        Prompts.SaveText(this, file.Name, file.Lines);
    });

    protected override void OnPrint() => Guard(() =>
    {
        if (_key.Text == "")
        {
            Messages.Info("Selecione uma Nota Fiscal.");
            return;
        }

        var document = _services.Invoices.Load(_key.Text, needsCharges: false)
            ?? throw new IssueException("Erro ao localizar a NF-e ou seus itens.");
        var company = _services.Rows.Get("empresas", _services.CompanyId, shared: true);
        new DanfePrinter(document, company?.GetValueOrDefault("fLogotipo") ?? "").Preview(this);
    });

    private void PrintProtocol() => Guard(() =>
    {
        if (_key.Text == "")
        {
            Messages.Info("Selecione uma Nota Fiscal.");
            return;
        }

        var invoice = Context().Invoice;
        if (invoice["canc_nProt"] == "" && invoice["canc_xJust"] == "")
        {
            throw new IssueException("Essa Nota Fiscal não foi cancelada.");
        }

        CancellationProtocolPrinter.Preview(this, invoice);
    });

    private EventContext Context() =>
        _services.InvoiceEvents.Load(_key.Text) ?? throw new IssueException("Registro não encontrado.");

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

    private void PickInvoice()
    {
        var invoices = _services.Table(new TableDefinition("faturamentonfe", ["dest_xNome", "ide_nNF", "IdNFe"]));
        using var search = new SearchForm(invoices.Search);
        if (search.ShowDialog(this) == DialogResult.OK && invoices.FindById(search.SelectedId) is { } found)
        {
            Guard(() =>
            {
                _key.Text = found["IdNFe"];
                Show(Context().Invoice);
            });
        }
    }

    // While asking for a cancellation the reason typed so far is replaced by what the invoice holds.
    private void Show(NfeRow? invoice)
    {
        string Value(string column) => invoice?[column] ?? "";
        (_key.Text, _protocol.Text, _reason.Text) = (Value("IdNFe"), Value("nProt"), Value("canc_xJust"));
        var authorised = Value("dhProt").Replace('T', ' ').Split(' ', 2);
        (_date.Text, _time.Text) = (authorised[0], authorised.Length > 1 ? authorised[1] : "");
        _cancellation.Text = Value("canc_nProt") == "" ? "" : $"{Value("canc_nProt")} - {Value("canc_Status")}";
    }
}
