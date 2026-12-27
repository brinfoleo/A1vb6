using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Core.Registers;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>The VB6 formFaturamentoNFeCartaCorrecao: the correction letters of the authorised invoices.</summary>
internal sealed class CorrectionForm : CrudForm
{
    private static readonly TableDefinition Letters =
        new("faturamentonfecartacorrecao", ["Nome", "Doc", "ChvNFe", "nProt", "dEmi", "nNF", "Correcao"]);

    private readonly Services _services;
    private readonly TextBox _number = new() { Location = new Point(160, 40), Width = 80 };
    private readonly TextBox _key = Field(160, 66, 330);
    private readonly Button _find;
    private readonly TextBox _protocol = Field(160, 92, 200);
    private readonly TextBox _name = Field(160, 118, 360);
    private readonly TextBox _document = Field(160, 144, 200);
    private readonly TextBox _issued = Field(160, 170, 90);
    private readonly TextBox _invoiceNumber = Field(160, 196, 90);
    private readonly TextBox _text = new()
    {
        Location = new Point(16, 246), Size = new Size(688, 130), Multiline = true, ScrollBars = ScrollBars.Vertical,
        MaxLength = 1000, ReadOnly = true,
    };
    private int _id;

    public CorrectionForm(Services services)
    {
        _services = services;
        Text = "Faturamento - Carta de Correção";
        ClientSize = new Size(720, 392);
        _find = Grids.Button("...", 496, 65, PickInvoice, 30);
        _find.Height = 22;
        Controls.AddRange(
        [
            Grids.Caption("Número:", 16, 43), _number, Grids.Caption("Chave de Acesso:", 16, 69), _key, _find,
            Grids.Caption("Protocolo de Autorização:", 16, 95), _protocol, Grids.Caption("Nome:", 16, 121), _name,
            Grids.Caption("CNPJ/CPF:", 16, 147), _document, Grids.Caption("Data:", 16, 173), _issued,
            Grids.Caption("Num. Nota Fiscal:", 16, 199), _invoiceNumber, Grids.Caption("Correção:", 16, 228), _text,
        ]);
        _key.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.F3 && IsEditing)
            {
                PickInvoice();
            }
        };
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }

        Initialise(services.Permissions.For("formFaturamentoNFeCartaCorrecao"));
    }

    private static TextBox Field(int x, int y, int width) => new() { Location = new Point(x, y), Width = width, ReadOnly = true };

    protected override void OnEditingChanged()
    {
        if (_text is null)
        {
            return;
        }

        _number.ReadOnly = IsEditing;
        _text.ReadOnly = !IsEditing;
        _find.Enabled = IsEditing;
    }

    // Enter loads the letter of the number typed, and starts a new line in the correction text.
    protected override bool OnEnter()
    {
        if (FocusedControl() == _number && !IsEditing && int.TryParse(_number.Text, out var number))
        {
            Guard(() => Show(_services.Table(Letters).FindById(number)
                ?? throw new IssueException($"Erro ao localizar o registro n. {number}.")));
            return true;
        }

        if (FocusedControl() != _text || !IsEditing)
        {
            return false;
        }

        _text.SelectedText = Environment.NewLine;
        return true;
    }

    protected override void OnNew()
    {
        Show(null);
        SetEditing(true);
    }

    protected override void OnEdit()
    {
        if (Selected())
        {
            SetEditing(true);
        }
    }

    protected override void OnCancel()
    {
        Show(_id == 0 ? null : _services.Table(Letters).FindById(_id));
        SetEditing(false);
    }

    protected override void OnSearch()
    {
        using var search = new SearchForm(_services.Table(Letters).Search);
        if (search.ShowDialog(this) == DialogResult.OK)
        {
            Show(_services.Table(Letters).FindById(search.SelectedId));
        }
    }

    protected override void OnDelete()
    {
        if (Selected() && Messages.Confirm(
            $"Deseja realmente EXCLUIR este registro?\n\nCarta de Correção: {_id}\nNota Fiscal: {_invoiceNumber.Text}\nNome: {_name.Text}"))
        {
            _services.Table(Letters).Delete(_id);
            Show(null);
        }
    }

    protected override void OnSave() => Guard(() =>
    {
        if (_key.Text == "")
        {
            Messages.Info("Favor informar a chave de acesso da NF-e.");
            return;
        }

        if (_text.Text.Trim().Length < 15)
        {
            Messages.Info("Tamanho mínimo de 15 caracteres.");
            return;
        }

        var context = _services.InvoiceEvents.Load(_key.Text)
            ?? throw new IssueException("NF-e não encontrada.");
        if (context.Invoice["nProt"].Trim() == "")
        {
            throw new IssueException("A carta de correção só é possível em NF-e autorizada.");
        }

        var letter = Read();
        var letters = _services.Table(Letters);
        if (_id == 0)
        {
            _id = letters.Insert(letter);
        }
        else
        {
            letter.Id = _id;
            letters.Update(letter);
        }

        _number.Text = _id.ToString(CultureInfo.InvariantCulture);
        SetEditing(false);
        var file = NfeEvents.Correction(context, _id, _text.Text);
        Messages.Info("Carta de correção gravada. Salve o arquivo na pasta de envio do UniNFe para enviá-la à SEFAZ.");
        Prompts.SaveText(this, file.Name, file.Lines);
    });

    protected override void OnPrint() => Guard(() =>
    {
        if (!Selected())
        {
            return;
        }

        var company = _services.Rows.Get("empresas", _services.CompanyId, shared: true);
        var letter = Read();
        letter.Id = _id;
        CorrectionLetterPrinter.Preview(
            this, letter, company?.GetValueOrDefault("Nome") ?? "", company?.GetValueOrDefault("CNPJ") ?? "",
            company?.GetValueOrDefault("Mun") ?? "");
    });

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

    private bool Selected()
    {
        if (_id == 0)
        {
            Messages.Info("Selecione um Registro.");
        }

        return _id != 0;
    }

    // The invoice the letter corrects, as F3 does in VB6.
    private void PickInvoice()
    {
        var invoices = _services.Table(new TableDefinition("faturamentonfe", ["dest_xNome", "ide_nNF", "IdNFe"]));
        using var search = new SearchForm(invoices.Search);
        if (search.ShowDialog(this) != DialogResult.OK || invoices.FindById(search.SelectedId) is not { } found)
        {
            return;
        }

        Guard(() => Fill(found["IdNFe"]));
    }

    private void Fill(string accessKey)
    {
        var invoice = (_services.InvoiceEvents.Load(accessKey)
            ?? throw new IssueException("Registro não encontrado.")).Invoice;
        (_key.Text, _protocol.Text, _name.Text) = (accessKey, invoice["nProt"], invoice["dest_xNome"]);
        (_document.Text, _invoiceNumber.Text) = (invoice["dest_CNPJ"], invoice["ide_nNF"]);
        _issued.Text = Day(invoice["ide_dEmi"]);
    }

    private static string Day(string stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            : stored;

    private void Show(Row? letter)
    {
        string Value(string column) => letter?[column] ?? "";
        _id = letter?.Id ?? 0;
        _number.Text = _id == 0 ? "" : _id.ToString(CultureInfo.InvariantCulture);
        (_key.Text, _protocol.Text, _name.Text) = (Value("ChvNFe"), Value("nProt"), Value("Nome"));
        (_document.Text, _invoiceNumber.Text, _issued.Text) = (Value("Doc"), Value("nNF"), Day(Value("dEmi")));
        _text.Text = Value("Correcao").ReplaceLineEndings();
    }

    private Row Read()
    {
        var issued = DateTime.TryParseExact(_issued.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var day)
            ? day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : _issued.Text;
        return new Row
        {
            ["Nome"] = _name.Text, ["Doc"] = _document.Text, ["ChvNFe"] = _key.Text, ["nProt"] = _protocol.Text,
            ["dEmi"] = issued, ["nNF"] = _invoiceNumber.Text, ["Correcao"] = _text.Text.Trim(),
        };
    }
}
