using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>
/// One payable or receivable title with its settlement, laid out as the VB6 formFinanceiroContasPRCadastro.
/// </summary>
internal sealed partial class TitleForm : RecordForm
{
    private const string Titles = "financeirocontasprcadastro";
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    // The position in the VB6 "Cadastro" list and the table it stands for.
    private static readonly (string Table, string Text)[] Registers =
    [
        ("", "00 - Outros"), ("CLIENTES", "01 - Clientes"), ("FORNECEDORES", "02 - Fornecedores"),
        ("TRANSPORTADORAS", "03 - Transportadora"), ("FUNCIONARIOS", "04 - Funcionario"),
    ];

    private readonly Services _services;
    private readonly Permissions _permissions;
    private readonly int _opening;
    private readonly Dictionary<int, string> _chartCodes = [];
    private NfeRow? _row;
    private bool _loading;

    public TitleForm(Services services, int id = 0) : base(services.Audit)
    {
        (_services, _opening) = (services, id);
        _permissions = services.Permissions.For("formFinanceiroContasPRCadastro");
        InitializeComponent();
        Text = "Contas a Pagar/Receber";
        lblContas.AutoSize = false;
        lblContas.ForeColor = Color.White;
        lblContas.Font = new Font(Font.FontFamily, 18F, FontStyle.Bold);
        lblContas.TextAlign = ContentAlignment.MiddleCenter;
        txtVlCobrado.ReadOnly = true;
        cboNome.DropDownStyle = ComboBoxStyle.DropDown;
        // Without this, Text keeps returning the chosen party after another name is typed over it.
        cboNome.FormattingEnabled = true;
        foreach (var combo in new[]
        {
            cboCadastro, cboNome, cboConta, cboContaQuitacao, cboCentroCustos, cboDocumento, cboPlanoContas, cboBanco,
        })
        {
            combo.DisplayMember = nameof(LookupItem.Text);
        }

        DigitsOnly(txtDiasProtesto);
        Wire();
        AddToolbarButton("clone", "Clonar", Clone, beforeSearch: true);
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }
        Initialise(_permissions);
        ShowKind();
    }

    protected override string RecordKind => "título";

    protected override string DeletionDetails => $"CNPJ: {txtDoc.Text}\nNome: {cboNome.Text}";

    private bool Settled => _row is not null && _row["DataQuitacao"] != "";

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!IsDisposed && _opening != 0)
        {
            ShowRecord(_opening);
        }
    }

    private void Wire()
    {
        optContas_0.CheckedChanged += (_, _) => ShowKind();
        optContas_1.CheckedChanged += (_, _) => ShowKind();
        cboCadastro.DropDown += (_, _) => Keep(cboCadastro, RegisterItems());
        cboConta.DropDown += (_, _) => Keep(cboConta, AccountItems());
        cboContaQuitacao.DropDown += (_, _) => Keep(cboContaQuitacao, AccountItems());
        cboCentroCustos.DropDown += (_, _) => Keep(cboCentroCustos, Numbered(_services.Titles.Lists().CostCentres));
        cboDocumento.DropDown += (_, _) => Keep(cboDocumento, Numbered(_services.Titles.Lists().DocumentTypes));
        cboPlanoContas.DropDown += (_, _) => Keep(cboPlanoContas, ChartItems());
        cboBanco.DropDown += (_, _) => Keep(cboBanco, Numbered(_services.Titles.Lists().Banks));
        cboCadastro.SelectedIndexChanged += (_, _) =>
        {
            if (IsEditing && !_loading)
            {
                cboNome.Items.Clear();
                cboNome.Text = "";
                txtDoc.Clear();
            }
        };
        cboNome.DropDown += (_, _) => FillParties();
        cboNome.SelectedIndexChanged += (_, _) =>
        {
            if (!_loading && cboNome.SelectedItem is LookupItem chosen)
            {
                txtDoc.Text = _services.Titles.PartyTaxId(Table, chosen.Id);
            }
        };
        cboConta.SelectedIndexChanged += (_, _) => AccountChosen();
        chkQuitado.CheckedChanged += (_, _) => SettlementChanged();
        dtpQuitacao.ValueChanged += (_, _) => SettlementChanged();
        foreach (var box in new[] { txtVlDuplicata, txtAcrescimo, txtAbatimento, txtDeducoes, txtMultaMora })
        {
            box.Leave += (_, _) => Recalculate();
        }
    }

    // VB6 writes the kind in large letters on red or blue.
    private void ShowKind()
    {
        (lblContas.Text, lblContas.BackColor) =
            optContas_0.Checked ? ("A PAGAR", Color.Red) :
            optContas_1.Checked ? ("A RECEBER", Color.Blue) : ("", SystemColors.Control);
    }

    private static LookupItem[] RegisterItems() => [.. Registers.Select((r, i) => new LookupItem(i, r.Text))];

    private static IEnumerable<LookupItem> Numbered(IEnumerable<LookupItem> items) =>
        items.Select(i => new LookupItem(i.Id, $"{i.Id:000} - {i.Text}"));

    private IEnumerable<LookupItem> AccountItems() => _services.Rows.Rows("financeiroconta").Select(r =>
    {
        var id = int.Parse(r["Id"], CultureInfo.InvariantCulture);
        return new LookupItem(id, $"{id:000} - {r["Agencia"]}/{r["Conta"]}");
    });

    // The lists give "description (code)"; VB6 shows "id - (code) description".
    private List<LookupItem> ChartItems()
    {
        _chartCodes.Clear();
        return [.. _services.Titles.Lists().Chart.Select(item =>
        {
            var open = item.Text.LastIndexOf('(');
            var code = open >= 0 ? item.Text[(open + 1)..].TrimEnd(')') : "";
            _chartCodes[item.Id] = code;
            var description = open >= 0 ? item.Text[..open].TrimEnd() : item.Text;
            return new LookupItem(item.Id, $"{item.Id:000} - ({code}) {description}");
        })];
    }

    // Selecting the same choice again must not count as the user choosing it.
    private void Keep(ComboBox combo, IEnumerable<LookupItem> items)
    {
        var chosen = Grids.Id(combo);
        var loaded = items.ToList();
        _loading = true;
        try
        {
            combo.Items.Clear();
            combo.Items.AddRange([.. loaded]);
            Grids.Select(combo, chosen);
        }
        finally
        {
            _loading = false;
        }
    }

    private static void Put(ComboBox combo, IEnumerable<LookupItem> items, int id)
    {
        combo.Items.Clear();
        combo.Items.AddRange([.. items]);
        Grids.Select(combo, id);
    }

    private string Table => cboCadastro.SelectedItem is LookupItem item ? Registers[item.Id].Table : "";

    private static int RegisterOf(string table) => table.Trim().ToUpperInvariant() switch
    {
        "CLIENTES" => 1,
        "FORNECEDORES" => 2,
        "TRANSPORTADORAS" => 3,
        "FUNCIONARIOS" or "RHFUNCIONARIOCADASTRO" => 4,
        _ => 0,
    };

    private void FillParties()
    {
        if (cboCadastro.SelectedItem is null)
        {
            Messages.Info("Selecione um tipo de cadastro.");
            return;
        }

        var typed = cboNome.Text;
        var found = _services.Titles.Parties(Table, typed);
        cboNome.Items.Clear();
        cboNome.Items.AddRange([.. found]);
        cboNome.Text = typed;
    }

    // As VB6, the account brings its fine, interest, bank and protest period.
    private void AccountChosen()
    {
        if (!IsEditing || _loading || Grids.Id(cboConta) is var id && id == 0 ||
            _services.Rows.Get("financeiroconta", Grids.Id(cboConta)) is not { } account)
        {
            return;
        }

        txtMulta.Text = account.GetValueOrDefault("Multa") is { Length: > 0 } fine ? fine : "0";
        txtJuros.Text = account.GetValueOrDefault("Juros") is { Length: > 0 } interest ? interest : "0";
        txtDiasProtesto.Text = account.GetValueOrDefault("DiasProtesto") is { Length: > 0 } days ? days : "0";
        var bank = int.TryParse(account.GetValueOrDefault("Banco"), out var code) ? code : 0;
        Put(cboBanco, Numbered(_services.Titles.Lists().Banks), bank);
    }

    // As VB6, settling fills in the fine and interest due on the payment date.
    private void SettlementChanged()
    {
        dtpQuitacao.Enabled = cboContaQuitacao.Enabled = IsEditing && chkQuitado.Checked;
        if (!IsEditing || _loading)
        {
            return;
        }

        try
        {
            var late = chkQuitado.Checked
                ? TitleRules.Late(
                    Number(txtVlDuplicata), Day(dtpVencimento), Day(dtpQuitacao), txtMulta.Text, txtJuros.Text, 0, 0, 0)
                : new LateAmounts(0, 0, 0, 0, 0);
            txtMultaMora.Text = Money(late.Fine + late.Interest);
            if (chkQuitado.Checked && Grids.Id(cboContaQuitacao) == 0)
            {
                Put(cboContaQuitacao, AccountItems(), Grids.Id(cboConta));
            }

            Recalculate();
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }

    private void Recalculate()
    {
        if (!IsEditing || _loading)
        {
            return;
        }

        try
        {
            txtVlCobrado.Text = Money(
                Number(txtVlDuplicata) + Number(txtAcrescimo) + Number(txtMultaMora) - Number(txtAbatimento) -
                Number(txtDeducoes));
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }

    private static string Money(decimal value) => value.ToString("#,##0.00", Brazil);

    private static decimal Stored(string value) =>
        decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    private static decimal Number(TextBox box)
    {
        var text = box.Text.Replace("R$", "").Trim();
        if (text == "")
        {
            return 0;
        }

        return decimal.TryParse(text, NumberStyles.Number, Brazil, out var value)
            ? value
            : throw new IssueException($"Valor inválido: {box.Text}");
    }

    private static DateOnly Day(DateTimePicker picker) => DateOnly.FromDateTime(picker.Value);

    private static void SetDay(DateTimePicker picker, string value) =>
        picker.Value = DateTime.TryParse(value, CultureInfo.InvariantCulture, out var day) ? day : DateTime.Today;

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        Admin.RowForm.Find(
            _services.Rows.Rows(Titles), ["Id", "Nome", "NumDuplicata", "Vencimento", "VlDuplicata"], column, text, mode);

    protected override bool Display(int id)
    {
        if (_services.Titles.Find(id) is not { } row)
        {
            return false;
        }

        int Whole(string column) => int.TryParse(row[column], out var number) ? number : 0;
        _loading = true;
        try
        {
            (_row, CurrentId) = (row, id);
            optContas_0.Checked = row["ContaPR"] == "P";
            optContas_1.Checked = row["ContaPR"] != "P";
            var register = RegisterOf(row["Tabela"]);
            Put(cboCadastro, RegisterItems(), register);
            var party = Whole("idSacado");
            cboNome.Items.Clear();
            if (party != 0)
            {
                Put(cboNome, [new LookupItem(party, row["Nome"])], party);
            }
            else
            {
                cboNome.Text = row["Nome"];
            }

            txtDoc.Text = row["CNPJ"];
            SetDay(dtpEmissao, row["Emissao"]);
            SetDay(dtpVencimento, row["Vencimento"]);
            txtNumFatura.Text = row["NumFatura"];
            txtVlFatura.Text = Money(Stored(row["VlFatura"]));
            txtNumDuplicata.Text = row["NumDuplicata"];
            txtVlDuplicata.Text = Money(Stored(row["VlDuplicata"]));
            txtNossoNumero.Text = row["NossoNumero"];
            txtLinhaDigitavel.Text = row["LinhaDigitavel"];
            txtMulta.Text = row["Multa"];
            txtJuros.Text = row["Juros"];
            txtDiasProtesto.Text = row["DiasProtesto"];
            Put(cboConta, AccountItems(), Whole("Conta"));
            Put(cboCentroCustos, Numbered(_services.Titles.Lists().CostCentres), Whole("CentroCusto"));
            Put(cboDocumento, Numbered(_services.Titles.Lists().DocumentTypes), Whole("TpDocumento"));
            Put(cboPlanoContas, ChartItems(), Whole("PlanoContas"));
            Put(cboBanco, Numbered(_services.Titles.Lists().Banks), Whole("IdBanco"));
            txtAcrescimo.Text = Money(Stored(row["Acrescimo"]));
            txtAbatimento.Text = Money(Stored(row["Abatimento"]));
            txtDeducoes.Text = Money(Stored(row["Deducoes"]));
            txtMultaMora.Text = Money(Stored(row["MultaMora"]));
            txtVlCobrado.Text = Money(Stored(row["VlCobrado"]));
            txtObs.Text = row["Obs"];
            chkQuitado.Checked = row["DataQuitacao"] != "";
            SetDay(dtpQuitacao, row["DataQuitacao"]);
            Put(cboContaQuitacao, AccountItems(), Whole("IdContaQuitacao"));
        }
        finally
        {
            _loading = false;
        }

        return true;
    }

    // What the base class does not clear.
    private void Reset()
    {
        _loading = true;
        _row = null;
        optContas_0.Checked = optContas_1.Checked = false;
        dtpEmissao.Value = dtpVencimento.Value = dtpQuitacao.Value = DateTime.Today;
        _loading = false;
        ShowKind();
    }

    protected override void Prepare()
    {
        Reset();
        _loading = true;
        optContas_1.Checked = true;
        Put(cboCadastro, RegisterItems(), 1);
        _loading = false;
        txtDoc.Enabled = true;
    }

    protected override void OnSearch()
    {
        base.OnSearch();
        if (CurrentId == 0)
        {
            Reset();
        }
    }

    protected override void OnCancel()
    {
        base.OnCancel();
        Reset();
    }

    protected override void OnEdit()
    {
        if (CurrentId != 0 && Settled && !Messages.Confirm(
            "Documento já esta QUITADO!\nA reabertura gerará um estorno no movimento da conta na qual foi feito o " +
            "lançamento de quitação.\n\nDeseja reabrir e alterar assim mesmo?"))
        {
            return;
        }

        base.OnEdit();
    }

    protected override void OnDelete()
    {
        if (CurrentId != 0 && Settled)
        {
            Messages.Info("Título quitado. Retire a quitação antes de excluir.");
            return;
        }

        base.OnDelete();
        if (CurrentId == 0)
        {
            Reset();
        }
    }

    protected override void DeleteRecord(int id) => _services.Titles.Delete(id);

    // The copy is open: unlike VB6, the settlement of the original is left alone.
    private void Clone()
    {
        if (CurrentId == 0)
        {
            Messages.Info("Selecione um Registro.");
            return;
        }

        if (!_permissions.Create)
        {
            Messages.Error("Acesso NEGADO!");
            return;
        }

        if (!Messages.Confirm("Deseja realmente CLONAR esta fatura?"))
        {
            return;
        }

        _loading = true;
        (_row, CurrentId) = (null, 0);
        chkQuitado.Checked = false;
        txtMultaMora.Text = Money(0);
        _loading = false;
        SetEditing(true);
        Recalculate();
    }

    protected override void OnPrint()
    {
        if (CurrentId == 0)
        {
            return;
        }

        try
        {
            TitleDocuments.Print(this, _services, CurrentId, DateOnly.FromDateTime(DateTime.Today));
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }

    protected override bool TrySave()
    {
        try
        {
            var chart = Grids.Id(cboPlanoContas);
            // The stored spelling of the register is kept while it is the same one.
            var table = _row is not null && Grids.Id(cboCadastro) == RegisterOf(_row["Tabela"]) ? _row["Tabela"] : Table;
            var title = new TitleData
            {
                Id = CurrentId,
                Payable = optContas_0.Checked,
                Issued = Day(dtpEmissao),
                Due = Day(dtpVencimento),
                InvoiceNumber = txtNumFatura.Text,
                InvoiceValue = Number(txtVlFatura),
                Number = txtNumDuplicata.Text,
                Value = Number(txtVlDuplicata),
                PartyTable = table,
                // A name typed over the chosen one is no longer linked to its record.
                PartyId = table != "" && cboNome.SelectedItem is LookupItem party && party.Text == cboNome.Text
                    ? party.Id : 0,
                PartyName = cboNome.Text,
                PartyTaxId = txtDoc.Text,
                AccountId = Grids.Id(cboConta),
                CostCentreId = Grids.Id(cboCentroCustos),
                DocumentTypeId = Grids.Id(cboDocumento),
                ChartId = chart,
                ChartCode = _chartCodes.GetValueOrDefault(chart, ""),
                DigitableLine = txtLinhaDigitavel.Text,
                BankNumber = txtNossoNumero.Text,
                Fine = txtMulta.Text,
                Interest = txtJuros.Text,
                ProtestDays = int.TryParse(txtDiasProtesto.Text, out var days) ? days : 0,
                BankId = Grids.Id(cboBanco),
                Addition = Number(txtAcrescimo),
                Rebate = Number(txtAbatimento),
                Deduction = Number(txtDeducoes),
                LateCharges = Number(txtMultaMora),
                Notes = txtObs.Text,
                SettledOn = chkQuitado.Checked ? Day(dtpQuitacao) : null,
                SettlementAccountId = Grids.Id(cboContaQuitacao),
            };
            CurrentId = _services.Titles.Save(title with { Charged = TitleRules.Charged(title) });
            return true;
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
            return false;
        }
    }

    protected override void OnEditingChanged()
    {
        base.OnEditingChanged();
        optContas_0.Enabled = optContas_1.Enabled = IsEditing;
        dtpEmissao.Enabled = dtpVencimento.Enabled = IsEditing;
        dtpQuitacao.Enabled = cboContaQuitacao.Enabled = IsEditing && chkQuitado.Checked;
    }
}
