using System.Globalization;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>One payable or receivable title, with its settlement (VB6 formFinanceiroContasPRCadastro).</summary>
internal sealed class TitleForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");
    private static readonly string[] Tables = ["CLIENTES", "FORNECEDORES", "TRANSPORTADORAS", "FUNCIONARIOS", ""];

    private readonly ITitleRepository _titles;
    private readonly int _id;
    private readonly TitleData _loaded;

    private readonly RadioButton _payable = new() { Text = "Conta a Pagar", Location = new Point(10, 8), AutoSize = true };
    private readonly RadioButton _receivable = new() { Text = "Conta a Receber", Location = new Point(130, 8), AutoSize = true, Checked = true };
    private readonly DateTimePicker _issued = Date(110, 36);
    private readonly DateTimePicker _due = Date(470, 36);
    private readonly TextBox _invoice = Box(110, 62, 120);
    private readonly TextBox _invoiceValue = Box(470, 62, 100);
    private readonly TextBox _number = Box(110, 88, 120);
    private readonly TextBox _value = Box(470, 88, 100);
    private readonly ComboBox _table = new() { Location = new Point(110, 114), Width = 140, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly ComboBox _party = new() { Location = new Point(256, 114), Width = 314 };
    private readonly TextBox _taxId = Box(110, 140, 140);
    private readonly ComboBox _type = Grids.Combo(new Point(110, 166), 190);
    private readonly ComboBox _account = Grids.Combo(new Point(380, 166), 190);
    private readonly ComboBox _centre = Grids.Combo(new Point(110, 192), 190);
    private readonly ComboBox _chart = Grids.Combo(new Point(380, 192), 190);
    private readonly ComboBox _bank = Grids.Combo(new Point(110, 218), 190);
    private readonly TextBox _bankNumber = Box(380, 218, 190);
    private readonly TextBox _line = Box(110, 244, 460);
    private readonly TextBox _fine = Box(110, 270, 60);
    private readonly TextBox _interest = Box(260, 270, 60);
    private readonly TextBox _protest = Box(470, 270, 60);
    private readonly TextBox _addition = Box(110, 296, 100);
    private readonly TextBox _rebate = Box(380, 296, 100);
    private readonly TextBox _deduction = Box(110, 322, 100);
    private readonly TextBox _late = Box(380, 322, 100);
    private readonly TextBox _charged = new() { Location = new Point(110, 348), Width = 100, ReadOnly = true };
    private readonly TextBox _notes = new() { Location = new Point(110, 374), Size = new Size(460, 50), Multiline = true };
    private readonly CheckBox _settled = new() { Text = "Quitado", Location = new Point(10, 434), AutoSize = true };
    private readonly DateTimePicker _settledOn = Date(150, 432);
    private readonly ComboBox _settlementAccount = Grids.Combo(new Point(380, 432), 190);

    public TitleForm(ITitleRepository titles, TitleData title)
    {
        (_titles, _id, _loaded) = (titles, title.Id, title);
        Text = title.Id == 0 ? "Contas a Pagar/Receber - Novo" : $"Contas a Pagar/Receber - {title.Id}";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(584, 506);

        Label C(string text, int x, int y) => Grids.Caption(text, x, y);
        Controls.AddRange(
        [
            _payable, _receivable, C("Emissão:", 10, 40), _issued, C("Vencimento:", 390, 40), _due,
            C("Nº da fatura:", 10, 65), _invoice, C("Valor fatura:", 390, 65), _invoiceValue,
            C("Nº duplicata:", 10, 91), _number, C("Valor:", 390, 91), _value,
            C("Sacado/Cedente:", 10, 117), _table, _party, C("CNPJ/CPF:", 10, 143), _taxId,
            C("Documento:", 10, 169), _type, C("Conta:", 320, 169), _account,
            C("Centro custos:", 10, 195), _centre, C("Plano:", 320, 195), _chart,
            C("Banco:", 10, 221), _bank, C("Nosso nº:", 320, 221), _bankNumber,
            C("Linha digitável:", 10, 247), _line,
            C("Multa (mês) %:", 10, 273), _fine, C("Juros (dia) %:", 180, 273), _interest, C("Protesto (dias):", 380, 273), _protest,
            C("Acréscimos (+):", 10, 299), _addition, C("Abatimento (-):", 290, 299), _rebate,
            C("Deduções (-):", 10, 325), _deduction, C("Mora/Multa (+):", 290, 325), _late,
            C("Valor cobrado:", 10, 351), _charged, C("Observações:", 10, 377), _notes,
            _settled, C("Pagamento:", 85, 436), _settledOn, C("Conta:", 320, 436), _settlementAccount,
        ]);
        var save = Grids.Button("&Salvar", 370, 468, Save);
        var cancel = Grids.Button("&Cancelar", 476, 468, Close);
        Controls.AddRange([save, cancel]);
        CancelButton = cancel;

        _table.Items.AddRange(["Clientes", "Fornecedores", "Transportadoras", "Funcionários", "(sem cadastro)"]);
        var lists = titles.Lists();
        Grids.Fill(_type, lists.DocumentTypes);
        Grids.Fill(_account, lists.Accounts);
        Grids.Fill(_settlementAccount, lists.Accounts);
        Grids.Fill(_centre, lists.CostCentres);
        Grids.Fill(_chart, lists.Chart);
        Grids.Fill(_bank, lists.Banks);
        Show(title);

        _table.SelectedIndexChanged += (_, _) =>
        {
            _party.Items.Clear();
            _party.Text = "";
            _taxId.Clear();
        };
        _party.DropDown += (_, _) => FillParties();
        _party.SelectedIndexChanged += (_, _) =>
        {
            if (_party.SelectedItem is LookupItem chosen)
            {
                _taxId.Text = _titles.PartyTaxId(Table, chosen.Id);
            }
        };
        foreach (var box in new[] { _value, _addition, _rebate, _deduction, _late })
        {
            box.Leave += (_, _) => Recalculate();
        }

        _settled.CheckedChanged += (_, _) => SettlementChanged();
        _settledOn.ValueChanged += (_, _) => SettlementChanged();
    }

    private string Table => _table.SelectedIndex < 0 ? "" : Tables[_table.SelectedIndex];

    private static DateTimePicker Date(int x, int y) => new() { Location = new Point(x, y), Width = 100, Format = DateTimePickerFormat.Short };

    private static TextBox Box(int x, int y, int width) => new() { Location = new Point(x, y), Width = width };

    private static string Money(decimal value) => value.ToString("#,##0.00", Brazil);

    private static decimal Number(TextBox box)
    {
        var text = box.Text.Trim();
        if (text == "")
        {
            return 0;
        }

        return decimal.TryParse(text, NumberStyles.Number, Brazil, out var value)
            ? value
            : throw new IssueException($"Valor inválido: {text}");
    }

    private static int PartyIndex(string table) => table.Trim().ToUpperInvariant() switch
    {
        "CLIENTES" => 0,
        "FORNECEDORES" => 1,
        "TRANSPORTADORAS" => 2,
        "FUNCIONARIOS" or "RHFUNCIONARIOCADASTRO" => 3,
        _ => 4,
    };

    private void Show(TitleData t)
    {
        _payable.Checked = t.Payable;
        _receivable.Checked = !t.Payable;
        _issued.Value = t.Issued.ToDateTime(TimeOnly.MinValue);
        _due.Value = t.Due.ToDateTime(TimeOnly.MinValue);
        _invoice.Text = t.InvoiceNumber;
        _invoiceValue.Text = Money(t.InvoiceValue);
        _number.Text = t.Number;
        _value.Text = Money(t.Value);
        _table.SelectedIndex = t.Id == 0 ? 0 : PartyIndex(t.PartyTable);
        if (t.PartyId != 0)
        {
            var item = new LookupItem(t.PartyId, t.PartyName);
            _party.DisplayMember = nameof(LookupItem.Text);
            _party.Items.Add(item);
            _party.SelectedItem = item;
        }
        else
        {
            _party.Text = t.PartyName;
        }

        _taxId.Text = t.PartyTaxId;
        Grids.Select(_type, t.DocumentTypeId);
        Grids.Select(_account, t.AccountId);
        Grids.Select(_centre, t.CostCentreId);
        Grids.Select(_chart, t.ChartId);
        Grids.Select(_bank, t.BankId);
        Grids.Select(_settlementAccount, t.SettlementAccountId);
        _bankNumber.Text = t.BankNumber;
        _line.Text = t.DigitableLine;
        _fine.Text = t.Fine;
        _interest.Text = t.Interest;
        _protest.Text = t.ProtestDays.ToString(CultureInfo.InvariantCulture);
        _addition.Text = Money(t.Addition);
        _rebate.Text = Money(t.Rebate);
        _deduction.Text = Money(t.Deduction);
        _late.Text = Money(t.LateCharges);
        _charged.Text = Money(t.Id == 0 ? t.Value : t.Charged);
        _notes.Text = t.Notes;
        _settled.Checked = t.SettledOn is not null;
        _settledOn.Value = (t.SettledOn ?? DateOnly.FromDateTime(DateTime.Today)).ToDateTime(TimeOnly.MinValue);
        _settledOn.Enabled = _settlementAccount.Enabled = _settled.Checked;
    }

    private void FillParties()
    {
        var typed = _party.Text;
        var found = _titles.Parties(Table, typed);
        _party.Items.Clear();
        _party.DisplayMember = nameof(LookupItem.Text);
        foreach (var item in found)
        {
            _party.Items.Add(item);
        }

        _party.Text = typed;
    }

    // As VB6, settling fills in the fine and interest due on the payment date.
    private void SettlementChanged()
    {
        _settledOn.Enabled = _settlementAccount.Enabled = _settled.Checked;
        try
        {
            if (_settled.Checked)
            {
                var late = TitleRules.Late(
                    Number(_value), DateOnly.FromDateTime(_due.Value), DateOnly.FromDateTime(_settledOn.Value),
                    _fine.Text, _interest.Text, 0, 0, 0);
                _late.Text = Money(late.Fine + late.Interest);
                if (_settlementAccount.SelectedIndex <= 0)
                {
                    Grids.Select(_settlementAccount, Grids.Id(_account));
                }
            }
            else
            {
                _late.Text = Money(0);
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
        try
        {
            _charged.Text = Money(Number(_value) + Number(_addition) + Number(_late) - Number(_rebate) - Number(_deduction));
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }

    private void Save()
    {
        try
        {
            var chart = (_chart.SelectedItem as LookupItem)?.Text ?? "";
            var open = chart.LastIndexOf('(');
            var table = _table.SelectedIndex == PartyIndex(_loaded.PartyTable) && _loaded.Id != 0
                ? _loaded.PartyTable
                : Table;
            var title = new TitleData
            {
                Id = _id,
                Payable = _payable.Checked,
                Issued = DateOnly.FromDateTime(_issued.Value),
                Due = DateOnly.FromDateTime(_due.Value),
                InvoiceNumber = _invoice.Text,
                InvoiceValue = Number(_invoiceValue),
                Number = _number.Text,
                Value = Number(_value),
                PartyTable = table,
                PartyId = table == "" ? 0 : (_party.SelectedItem as LookupItem)?.Id ?? 0,
                PartyName = _party.Text,
                PartyTaxId = _taxId.Text,
                AccountId = Grids.Id(_account),
                CostCentreId = Grids.Id(_centre),
                DocumentTypeId = Grids.Id(_type),
                ChartId = Grids.Id(_chart),
                ChartCode = open >= 0 ? chart[(open + 1)..].TrimEnd(')') : "",
                DigitableLine = _line.Text,
                BankNumber = _bankNumber.Text,
                Fine = _fine.Text,
                Interest = _interest.Text,
                ProtestDays = int.TryParse(_protest.Text, out var days) ? days : 0,
                BankId = Grids.Id(_bank),
                Addition = Number(_addition),
                Rebate = Number(_rebate),
                Deduction = Number(_deduction),
                LateCharges = Number(_late),
                Notes = _notes.Text,
                SettledOn = _settled.Checked ? DateOnly.FromDateTime(_settledOn.Value) : null,
                SettlementAccountId = Grids.Id(_settlementAccount),
            };
            _titles.Save(title with { Charged = TitleRules.Charged(title) });
            DialogResult = DialogResult.OK;
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }
}
