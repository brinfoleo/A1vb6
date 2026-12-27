using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>Recurring payables and receivables, migrated from the VB6 formFinanceiroContasPRFixa.</summary>
internal sealed partial class RecurringForm : RowForm
{
    /// <summary>The registers a payer or payee can come from: stored name, table and tax number column.</summary>
    private static readonly (string Code, string Text, string Table, string TaxId)[] Registers =
    [
        ("", "00 - Outros", "", ""),
        ("Clientes", "01 - Clientes", "clientes", "Doc"),
        ("Fornecedores", "02 - Fornecedores", "fornecedores", "Doc"),
        ("Transportadoras", "03 - Transportadora", "transportadoras", "CNPJ"),
        ("RHFuncionarioCadastro", "04 - Funcionario", "rhfuncionariocadastro", "CPF"),
    ];

    private readonly CheckBox[] _months;
    private string _partyId = "0";

    public RecurringForm(Services services) : base(services, "financeirocontasprfixa")
    {
        InitializeComponent();
        _months =
        [
            chkMes_0, chkMes_1, chkMes_2, chkMes_3, chkMes_4, chkMes_5,
            chkMes_6, chkMes_7, chkMes_8, chkMes_9, chkMes_10, chkMes_11,
        ];
        MapFields(
            (txtDia, "VencDia"), (txtDoc, "CNPJ"), (cboCadastro, "Tabela"), (cboCentroCustos, "CentroCusto"),
            (cboDocumento, "TpDocumento"), (dtpvInicial, "VencInicial"), (dtpvFinal, "VencFinal"));
        // Two lines, as VB6 wraps it.
        chkAntSabDom.AutoSize = false;
        chkAntSabDom.Size = new Size(108, 30);
        // VB6 picks only the month and the year.
        foreach (var month in new[] { dtpvInicial, dtpvFinal })
        {
            month.Format = DateTimePickerFormat.Custom;
            month.CustomFormat = "MM/yyyy";
        }

        Unmap([txtID, .. _months]);
        DigitsOnly(txtID, txtDoc, txtDia);
        ConfigureCombos();
        ConfigureValue();
        BindTaxId(txtID);
        foreach (Control box in new Control[] { txtDoc, cboNome })
        {
            box.KeyDown += (_, e) =>
            {
                if (e.KeyCode == Keys.F3 && IsEditing)
                {
                    SearchParty();
                }
            };
        }

        AddToolbarButton("listing", "Imprimir Listagem Geral", Messages.NotMigrated, beforeSearch: true);
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }
        // Not on the VB6 screen, which only creates the titles at sign-in.
        AddToolbarButton("refresh", "Gerar mês atual", Generate);
        Initialise(services.Permissions.For("formFinanceiroContasPRFixa"));
    }

    protected override string RecordKind => "título fixo";

    protected override string DeletionDetails => $"ID: {CurrentId}\nDescrição: {txtDescricao.Text}";

    protected override bool IsRaw(string column) => column is "VencInicial" or "VencFinal" or "Tabela";

    protected override void Prepare()
    {
        txtID.Enabled = false;
        _partyId = "0";
        optTpLanc_0.Checked = optTpLanc_1.Checked = false;
        dtpvInicial.Value = DateTime.Today;
        dtpvFinal.Value = DateTime.Today.AddDays(30);
    }

    protected override int? FindIdByTaxId(string taxId) =>
        int.TryParse(taxId, out var id) && Services.Rows.Get(TableName, id) is not null ? id : null;

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        Find(Services.Rows.Rows(TableName, "Descricao"), ["Id", "Descricao", "Nome"], column, text, mode);

    protected override bool OnEnter()
    {
        if (IsEditing && FocusedControl() == txtDoc && Register() is { Table: not "" } register)
        {
            var party = Services.Rows.Rows(register.Table)
                .FirstOrDefault(r => r.GetValueOrDefault(register.TaxId) == txtDoc.Text.Trim());
            if (party is not null)
            {
                ShowParty(register.TaxId, party);
            }
        }

        return base.OnEnter();
    }

    protected override string ReadField(Control control)
    {
        if (control == txtvFatura)
        {
            // Stored as VB6 does, with a dot and two decimals.
            return txtvFatura.Text.Trim() != "" && MoneyText.TryParse(txtvFatura.Text, out var value)
                ? value.ToString("0.00", CultureInfo.InvariantCulture)
                : txtvFatura.Text.Trim();
        }

        if (control == dtpvInicial || control == dtpvFinal)
        {
            // The period runs from the first day of the first month to the last day of the last one.
            var date = ((DateTimePicker)control).Value;
            var day = control == dtpvInicial ? 1 : DateTime.DaysInMonth(date.Year, date.Month);
            return new DateTime(date.Year, date.Month, day).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        return base.ReadField(control);
    }

    protected override void ShowField(Control control, string value)
    {
        base.ShowField(control, value);
        if (control == txtvFatura && value != "" && MoneyText.TryParse(value, out var amount))
        {
            txtvFatura.Text = MoneyText.Format(amount);
        }
    }

    protected override void AddValues(IDictionary<string, string> values)
    {
        values["ContaPR"] = optTpLanc_0.Checked ? "P" : optTpLanc_1.Checked ? "R" : "";
        values["Meses"] = string.Concat(
            Enumerable.Range(1, 12).Where(m => _months[m - 1].Checked).Select(m => $"/{m:00}"));
        values["idSacado"] = _partyId;
    }

    protected override void ShowValues(IReadOnlyDictionary<string, string> row)
    {
        txtID.Text = row["Id"];
        optTpLanc_0.Checked = row.GetValueOrDefault("ContaPR") == "P";
        optTpLanc_1.Checked = !optTpLanc_0.Checked;
        for (var month = 1; month <= 12; month++)
        {
            _months[month - 1].Checked = A1.Core.Finance.RecurringRules.RunsIn(row.GetValueOrDefault("Meses") ?? "", month);
        }

        _partyId = row.GetValueOrDefault("idSacado") is { Length: > 0 } party ? party : "0";
    }

    protected override string? Problem() =>
        txtDescricao.Text.Trim() == "" ? "O campo DESCRICAO não é valido!" :
        !optTpLanc_0.Checked && !optTpLanc_1.Checked ? "O campo A PAGAR / A RECEBER não é valido!" :
        txtnFatura.Text.Trim() == "" ? "O campo FATURA não é valido!" :
        !MoneyText.TryParse(txtvFatura.Text, out var value) || value <= 0 ? "O campo VALOR não é valido!" :
        cboNome.Text.Trim() == "" ? "O campo NOME não é valido!" :
        !int.TryParse(txtDia.Text, out var day) || day is < 1 or > 31 ? "Dia do vencimento invalido!" :
        !_months.Any(m => m.Checked) ? "Selecione ao menos um mês." : null;

    private (string Code, string Text, string Table, string TaxId) Register()
    {
        var code = ReadField(cboCadastro);
        return Registers.FirstOrDefault(r => r.Code.Equals(code, StringComparison.OrdinalIgnoreCase), Registers[0]);
    }

    private void ConfigureCombos()
    {
        SetChoices(cboCadastro, [.. Registers.Select(r => (r.Code, r.Text))]);
        cboCadastro.SelectionChangeCommitted += (_, _) =>
        {
            _partyId = "0";
            cboNome.Items.Clear();
            cboNome.Text = "";
            txtDoc.Clear();
        };
        SetChoices(cboCentroCustos, () => Numbered(Services.Lookups.CostCentres()));
        SetChoices(cboDocumento, () => Numbered(Services.Lookups.DocumentTypes()));
        SetChoices(cboPlanoContas, () => Numbered(Services.Lookups.Accounts()));
        cboNome.DropDown += (_, _) => ListParties();
        cboNome.SelectionChangeCommitted += (_, _) =>
        {
            if (cboNome.SelectedItem is Choice chosen && Register() is { Table: not "" } register
                && Services.Rows.Get(register.Table, int.Parse(chosen.Code, CultureInfo.InvariantCulture)) is { } party)
            {
                // Run afterwards, or the combo box puts the list text back.
                BeginInvoke(() => ShowParty(register.TaxId, party));
            }
        };
    }

    private void ListParties()
    {
        var register = Register();
        if (register.Table == "")
        {
            return;
        }

        var typed = cboNome.Text;
        cboNome.Items.Clear();
        cboNome.Items.AddRange(
        [
            .. Services.Rows.Rows(register.Table, "xNome")
                .Where(r => (r.GetValueOrDefault("xNome") ?? "").StartsWith(typed, StringComparison.OrdinalIgnoreCase))
                .Select(r => (object)new Choice(r["Id"], $"{r["Id"].PadLeft(5, '0')} - {r["xNome"]}")),
        ]);
        cboNome.Text = typed;
    }

    private void SearchParty()
    {
        var register = Register();
        if (register.Table == "")
        {
            return;
        }

        using var search = new SearchForm((column, text, mode) =>
            Find(Services.Rows.Rows(register.Table, "xNome"), ["Id", "xNome", register.TaxId], column, text, mode));
        if (search.ShowDialog(this) == DialogResult.OK
            && Services.Rows.Get(register.Table, search.SelectedId) is { } party)
        {
            ShowParty(register.TaxId, party);
        }
    }

    private void ShowParty(string taxIdColumn, IReadOnlyDictionary<string, string> party)
    {
        _partyId = party["Id"];
        cboNome.Text = party.GetValueOrDefault("xNome") ?? "";
        txtDoc.Text = party.GetValueOrDefault(taxIdColumn) ?? "";
    }

    private void ConfigureValue()
    {
        txtvFatura.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar)
            && e.KeyChar is not (',' or '.');
        txtvFatura.Leave += (_, _) =>
        {
            if (txtvFatura.Text.Trim() != "" && MoneyText.TryParse(txtvFatura.Text, out var value))
            {
                txtvFatura.Text = MoneyText.Format(value);
            }
        };
    }

    private void Generate()
    {
        var created = Services.Recurring.Generate(DateOnly.FromDateTime(DateTime.Today));
        Messages.Info($"{created} título(s) gerado(s) para este mês.");
    }
}
