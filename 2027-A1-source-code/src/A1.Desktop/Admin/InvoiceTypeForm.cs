using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>Tipo de Nota Fiscal and its CFOP table, migrated from the VB6 formFaturamentoTipoNotaFiscal.</summary>
internal sealed partial class InvoiceTypeForm : RowForm
{
    private const string Lines = "faturamentotiponotafiscalcfop";

    /// <summary>A line of the CFOP table; the identifier is zero until it is saved.</summary>
    private sealed record Line(int Id, string Situacao, string CST, string CFOP, string ICMS, string ICMSST);

    public InvoiceTypeForm(Services services) : base(services, "faturamentotiponotafiscal")
    {
        InitializeComponent();
        MapFields();
        Unmap(txtID, txtCFOP, cboSituacao, cboICMSCST, chkCalcICMS, chkCalcICMSST);
        DigitsOnly(txtID, txtModelo, txtCFOP);
        ConfigureCombos();
        ConfigureLines();
        BindTaxId(txtID);
        AddToolbarButton("clone", "Clonar", Clone, beforeSearch: true);
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }
        Initialise(services.Permissions.For("formFaturamentoTipoNotaFiscal"));
    }

    protected override string RecordKind => "tipo de nota fiscal";

    protected override string DeletionDetails => $"ID: {CurrentId}\nDescrição: {txtDescricao.Text}";

    // The VB6 screen has the button but nothing behind it.
    protected override void OnPrint() { }

    protected override void Prepare() => txtID.Enabled = false;

    protected override int? FindIdByTaxId(string taxId) =>
        int.TryParse(taxId, out var id) && Services.Rows.Get(TableName, id) is not null ? id : null;

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        Find(Services.Rows.Rows(TableName), ["Id", "Descricao", "Serie", "Modelo"], column, text, mode);

    protected override string? Problem() =>
        txtDescricao.Text.Trim() == "" ? "O campo Descrição é obrigatorio!" :
        txtSerie.Text.Trim() == "" || txtModelo.Text.Trim() == "" ? "Informe o modelo e a série." :
        ReadField(cboCSTPIS) == "" || ReadField(cboCSTCOFINS) == "" ? "Os campos PIS/COFINS são obrigatorios!" :
        ReadField(cboModBC) == "" || ReadField(cboModBCST) == ""
            ? "Os campos MODALIDADE DE BASE DE CALCULO são obrigatorios!" : null;

    // Without payables and receivables there is no account to post to.
    protected override void AddValues(IDictionary<string, string> values)
    {
        if (!chkMovContasPR.Checked)
        {
            values["Conta"] = values["TpDocumento"] = values["CentroCusto"] = values["PlanoContas"] = "0";
        }
    }

    protected override void ShowValues(IReadOnlyDictionary<string, string> row)
    {
        txtID.Text = row["Id"];
        msfgCFOP.Rows.Clear();
        foreach (var line in Stored(CurrentId))
        {
            Put(msfgCFOP.Rows.Add(), new Line(
                Number(line["Id"]), line["Situacao"], line["CST"], line["CFOP"], line["ICMS"], line["ICMSST"]));
        }
    }

    protected override void SaveLines(int id)
    {
        var stored = Stored(id).ToDictionary(l => Number(l["Id"]));
        var lines = msfgCFOP.Rows.Cast<DataGridViewRow>().Select(r => (Line)r.Tag!).ToList();
        foreach (var removed in stored.Keys.Except(lines.Select(l => l.Id)).ToList())
        {
            Services.Rows.Delete(Lines, removed);
        }

        foreach (var line in lines)
        {
            var old = stored.GetValueOrDefault(line.Id);
            var values = new (string Column, string Value)[]
                {
                    ("Situacao", line.Situacao), ("CST", line.CST), ("CFOP", line.CFOP), ("ICMS", line.ICMS),
                    ("ICMSST", line.ICMSST),
                }
                .Where(v => old is null || old[v.Column] != v.Value)
                .Select(v => new ColumnValue(v.Column, v.Value))
                .ToList();
            if (old is null)
            {
                values.Add(new ColumnValue("idTipoNotaFiscal", id.ToString(CultureInfo.InvariantCulture)));
            }

            if (values.Count > 0)
            {
                Services.Rows.Save(Lines, old is null ? 0 : line.Id, values);
            }
        }
    }

    protected override void DeleteRecord(int id)
    {
        foreach (var line in Stored(id))
        {
            Services.Rows.Delete(Lines, Number(line["Id"]));
        }

        base.DeleteRecord(id);
    }

    private static int Number(string value) => int.Parse(value, CultureInfo.InvariantCulture);

    private IReadOnlyList<IReadOnlyDictionary<string, string>> Stored(int id) =>
        Services.Rows.Rows(Lines, "Id", false, id, "idTipoNotaFiscal");

    private void Clone()
    {
        if (CurrentId == 0)
        {
            Messages.Info("Selecione um Registro.");
            return;
        }

        if (!Services.Permissions.For("formFaturamentoTipoNotaFiscal").Create)
        {
            Messages.Error("Acesso NEGADO!");
            return;
        }

        CurrentId = 0;
        foreach (DataGridViewRow row in msfgCFOP.Rows)
        {
            row.Tag = (Line)row.Tag! with { Id = 0 };
        }

        txtID.Clear();
        SetEditing(true);
        txtID.Enabled = false;
    }

    private void ConfigureCombos()
    {
        SetChoices(cboTipoNota, ("0", "0 - Entrada"), ("1", "1 - Saída"));
        SetChoices(cboFinalidade,
            ("1", "1 - NF-e Normal"), ("2", "2 - NF-e Complementar"), ("3", "3 - NF-e de Ajuste"),
            ("4", "4 - NF-e de Devolução"));
        // Spelt as VB6 stores them.
        SetChoices(cboNaturezaOperacao,
            [.. new[] { "VENDA", "COMPRA", "TRANSFERENCIA", "DEVOLUCAO", "IMPORTAÇÃO", "CONSIGUINAÇÃO", "REMESSA" }
                .Select(n => (n, n))]);
        SetChoices(cboModBC,
            ("0", "0 - Margem de Valor Agregado(%)"), ("1", "1 - Pauta (Valor)"),
            ("2", "2 - Preço Tabelado Maximo(valor)"), ("3", "3 - Valor da operação"));
        SetChoices(cboModBCST,
            ("0", "0 - Preço tabelado ou máximo sugerido"), ("1", "1 - Lista Negativa(valor)"),
            ("2", "2 - Lista Positiva(valor)"), ("3", "3 - Lista Neutra(valor)"),
            ("4", "4 - Margem Valor Agregado (%)"), ("5", "5 - Pauta (valor)"));
        SetChoices(cboCSTPIS, () => CstCodes("P"));
        SetChoices(cboCSTCOFINS, () => CstCodes("P"));
        SetChoices(cboConta, () => Services.Rows.Rows("financeiroconta").Select(r =>
        {
            var code = Number(r["Id"]).ToString("000", CultureInfo.InvariantCulture);
            return new Choice(code, $"{code} - {r["Agencia"]}/{r["Conta"]}");
        }));
        SetChoices(cboTpDocumento, () => Numbered(Services.Lookups.DocumentTypes()));
        SetChoices(cboCentroCusto, () => Numbered(Services.Lookups.CostCentres()));
        SetChoices(cboPlanoContas, () => Numbered(Services.Lookups.Accounts()));
    }

    private IEnumerable<Choice> CstCodes(string table) => Services.Rows.Rows("tributacaocst", "CST", shared: true)
        .Where(r => r["Tabela"] == table)
        .Select(r => new Choice(r["CST"], $"{r["CST"]} - {r["Descricao"]}"));

    // Companies on the regular regime use table B (CST); the others table C (CSOSN).
    private IEnumerable<Choice> IcmsCodes() => CstCodes(
        Services.Rows.Get("empresas", Services.CompanyId, shared: true)?.GetValueOrDefault("RegimeTrib") == "3" ? "B" : "C");

    private void ConfigureLines()
    {
        SetChoices(cboSituacao, ("0", "0 - Dentro do Estado"), ("1", "1 - Fora do Estado"));
        SetChoices(cboICMSCST, IcmsCodes);
        msfgCFOP.ReadOnly = true;
        msfgCFOP.AllowUserToAddRows = false;
        msfgCFOP.MultiSelect = false;
        msfgCFOP.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        msfgCFOP.BackgroundColor = SystemColors.Window;
        msfgCFOP.RowHeadersVisible = false;
        msfgCFOP.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
        foreach (var (title, width) in new[] { // VB6 has the ID column and leaves it empty.
            ("ID", 28), ("Situação", 96), ("CST", 54), ("CFOP", 42), ("Calc. ICMS", 66), ("Calc. ICMS-ST", 84) })
        {
            var column = msfgCFOP.Columns[msfgCFOP.Columns.Add(title, title)];
            column.Width = width;
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
        }

        // The line on the editor below the table; null while adding a new one.
        DataGridViewRow? editing = null;
        msfgCFOP.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex < 0)
            {
                return;
            }

            editing = msfgCFOP.Rows[e.RowIndex];
            var line = (Line)editing.Tag!;
            ShowField(cboSituacao, line.Situacao);
            ShowField(cboICMSCST, line.CST);
            txtCFOP.Text = line.CFOP;
            chkCalcICMS.Checked = line.ICMS == "1";
            chkCalcICMSST.Checked = line.ICMSST == "1";
        };
        btoIncluir.Click += (_, _) =>
        {
            var situation = ReadField(cboSituacao);
            var cst = ReadField(cboICMSCST);
            if (situation == "" || cst == "" || txtCFOP.Text == "")
            {
                return;
            }

            var row = editing?.DataGridView is null ? msfgCFOP.Rows[msfgCFOP.Rows.Add()] : editing;
            Put(row.Index, new Line(
                (row.Tag as Line)?.Id ?? 0, situation, cst, txtCFOP.Text,
                chkCalcICMS.Checked ? "1" : "0", chkCalcICMSST.Checked ? "1" : "0"));
            ClearLine();
        };
        btoExcluir.Click += (_, _) =>
        {
            if (msfgCFOP.CurrentRow is { } row && Messages.Confirm("Deseja realmente remover este item?"))
            {
                msfgCFOP.Rows.Remove(row);
                ClearLine();
            }
        };

        void ClearLine()
        {
            editing = null;
            cboSituacao.Items.Clear();
            cboICMSCST.Items.Clear();
            txtCFOP.Clear();
            chkCalcICMS.Checked = chkCalcICMSST.Checked = false;
        }
    }

    private void Put(int index, Line line)
    {
        var row = msfgCFOP.Rows[index];
        row.Tag = line;
        row.SetValues(
            "",
            line.Situacao == "0" ? "0 - Dentro do Estado" : "1 - Fora do Estado",
            IcmsCodes().FirstOrDefault(c => Same(c.Code, line.CST))?.Text ?? line.CST,
            line.CFOP, line.ICMS == "1" ? "SIM" : "NÃO", line.ICMSST == "1" ? "SIM" : "NÃO");
    }
}
