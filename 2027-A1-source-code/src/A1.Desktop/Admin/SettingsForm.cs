using System.Globalization;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>The settings of the company, migrated from the VB6 formConfiguracoes.</summary>
internal sealed partial class SettingsForm : RowForm
{
    public SettingsForm(Services services) : base(services, "configuracoes")
    {
        InitializeComponent();
        // Only the two main tabs fill the width, as on VB6.
        StretchTabs(sstConfig);
        MapFields((cboDeposito, "EstoqueDepositoPadrao"));
        txtMailSenha.UseSystemPasswordChar = true;
        DigitsOnly(txtcDecMoeda, txtcDecQtd, txtMailSMTPPorta, txtNFePrazoCancelamento, txtDiasXMLTemp);
        ConfigureDates();
        ConfigureCombos();
        ConfigureButtons();
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }
        HideRecordButtons();
        Initialise(services.Permissions.For("formConfiguracoes"));
    }

    protected override bool IsRaw(string column) =>
        column.StartsWith('p') || column.StartsWith("Mail", StringComparison.Ordinal) || column == "DtUltMov";

    // As in VB6, only Alterar, Salvar and Cancelar do anything here.
    protected override void OnNew() { }
    protected override void OnDelete() { }
    protected override void OnPrint() { }
    protected override void OnSearch() { }

    protected override void OnEdit() => SetEditing(true);

    protected override void OnCancel()
    {
        base.OnCancel();
        ShowSettings();
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!IsDisposed)
        {
            ShowSettings();
        }
    }

    protected override string? Problem() =>
        ReadField(cboBoleto) == "" ? "Favor selecionar o tipo de impressão do boleto bancario." :
        ReadField(cboCodProdImpresso) == "" ? "Favor selecionar o tipo de Código do Produto a ser Impresso na NF-e." :
        txtfusoHorario.Text.Trim().Length < 6 ? "Favor informar fuso horário local válido." : null;

    protected override string ReadField(Control control)
    {
        if (control is not DateTimePicker date)
        {
            return base.ReadField(control);
        }

        // The formats VB6 writes.
        var format = date == dtpHoraContigencia ? "HH:mm:ss" : date == dtpDataContigencia ? "dd/MM/yyyy" : "yyyy-MM-dd";
        return date.Checked ? date.Value.ToString(format, CultureInfo.InvariantCulture) : "";
    }

    // Contingency data only exists outside the normal issue type.
    protected override void AddValues(IDictionary<string, string> values)
    {
        if (ReadField(cboTipoEmissao) == "1")
        {
            values["DataContigencia"] = values["HoraContigencia"] = values["MotivoContigencia"] = "";
        }
    }

    private void ShowSettings()
    {
        var row = Services.Rows.Rows(TableName).FirstOrDefault();
        if (row is not null)
        {
            ShowRecord(int.Parse(row["Id"], CultureInfo.InvariantCulture));
        }
    }

    private void ConfigureDates()
    {
        foreach (var date in new[] { dtpDtUltMov, dtpDataContigencia, dtpHoraContigencia })
        {
            date.ShowCheckBox = true;
        }

        // Room for the check box that VB6 did not have.
        dtpDtUltMov.Width = 115;
        dtpDataContigencia.Width = 103;
        dtpHoraContigencia.Width = 90;
        dtpHoraContigencia.Format = DateTimePickerFormat.Custom;
        dtpHoraContigencia.CustomFormat = "HH:mm:ss";
        dtpHoraContigencia.ShowUpDown = true;
    }

    private void ConfigureCombos()
    {
        SetChoices(cboCodProdImpresso, ("01", "01 - Código interno"), ("02", "02 - Referencia"));
        SetChoices(cboBoleto, ("1", "1 - Formulario"), ("2", "2 - Papel A4"));
        SetChoices(cboAmbiente, ("1", "1 - Produção"), ("2", "2 - Homologação"));
        SetChoices(cboTipoEmissao,
            ("1", "1 - Normal"), ("2", "2 - Contigencia com formulario de segurança (FS)"),
            ("3", "3 - Contigencia com SCAN do ambiente nacional"), ("4", "4 - Contigencia com DPEC"), ("5", "5 - FS-DA"));
        SetChoices(cboFormatoPasta,
            [.. @"AMD|AM|AD|MDA|MD|MA|DMA|DM|DA|A\M\D|A\M|A\D|M\D\A|M\D|M\A|D\M\A|D\M|D\A".Split('|')
                .Select(f => (f, f))]);
        SetChoices(cboEstadoUF, () => Services.Rows.Rows("tributacaouf", "CodUF", shared: true)
            .Select(r => new Choice(r["CodUF"], $"{r["CodUF"]} - {r["Descricao"]}")));
        SetChoices(cboDeposito, () => Services.Rows.Rows("estoquedeposito", "Descricao").Select(r =>
        {
            var code = int.Parse(r["Id"], CultureInfo.InvariantCulture).ToString("000", CultureInfo.InvariantCulture);
            return new Choice(code, $"{code} - {r["Descricao"]}");
        }));
        SetChoices(cboRHConta, () => Services.Rows.Rows("financeiroconta").Select(r =>
        {
            var code = int.Parse(r["Id"], CultureInfo.InvariantCulture).ToString("000", CultureInfo.InvariantCulture);
            return new Choice(code, $"{code} - {r["Agencia"]}/{r["Conta"]}");
        }));
        foreach (var combo in new[] { cboRHCentroCustos, cboFornecedorCC })
        {
            SetChoices(combo, () => Numbered(Services.Lookups.CostCentres()));
        }

        foreach (var combo in new[] { cboRHDocumento, cboFornecedorTpDoc })
        {
            SetChoices(combo, () => Numbered(Services.Lookups.DocumentTypes()));
        }

        foreach (var combo in new[] { cboRHPlanoContas, cboFornecedorPlanoContas })
        {
            SetChoices(combo, () => Numbered(Services.Lookups.Accounts()));
        }
    }

    private void ConfigureButtons()
    {
        var folders = new (Button Button, TextBox Box)[]
        {
            (btoBusca_0, txtpEnvio), (btoBusca_1, txtpEnviadosLote), (btoBusca_2, txtpRetorno),
            (btoBusca_3, txtpEnviados), (btoBusca_4, txtpErro), (btoBusca_5, txtpBackup), (btoBusca_6, txtpValidar),
            (btoBusca_7, txtpXMLFornecedor), (btoBusca_8, txtpUniDANFe), (btoBusca_9, txtpFileArmazenamento),
        };
        foreach (var (button, box) in folders)
        {
            button.Image = IconImage("search");
            button.Click += (_, _) =>
            {
                using var dialog = new FolderBrowserDialog { Description = "Selecione a Pasta", SelectedPath = box.Text };
                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    box.Text = dialog.SelectedPath;
                }
            };
        }

        // UniDANFe is no longer used; VB6 still reads its folder, so the setting is only hidden.
        Frame7.Visible = false;
        btnTestarEmail.Click += (_, _) => Messages.NotMigrated();
        btoConsultarValCertDigital.Click += (_, _) => Messages.NotMigrated();
    }
}
