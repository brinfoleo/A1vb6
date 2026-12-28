using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>Company register, migrated from the VB6 formEmpresas.</summary>
internal sealed partial class CompanyForm : RowForm
{
    public CompanyForm(Services services) : base(services, "empresas", shared: true)
    {
        InitializeComponent();
        StretchTabs(mainTabs);
        AddTaxRates();
        MapFields();
        PrepareTaxRateColumns();
        DigitsOnly(txtCNPJ, txtIE);
        DecimalOnly(txtPISAliquota, txtCOFINSAliquota);
        ConfigureCombos();
        ConfigureLogo();
        BindTaxId(txtCNPJ);
        if (services.ShowTableMaintenance)
        {
            AddToolbarButton("maintenance", "Manutenção da Tabela", Messages.NotMigrated);
        }
        Initialise(services.Permissions.For("formEmpresas"));
    }

    protected override string RecordKind => "empresa";

    protected override string RecordName => txtNome.Text;

    protected override bool TaxIdEditableWhileEditing => true;

    protected override bool IsRaw(string column) => column == "fLogotipo";

    // The VB6 screen has the button but nothing behind it.
    protected override void OnPrint() { }

    protected override void Prepare() => mainTabs.SelectedIndex = 0;

    protected override string? Problem() =>
        txtCNPJ.Text.Trim() == "" || txtNome.Text.Trim() == ""
            ? "Informe o CNPJ e o nome da empresa."
            : TaxRateProblem();

    protected override int? FindIdByTaxId(string taxId) => Companies()
        .Where(row => row.GetValueOrDefault("CNPJ") == taxId)
        .Select(row => (int?)int.Parse(row["Id"], CultureInfo.InvariantCulture))
        .FirstOrDefault();

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        Find(Companies(), ["Id", "Nome", "CNPJ"], column, text, mode);

    protected override void OnDelete()
    {
        if (CurrentId == Services.CompanyId)
        {
            Messages.Info("A empresa em uso não pode ser excluída.");
            return;
        }

        base.OnDelete();
    }

    protected override void ShowValues(IReadOnlyDictionary<string, string> row)
    {
        ShowTaxRates(row);
        mainTabs.SelectedIndex = 0;
    }

    private IReadOnlyList<IReadOnlyDictionary<string, string>> Companies() =>
        Services.Rows.Rows(TableName, shared: true);

    private static void DecimalOnly(params TextBox[] boxes)
    {
        foreach (var box in boxes)
        {
            box.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar)
                && !(e.KeyChar is '.' or ',' && box.Text.IndexOfAny(['.', ',']) < 0);
        }
    }

    private void ConfigureCombos()
    {
        BindStateAndCity(cboUF, cboMun, Services.Lookups);
        BindStateAndCity(cboContUF, cboContMunicipio, Services.Lookups);
        foreach (var combo in new[] { cboUF, cboMun, cboContUF, cboContMunicipio, cboPais, cboTipoAtividade })
        {
            combo.DropDownStyle = ComboBoxStyle.DropDownList;
        }

        cboPais.DropDown += (_, _) => cboPais.Reload(Services.Rows
            .Rows("tributacaopais", "Pais", shared: true)
            .Select(row => row.GetValueOrDefault("Pais") ?? ""));
        SetChoices(cboRegimeTrib,
            ("1", "1 - Simples Nacional"), ("2", "2 - Simples Nacional - exc. sublimite de rec. bruta"),
            ("3", "3 - Regime Normal"));
        cboTipoAtividade.DropDown += (_, _) =>
            cboTipoAtividade.Reload(["0 - Industria ou equiparado a industria", "1 - Outros"]);
    }

    private void ConfigureLogo()
    {
        logoPicture.BorderStyle = BorderStyle.Fixed3D;
        logoPicture.SizeMode = PictureBoxSizeMode.Zoom;
        browseLogoButton.Image = IconImage("search");
        browseLogoButton.Click += (_, _) =>
        {
            using var dialog = new OpenFileDialog { Filter = "Imagem JPEG|*.jpg" };
            if (dialog.ShowDialog(this) == DialogResult.OK)
            {
                txtfLogotipo.Text = dialog.FileName;
            }
        };
        txtfLogotipo.TextChanged += (_, _) => ShowLogo(txtfLogotipo.Text);
    }

    private void ShowLogo(string path)
    {
        logoPicture.Image?.Dispose();
        logoPicture.Image = null;
        if (!File.Exists(path))
        {
            return;
        }

        try
        {
            // Copied, so that the file is not kept open.
            using var stream = new MemoryStream(File.ReadAllBytes(path));
            using var image = Image.FromStream(stream);
            logoPicture.Image = new Bitmap(image);
        }
        catch (Exception e) when (e is ArgumentException or IOException or UnauthorizedAccessException)
        {
            // An unreadable logo leaves the box empty; the path stays on screen.
        }
    }
}
