using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Suppliers;
using A1.Desktop.Common;

namespace A1.Desktop.Suppliers;

/// <summary>Supplier register, migrated from the VB6 formFornecedores.</summary>
internal sealed partial class SupplierForm : RecordForm
{
    private readonly ISupplierRepository _suppliers;
    private readonly ILookupRepository _lookups;

    public SupplierForm(Services services) : base(services.Audit)
    {
        _suppliers = services.Suppliers;
        _lookups = services.Lookups;

        InitializeComponent();
        DigitsOnly(taxIdTextBox, historyYearTextBox);
        notesTextBox.Multiline = true;
        ConfigureCombos();
        ConfigureHistory();
        BindTaxId(taxIdTextBox);
        Initialise(services.Permissions.For("formFornecedores"));
    }

    protected override string RecordKind => "fornecedor";

    protected override string RecordName => nameTextBox.Text;

    protected override Control[] BrowsingOnly => [historyYearTextBox, historyGrid, refreshHistoryButton];

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        _suppliers.Search(column, text, mode);

    protected override int? FindIdByTaxId(string taxId) => _suppliers.FindIdByTaxId(taxId);

    protected override void DeleteRecord(int id) => _suppliers.Delete(id);

    // The VB6 screen has the button but nothing behind it.
    protected override void OnPrint() { }

    protected override void Prepare()
    {
        mainTabs.SelectedIndex = 0;
        detailTabs.SelectedIndex = 0;
    }

    protected override bool OnEnter()
    {
        if (FocusedControl() != historyYearTextBox)
        {
            return base.OnEnter();
        }

        LoadHistory();
        return false;
    }

    private void ConfigureCombos()
    {
        personTypeCombo.DropDown += (_, _) => personTypeCombo.Reload(["Fisica", "Juridica"]);
        statusCombo.DropDown += (_, _) => statusCombo.Reload(["Ativo", "Inativo"]);
        BindStateAndCity(stateCombo, cityCombo, _lookups);
        BindStateAndCity(deliveryStateCombo, deliveryCityCombo, _lookups);
        BindStateAndCity(billingStateCombo, billingCityCombo, _lookups);
        // Account, payment terms and document type have no list in VB6: they only show what is stored.
        carrierCombo.DropDown += (_, _) => carrierCombo.Reload(_lookups.Carriers("").Select(SixDigits));
    }

    private static LookupItem SixDigits(LookupItem carrier) =>
        carrier with { Text = $"{carrier.Id:000000}{carrier.Text[carrier.Text.IndexOf(" - ", StringComparison.Ordinal)..]}" };

    private void ConfigureHistory()
    {
        historyGrid.ReadOnly = true;
        historyGrid.BackgroundColor = SystemColors.Window;
        historyGrid.AllowUserToAddRows = false;
        historyGrid.AllowUserToDeleteRows = false;
        historyGrid.RowHeadersVisible = false;
        historyGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        foreach (var (title, width) in new[]
            { ("id", 45), ("Chave de Acesso", 260), ("Emissão", 80), ("Serie", 50), ("Num.Nota", 80), ("Valor", 90) })
        {
            historyGrid.Columns[historyGrid.Columns.Add(title, title)].Width = width;
        }

        historyGrid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                Messages.NotMigrated();
            }
        };
        refreshHistoryButton.Image = IconImage("refresh");
        refreshHistoryButton.Click += (_, _) => LoadHistory();
    }

    private void LoadHistory()
    {
        historyGrid.Rows.Clear();
        if (CurrentId == 0)
        {
            return;
        }

        if (string.IsNullOrWhiteSpace(historyYearTextBox.Text))
        {
            historyYearTextBox.Text = DateTime.Today.Year.ToString();
        }

        if (!int.TryParse(historyYearTextBox.Text, out var year) || year < 2000)
        {
            Messages.Info($"Ano ({historyYearTextBox.Text}) inválido!");
            historyYearTextBox.Text = DateTime.Today.Year.ToString();
            return;
        }

        foreach (var invoice in _suppliers.ListInvoices(taxIdTextBox.Text, year))
        {
            MoneyText.TryParse(invoice.Total, out var total);
            historyGrid.Rows.Add(
                invoice.Id, invoice.AccessKey, invoice.IssuedOn?.ToString("dd/MM/yyyy") ?? "",
                invoice.Series, invoice.Number, MoneyText.Format(total));
        }
    }

    protected override bool TrySave()
    {
        var supplier = ReadSupplier();
        if (SupplierValidator.Validate(supplier) is { } problem)
        {
            Messages.Info(problem);
            return false;
        }

        if (supplier.Id == 0)
        {
            CurrentId = _suppliers.Insert(supplier);
        }
        else
        {
            _suppliers.Update(supplier);
        }

        return true;
    }

    protected override bool Display(int id)
    {
        if (_suppliers.FindById(id) is not { } supplier)
        {
            return false;
        }

        CurrentId = supplier.Id;
        taxIdTextBox.Text = supplier.TaxId;
        nameTextBox.Text = supplier.Name;
        tradeNameTextBox.Text = supplier.TradeName;
        personTypeCombo.ShowOnly(supplier.PersonType);
        statusCombo.ShowOnly(supplier.Status);

        var address = supplier.Address;
        streetTextBox.Text = address.Street;
        numberTextBox.Text = address.Number;
        complementTextBox.Text = address.Complement;
        districtTextBox.Text = address.District;
        stateCombo.ShowOnly(address.State);
        cityCombo.ShowOnly(address.City);
        postcodeTextBox.Text = address.Postcode;
        emailTextBox.Text = supplier.Email;
        phoneTextBox.Text = supplier.Phone;

        var delivery = supplier.DeliveryAddress;
        differentDeliveryCheck.Checked = supplier.HasDifferentDeliveryAddress;
        deliveryStreetTextBox.Text = delivery.Street;
        deliveryNumberTextBox.Text = delivery.Number;
        deliveryComplementTextBox.Text = delivery.Complement;
        deliveryDistrictTextBox.Text = delivery.District;
        deliveryStateCombo.ShowOnly(delivery.State);
        deliveryCityCombo.ShowOnly(delivery.City);
        deliveryPostcodeTextBox.Text = delivery.Postcode;

        var billing = supplier.BillingAddress;
        differentBillingCheck.Checked = supplier.HasDifferentBillingAddress;
        billingStreetTextBox.Text = billing.Street;
        billingNumberTextBox.Text = billing.Number;
        billingComplementTextBox.Text = billing.Complement;
        billingDistrictTextBox.Text = billing.District;
        billingStateCombo.ShowOnly(billing.State);
        billingCityCombo.ShowOnly(billing.City);
        billingPostcodeTextBox.Text = billing.Postcode;

        carrierCombo.ShowOnly(supplier.Carrier);
        accountCombo.ShowOnly(supplier.Account);
        paymentTermsCombo.ShowOnly(supplier.PaymentTerms);
        documentTypeCombo.ShowOnly(supplier.DocumentType);
        creditLimitTextBox.Text = supplier.CreditLimit;

        websiteTextBox.Text = supplier.Website;
        salesEmailTextBox.Text = supplier.SalesEmail;
        financeEmailTextBox.Text = supplier.FinanceEmail;
        invoiceEmailTextBox.Text = supplier.InvoiceEmail;
        notesTextBox.Text = supplier.Notes;
        simplesNacionalCheck.Checked = supplier.IsSimplesNacional;
        microEnterpriseCheck.Checked = supplier.IsMicroEnterprise;
        stateRegistrationTextBox.Text = supplier.StateRegistration;
        substitutionRegistrationTextBox.Text = supplier.SubstitutionStateRegistration;
        municipalRegistrationTextBox.Text = supplier.MunicipalRegistration;
        cnaeTextBox.Text = supplier.Cnae;

        mainTabs.SelectedIndex = 0;
        LoadHistory();
        return true;
    }

    private Supplier ReadSupplier() => new()
    {
        Id = CurrentId,
        TaxId = taxIdTextBox.Text,
        Name = nameTextBox.Text,
        TradeName = tradeNameTextBox.Text,
        PersonType = personTypeCombo.Value(),
        Status = statusCombo.Value(),
        Address = new Address
        {
            Street = streetTextBox.Text,
            Number = numberTextBox.Text,
            Complement = complementTextBox.Text,
            District = districtTextBox.Text,
            State = stateCombo.Value(),
            City = cityCombo.Value(),
            Postcode = postcodeTextBox.Text,
        },
        Email = emailTextBox.Text,
        Phone = phoneTextBox.Text,
        HasDifferentDeliveryAddress = differentDeliveryCheck.Checked,
        DeliveryAddress = new Address
        {
            Street = deliveryStreetTextBox.Text,
            Number = deliveryNumberTextBox.Text,
            Complement = deliveryComplementTextBox.Text,
            District = deliveryDistrictTextBox.Text,
            State = deliveryStateCombo.Value(),
            City = deliveryCityCombo.Value(),
            Postcode = deliveryPostcodeTextBox.Text,
        },
        HasDifferentBillingAddress = differentBillingCheck.Checked,
        BillingAddress = new Address
        {
            Street = billingStreetTextBox.Text,
            Number = billingNumberTextBox.Text,
            Complement = billingComplementTextBox.Text,
            District = billingDistrictTextBox.Text,
            State = billingStateCombo.Value(),
            City = billingCityCombo.Value(),
            Postcode = billingPostcodeTextBox.Text,
        },
        Carrier = carrierCombo.Value(),
        Account = accountCombo.Value(),
        PaymentTerms = paymentTermsCombo.Value(),
        DocumentType = documentTypeCombo.Value(),
        CreditLimit = creditLimitTextBox.Text,
        Website = websiteTextBox.Text,
        SalesEmail = salesEmailTextBox.Text,
        FinanceEmail = financeEmailTextBox.Text,
        InvoiceEmail = invoiceEmailTextBox.Text,
        Notes = notesTextBox.Text,
        IsSimplesNacional = simplesNacionalCheck.Checked,
        IsMicroEnterprise = microEnterpriseCheck.Checked,
        StateRegistration = stateRegistrationTextBox.Text,
        SubstitutionStateRegistration = substitutionRegistrationTextBox.Text,
        MunicipalRegistration = municipalRegistrationTextBox.Text,
        Cnae = cnaeTextBox.Text,
    };
}
