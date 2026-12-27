using A1.Core.Common;
using A1.Core.Customers;
using A1.Desktop.Common;

namespace A1.Desktop.Customers;

/// <summary>Customer register, migrated from the VB6 formClientes.</summary>
internal sealed partial class CustomerForm : RecordForm
{
    private readonly ICustomerRepository _customers;
    private readonly ILookupRepository _lookups;
    public CustomerForm(Services services) : base(services.Audit)
    {
        _customers = services.Customers;
        _lookups = services.Lookups;

        InitializeComponent();
        ConfigureInputs();
        ConfigureCombos();
        ConfigureHistory();
        BindTaxId(taxIdTextBox);
        Initialise(services.Permissions.For("formClientes"));
    }

    protected override string RecordKind => "cliente";

    protected override string RecordName => nameTextBox.Text;

    protected override Control[] BrowsingOnly => [historyYearTextBox, historyGrid, refreshHistoryButton, financeButton];

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        _customers.Search(column, text, mode);

    protected override int? FindIdByTaxId(string taxId) => _customers.FindIdByTaxId(taxId);

    protected override void DeleteRecord(int id) => _customers.Delete(id);

    protected override void Prepare()
    {
        var (state, city) = _lookups.CompanyLocation();
        stateCombo.ShowOnly(state);
        cityCombo.ShowOnly(city);
        mainTabs.SelectedIndex = 0;
        detailTabs.SelectedIndex = 0;
    }

    protected override bool TrySave()
    {
        var customer = ReadCustomer();
        if (CustomerValidator.Validate(customer, _customers) is { } problem)
        {
            Messages.Info(problem);
            return false;
        }

        if (customer.Id == 0)
        {
            CurrentId = _customers.Insert(customer);
        }
        else
        {
            _customers.Update(customer);
        }

        return true;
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

    private void ConfigureInputs()
    {
        // In VB6 the MaxLength of these comes from the design; digits only is enforced in code.
        DigitsOnly(taxIdTextBox, phoneTextBox, historyYearTextBox);

        stateRegistrationTextBox.CharacterCasing = CharacterCasing.Upper;
        notesTextBox.Multiline = invoiceNotesTextBox.Multiline = paymentSlipNotesTextBox.Multiline = true;

        taxIdTextBox.TextChanged += (_, _) =>
        {
            if (IsEditing && taxIdTextBox.Text.Trim() == TaxId.Consumer)
            {
                nameTextBox.Text = TaxId.ConsumerName;
                DisableInputs();
            }
        };

        creditLimitTextBox.Enter += (_, _) =>
        {
            if (MoneyText.TryParse(creditLimitTextBox.Text, out var value))
            {
                creditLimitTextBox.Text = value.ToString("0.00");
            }
        };
        creditLimitTextBox.Leave += (_, _) =>
        {
            MoneyText.TryParse(creditLimitTextBox.Text, out var value);
            creditLimitTextBox.Text = MoneyText.Format(value);
        };
        creditLimitTextBox.KeyPress += (_, e) =>
        {
            var separator = e.KeyChar is ',' or '.' && !creditLimitTextBox.Text.Contains(',');
            e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar) && !separator;
            if (separator)
            {
                e.KeyChar = ',';
            }
        };
    }

    private void ConfigureCombos()
    {
        personTypeCombo.DropDown += (_, _) => personTypeCombo.Reload(["Fisica", "Juridica"]);
        statusCombo.DropDown += (_, _) => statusCombo.Reload(["Ativo", "Inativo"]);
        BindStateAndCity(stateCombo, cityCombo, _lookups);
        BindStateAndCity(deliveryStateCombo, deliveryCityCombo, _lookups);
        costCentreCombo.DropDown += (_, _) => costCentreCombo.Reload(_lookups.CostCentres());
        paymentTermsCombo.DropDown += (_, _) => paymentTermsCombo.Reload(_lookups.PaymentTerms());
        documentTypeCombo.DropDown += (_, _) => documentTypeCombo.Reload(_lookups.DocumentTypes());
        accountCombo.DropDown += (_, _) => accountCombo.Reload(_lookups.Accounts());
        salesRepCombo.DropDown += (_, _) => salesRepCombo.Reload(_lookups.SalesReps());
        carrierCombo.DropDown += (_, _) =>
        {
            // With nothing chosen, what has been typed filters the list by name.
            var prefix = carrierCombo.SelectedItem is null ? carrierCombo.Text.Trim() : "";
            carrierCombo.Reload(_lookups.Carriers(prefix));
        };
    }

    private void ConfigureHistory()
    {
        historyGrid.ReadOnly = true;
        historyGrid.BackgroundColor = SystemColors.Window;
        historyGrid.AllowUserToAddRows = false;
        historyGrid.AllowUserToDeleteRows = false;
        historyGrid.RowHeadersVisible = false;
        historyGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        foreach (var (title, width) in new[]
            { ("id", 45), ("Emissão", 75), ("Serie", 45), ("Num.Nota", 70), ("Chave de Acesso", 240), ("Valor", 80), ("Status", 200) })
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
        financeButton.Click += (_, _) =>
        {
            if (CurrentId == 0)
            {
                Messages.Info("Selecione um cliente.");
            }
            else
            {
                Messages.NotMigrated();
            }
        };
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

        foreach (var invoice in _customers.ListInvoices(CurrentId, year))
        {
            MoneyText.TryParse(invoice.Total, out var total);
            historyGrid.Rows.Add(
                invoice.Id, invoice.IssuedOn?.ToString("dd/MM/yyyy") ?? "", invoice.Series, invoice.Number,
                invoice.AccessKey, MoneyText.Format(total), invoice.Status);
        }
    }

    protected override bool Display(int id)
    {
        if (_customers.FindById(id) is not { } customer)
        {
            return false;
        }

        CurrentId = customer.Id;
        taxIdTextBox.Text = customer.TaxId;
        nameTextBox.Text = customer.Name;
        tradeNameTextBox.Text = customer.TradeName;
        personTypeCombo.ShowOnly(customer.PersonType);
        statusCombo.ShowOnly(customer.Status);

        var address = customer.Address;
        streetTextBox.Text = address.Street;
        numberTextBox.Text = address.Number;
        complementTextBox.Text = address.Complement;
        districtTextBox.Text = address.District;
        stateCombo.ShowOnly(address.State);
        cityCombo.ShowOnly(address.City);
        postcodeTextBox.Text = address.Postcode;
        emailTextBox.Text = customer.Email;
        phoneTextBox.Text = customer.Phone;

        var delivery = customer.DeliveryAddress;
        differentDeliveryCheck.Checked = customer.HasDifferentDeliveryAddress;
        deliveryTaxIdTextBox.Text = customer.DeliveryTaxId;
        deliveryStreetTextBox.Text = delivery.Street;
        deliveryNumberTextBox.Text = delivery.Number;
        deliveryComplementTextBox.Text = delivery.Complement;
        deliveryDistrictTextBox.Text = delivery.District;
        deliveryStateCombo.ShowOnly(delivery.State);
        deliveryCityCombo.ShowOnly(delivery.City);
        deliveryPostcodeTextBox.Text = delivery.Postcode;

        carrierCombo.ShowOnly(_lookups.Find(LookupKind.Carrier, customer.CarrierId));
        costCentreCombo.ShowOnly(_lookups.Find(LookupKind.CostCentre, customer.CostCentreId));
        paymentTermsCombo.ShowOnly(_lookups.Find(LookupKind.PaymentTerms, customer.PaymentTermsId));
        documentTypeCombo.ShowOnly(_lookups.Find(LookupKind.DocumentType, customer.DocumentTypeId));
        accountCombo.ShowOnly(_lookups.Find(LookupKind.Account, customer.AccountId));
        salesRepCombo.ShowOnly(_lookups.Find(LookupKind.SalesRep, customer.SalesRepId));

        creditLimitTextBox.Text = customer.CreditLimit;
        invoiceNotesTextBox.Text = customer.InvoiceNotes;
        paymentSlipNotesTextBox.Text = customer.PaymentSlipNotes;
        websiteTextBox.Text = customer.Website;
        salesEmailTextBox.Text = customer.SalesEmail;
        financeEmailTextBox.Text = customer.FinanceEmail;
        invoiceEmailTextBox.Text = customer.InvoiceEmail;
        notesTextBox.Text = customer.Notes;
        simplesNacionalCheck.Checked = customer.IsSimplesNacional;
        microEnterpriseCheck.Checked = customer.IsMicroEnterprise;
        stateRegistrationTextBox.Text = customer.StateRegistration;
        substitutionRegistrationTextBox.Text = customer.SubstitutionStateRegistration;
        municipalRegistrationTextBox.Text = customer.MunicipalRegistration;
        cnaeTextBox.Text = customer.Cnae;
        suframaTextBox.Text = customer.Suframa;

        mainTabs.SelectedIndex = 0;
        LoadHistory();
        return true;
    }

    private Customer ReadCustomer() => new()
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
        DeliveryTaxId = deliveryTaxIdTextBox.Text,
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
        CarrierId = carrierCombo.LookupId(),
        CostCentreId = costCentreCombo.LookupId(),
        PaymentTermsId = paymentTermsCombo.LookupId(),
        DocumentTypeId = documentTypeCombo.LookupId(),
        AccountId = accountCombo.LookupId(),
        SalesRepId = salesRepCombo.LookupId(),
        CreditLimit = creditLimitTextBox.Text,
        InvoiceNotes = invoiceNotesTextBox.Text,
        PaymentSlipNotes = paymentSlipNotesTextBox.Text,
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
        Suframa = suframaTextBox.Text,
    };
}
