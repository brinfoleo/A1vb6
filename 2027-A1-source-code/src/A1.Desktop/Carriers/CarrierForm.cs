using A1.Core.Carriers;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Desktop.Common;

namespace A1.Desktop.Carriers;

/// <summary>Carrier register, migrated from the VB6 formTransportadoras.</summary>
internal sealed partial class CarrierForm : RecordForm
{
    private readonly ICarrierRepository _carriers;

    public CarrierForm(Services services) : base(services.Audit)
    {
        _carriers = services.Carriers;

        InitializeComponent();
        DigitsOnly(taxIdTextBox);
        notesTextBox.Multiline = true;
        personTypeCombo.DropDown += (_, _) => personTypeCombo.Reload(["FISICA", "JURIDICA"]);
        BindStateAndCity(stateCombo, cityCombo, services.Lookups);
        BindTaxId(taxIdTextBox);
        Initialise(services.Permissions.For("formTransportadoras"));
    }

    protected override string RecordKind => "transportador";

    protected override string RecordName => nameTextBox.Text;

    protected override bool TaxIdEditableWhileEditing => true;

    protected override SearchResult Search(string? column, string text, SearchMode mode) =>
        _carriers.Search(column, text, mode);

    protected override int? FindIdByTaxId(string taxId) => _carriers.FindIdByTaxId(taxId);

    protected override void DeleteRecord(int id) => _carriers.Delete(id);

    // The VB6 screen has the button but nothing behind it.
    protected override void OnPrint() { }

    protected override bool TrySave()
    {
        var carrier = new Carrier
        {
            Id = CurrentId,
            PersonType = personTypeCombo.Value(),
            TaxId = taxIdTextBox.Text,
            StateRegistration = stateRegistrationTextBox.Text,
            Name = nameTextBox.Text,
            TradeName = tradeNameTextBox.Text,
            Address = new Address
            {
                Street = streetTextBox.Text,
                District = districtTextBox.Text,
                State = stateCombo.Value(),
                City = cityCombo.Value(),
                Postcode = postcodeTextBox.Text,
            },
            Email = emailTextBox.Text,
            Phone = phoneTextBox.Text,
            Notes = notesTextBox.Text,
        };

        if (CarrierValidator.Validate(carrier) is { } problem)
        {
            Messages.Info(problem);
            return false;
        }

        if (carrier.Id == 0)
        {
            CurrentId = _carriers.Insert(carrier);
        }
        else
        {
            _carriers.Update(carrier);
        }

        return true;
    }

    protected override bool Display(int id)
    {
        if (_carriers.FindById(id) is not { } carrier)
        {
            return false;
        }

        CurrentId = carrier.Id;
        personTypeCombo.ShowOnly(carrier.PersonType);
        taxIdTextBox.Text = carrier.TaxId;
        stateRegistrationTextBox.Text = carrier.StateRegistration;
        nameTextBox.Text = carrier.Name;
        tradeNameTextBox.Text = carrier.TradeName;
        streetTextBox.Text = carrier.Address.Street;
        districtTextBox.Text = carrier.Address.District;
        stateCombo.ShowOnly(carrier.Address.State);
        cityCombo.ShowOnly(carrier.Address.City);
        postcodeTextBox.Text = carrier.Address.Postcode;
        emailTextBox.Text = carrier.Email;
        phoneTextBox.Text = carrier.Phone;
        notesTextBox.Text = carrier.Notes;
        return true;
    }
}
