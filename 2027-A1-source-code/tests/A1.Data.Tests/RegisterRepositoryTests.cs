using A1.Core.Carriers;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Suppliers;

namespace A1.Data.Tests;

public class RegisterRepositoryTests
{
    private static readonly Session Session = new(1, 1);

    private static Database Open() =>
        new(DatabaseSettings.Load(Environment.GetEnvironmentVariable("A1_TEST_CFG")!));

    [DatabaseFact]
    public void CarrierIsSavedReadUpdatedAndDeleted()
    {
        var repository = new CarrierRepository(Open(), Session);
        var id = repository.Insert(new Carrier
        {
            PersonType = "JURIDICA",
            TaxId = "11444777000161",
            Name = "Transportes Águia",
            Address = new Address { Street = "Rua B", State = "SP", City = "CAMPINAS" },
            Notes = "frágil",
        });

        var saved = repository.FindById(id)!;
        Assert.Equal("TRANSPORTES AGUIA", saved.Name);
        Assert.Equal("CAMPINAS", saved.Address.City);
        saved.TradeName = "Águia";
        repository.Update(saved);
        Assert.Equal("Águia", repository.FindById(id)!.TradeName);
        Assert.Contains(repository.Search("CNPJ", "11444", SearchMode.StartsWith).Rows, r => r[0] == id.ToString());

        repository.Delete(id);
        Assert.Null(repository.FindById(id));
    }

    [DatabaseFact]
    public void SupplierKeepsItsThreeAddresses()
    {
        var repository = new SupplierRepository(Open(), Session);
        var id = repository.Insert(new Supplier
        {
            TaxId = "11222333000181",
            Name = "Aços Brasil",
            Address = new Address { Street = "Rua 1", State = "SP", City = "CAMPINAS" },
            HasDifferentDeliveryAddress = true,
            DeliveryAddress = new Address { Street = "Rua 2", Number = "20" },
            HasDifferentBillingAddress = true,
            BillingAddress = new Address { Street = "Rua 3", Postcode = "01001000" },
            Carrier = "000001 - TRANSPORTADORA EXEMPLO",
            IsMicroEnterprise = true,
        });

        var saved = repository.FindById(id)!;
        Assert.Equal("ACOS BRASIL", saved.Name);
        Assert.Equal("20", saved.DeliveryAddress.Number);
        Assert.Equal("01001000", saved.BillingAddress.Postcode);
        Assert.Equal("000001 - TRANSPORTADORA EXEMPLO", saved.Carrier);
        Assert.True(saved.HasDifferentBillingAddress && saved.IsMicroEnterprise);
        repository.Update(saved);
        Assert.Equal(id, repository.FindIdByTaxId("11222333000181"));
        repository.ListInvoices(saved.TaxId, 2000);

        repository.Delete(id);
        Assert.Null(repository.FindById(id));
    }
}
