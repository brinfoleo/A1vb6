using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Data.Tests;

/// <summary>Skipped unless A1_TEST_CFG points to the A1.cfg of a disposable database.</summary>
public sealed class DatabaseFactAttribute : FactAttribute
{
    public DatabaseFactAttribute()
    {
        if (Environment.GetEnvironmentVariable("A1_TEST_CFG") is null)
        {
            Skip = "A1_TEST_CFG is not set.";
        }
    }
}

public class CustomerRepositoryTests
{
    private static readonly Session Session = new(1, 1);

    private static Database Open() =>
        new(DatabaseSettings.Load(Environment.GetEnvironmentVariable("A1_TEST_CFG")!));

    [DatabaseFact]
    public void CustomerIsSavedReadUpdatedAndDeleted()
    {
        var repository = new CustomerRepository(Open(), Session);
        var customer = new Customer
        {
            TaxId = "11444777000161",
            Name = "Peças São João",
            PersonType = "Juridica",
            Address = new Address { Street = "Rua A", Number = "1", State = "SP", City = "SAO PAULO" },
            CostCentreId = 2,
            CreditLimit = "R$ 1.000,00",
            IsMicroEnterprise = true,
        };

        var id = repository.Insert(customer);
        var saved = repository.FindById(id)!;
        Assert.Equal("PECAS SAO JOAO", saved.Name);
        Assert.Equal(2, saved.CostCentreId);
        Assert.True(saved.IsMicroEnterprise);
        Assert.Equal(id, repository.FindIdByTaxId(customer.TaxId));

        saved.Name = "Peças d'Ávila";
        repository.Update(saved);
        Assert.Equal("Peças d´Ávila", repository.FindById(id)!.Name);

        var found = repository.Search("xNome", "Ávila peças", SearchMode.AnyPart);
        Assert.Contains(found.Rows, row => row[0] == id.ToString());
        Assert.Empty(repository.Search("xNome", "%", SearchMode.StartsWith).Rows);

        repository.Delete(id);
        Assert.Null(repository.FindById(id));
        new AuditLog(Open(), Session).RecordDeletion("test");
    }

    [DatabaseFact]
    public void LookupsAndHistoryRun()
    {
        var lookups = new LookupRepository(Open(), Session);
        foreach (var kind in Enum.GetValues<LookupKind>())
        {
            lookups.Find(kind, 1);
        }

        lookups.Carriers("");
        lookups.CostCentres();
        lookups.PaymentTerms();
        lookups.DocumentTypes();
        lookups.Accounts();
        lookups.SalesReps();
        lookups.States();
        lookups.Cities("SP");
        lookups.CompanyLocation();
        new PermissionRepository(Open(), Session).For("formClientes");
        new CustomerRepository(Open(), Session).ListInvoices(1, 2000);
    }
}
