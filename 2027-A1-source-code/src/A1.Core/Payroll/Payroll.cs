using A1.Core.Customers;

namespace A1.Core.Payroll;

public sealed record PayrollLine(int Id, string Description, decimal Value, bool Credit);

public sealed record Employee(
    int Id, string Name, string TaxId, string Job, string WorkingHours, decimal Salary, bool OnTimesheet);

/// <summary>An invoice that earns commission.</summary>
public sealed record CommissionInvoice(
    string AccessKey, string Number, string Date, string Customer, decimal Products,
    IReadOnlyList<CommissionItem> Items)
{
    public decimal Commission => Items.Sum(i => i.Commission);
}

/// <summary>An item of such an invoice, with the commission stored on it.</summary>
public sealed record CommissionItem(int Id, string Description, decimal Value, decimal Rate, decimal Commission);

public static class CommissionRules
{
    /// <summary>The commission of an item at a percentage, to the cent.</summary>
    public static decimal ItemValue(decimal value, decimal rate) =>
        Math.Round(value * rate / 100, 2, MidpointRounding.AwayFromZero);
}

/// <summary>Either a range of invoice numbers or a period of issue.</summary>
public sealed record CommissionFilter(
    int EmployeeId, int? FirstNumber, int? LastNumber, DateOnly From, DateOnly To, bool FiscalOnly,
    bool FinancialOnly);

public interface IPayrollRepository
{
    IReadOnlyList<LookupItem> EmployeeNames();

    IReadOnlyList<Employee> Employees();

    /// <summary>The employees who earn commission.</summary>
    IReadOnlyList<Employee> Sellers();

    IReadOnlyList<PayrollLine> Lines(int employeeId, string monthYear);

    void Save(int employeeId, string monthYear, PayrollLine line, string document = "");

    void Delete(int lineId);

    IReadOnlyList<CommissionInvoice> Commission(CommissionFilter filter);

    void ChangeSeller(string accessKey, int employeeId);

    void ChangeCommission(int itemId, decimal rate, decimal value);
}
