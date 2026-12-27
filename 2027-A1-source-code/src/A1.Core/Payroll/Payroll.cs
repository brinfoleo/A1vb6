using A1.Core.Customers;

namespace A1.Core.Payroll;

public sealed record PayrollLine(int Id, string Description, decimal Value, bool Credit);

public sealed record Employee(
    int Id, string Name, string TaxId, string Job, string WorkingHours, decimal Salary, bool OnTimesheet);

/// <summary>An invoice that earns commission.</summary>
public sealed record CommissionInvoice(
    string Number, string Date, string Customer, decimal Products, decimal Commission);

/// <summary>Either a range of invoice numbers or a period of issue.</summary>
public sealed record CommissionFilter(
    int EmployeeId, int? FirstNumber, int? LastNumber, DateOnly From, DateOnly To, bool FiscalOnly,
    bool FinancialOnly);

public interface IPayrollRepository
{
    IReadOnlyList<LookupItem> EmployeeNames();

    IReadOnlyList<Employee> Employees();

    IReadOnlyList<PayrollLine> Lines(int employeeId, string monthYear);

    void Save(int employeeId, string monthYear, PayrollLine line, string document = "");

    void Delete(int lineId);

    IReadOnlyList<CommissionInvoice> Commission(CommissionFilter filter);

    void ChangeSeller(string accessKey, int employeeId);
}
