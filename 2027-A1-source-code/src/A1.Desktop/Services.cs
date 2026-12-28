using A1.Core.Carriers;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Registers;
using A1.Core.Sales;
using A1.Core.Stock;
using A1.Core.Users;
using A1.Core.Suppliers;
using A1.Data;

namespace A1.Desktop;

/// <summary>The objects the screens depend on, built in one place.</summary>
internal sealed class Services(Database database, Session session, A1.Core.Finance.BancoDoBrasilSettings? bank)
{
    public A1.Core.Finance.BancoDoBrasilSettings? Bank { get; } = bank;
    public IPreSaleRepository PreSales { get; } = new PreSaleRepository(database, session);
    public INfeIssueRepository Issue { get; } = new NfeIssueRepository(database, session);
    public INfeEventRepository InvoiceEvents { get; } = new NfeEventRepository(database, session);
    public A1.Core.Finance.ITitleRepository Titles { get; } = new TitleRepository(database, session);
    public A1.Core.Finance.IBoletoRepository Boletos { get; } = new BoletoRepository(database, session);
    public A1.Core.Stock.IStockRepository Stock { get; } = new StockRepository(database, session);
    public A1.Core.Payroll.IPayrollRepository Payroll { get; } = new PayrollRepository(database, session);
    public A1.Core.Common.IRowStore Rows { get; } = new RowStore(database, session);
    public CompanyRateColumns CompanyRateColumns { get; } = new(database);
    public A1.Core.Finance.IRecurringRepository Recurring { get; } = new RecurringRepository(database, session);
    public ISalesDeskRepository SalesDesk { get; } = new SalesDeskRepository(database, session);
    public A1.Core.Reports.IAnalysisRepository Analyses { get; } = new AnalysisRepository(database, session);
    public A1.Core.Users.IStationRepository Station { get; } = new StationRepository(database, session);
    public BackupService Backup { get; } = new(database);
    public int CompanyId => session.CompanyId;

    /// <summary>The setting "Mostrar icone para Manutenção de Tabela", which VB6 applies to every toolbar.</summary>
    public bool ShowTableMaintenance => Rows.Rows("configuracoes").FirstOrDefault()
        ?.GetValueOrDefault("MenuManutencaoTabelas") is not (null or "" or "0" or "False");

    public int UserId => session.UserId;
    public ITaxRepository Taxes { get; } = new TaxRepository(database, session);
    public A1.Core.Reports.IReportRepository Reports { get; } = new ReportRepository(database, session);
    public A1.Core.Invoicing.IEntryRepository Entries { get; } = new EntryRepository(database, session);
    public INfeRepository Invoices { get; } = new NfeRepository(database, session);
    public ICustomerRepository Customers { get; } = new CustomerRepository(database, session);
    public ITableRepository Table(TableDefinition definition) => new TableRepository(database, session, definition);
    public IUserRepository Users { get; } = new UserRepository(database);
    public IProductRepository Products { get; } = new ProductRepository(database, session);
    public ISupplierRepository Suppliers { get; } = new SupplierRepository(database, session);
    public ICarrierRepository Carriers { get; } = new CarrierRepository(database, session);
    public ILookupRepository Lookups { get; } = new LookupRepository(database, session);
    public IPermissionRepository Permissions { get; } = new PermissionRepository(database, session);
    public IAuditLog Audit { get; } = new AuditLog(database, session);
}
