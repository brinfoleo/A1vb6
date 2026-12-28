using A1.Core.Stock;
using System.Globalization;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Sales;

namespace A1.Core.Finance;

/// <summary>Which date a search of titles is filtered on.</summary>
public enum TitleDate
{
    Due,
    Issue,
    Settlement,
}

/// <summary>
/// <paramref name="Kind"/> is "P" (payable), "R" (receivable) or empty; <paramref name="Settled"/> is null for
/// both open and settled titles.
/// </summary>
public sealed record TitleFilter(
    TitleDate Date, DateOnly? From, DateOnly? To, string Kind, bool? Settled, string Name, string Document)
{
    // The rest of the VB6 filter screen; empty means no restriction.

    /// <summary>"F" (fixed) or "V" (variable).</summary>
    public string Fixed { get; init; } = "";
    public IReadOnlyList<int> DocumentTypes { get; init; } = [];
    public IReadOnlyList<int> CostCentres { get; init; } = [];

    /// <summary>Each code also matches the accounts below it.</summary>
    public IReadOnlyList<string> ChartCodes { get; init; } = [];
    public IReadOnlyList<string> Names { get; init; } = [];
    public decimal? ValueFrom { get; init; }
    public decimal? ValueTo { get; init; }
    public string BankNumber { get; init; } = "";
}

/// <summary>What the operator types for a payable or receivable title (VB6 formFinanceiroContasPRCadastro).</summary>
public sealed record TitleData
{
    public int Id { get; init; }
    public bool Payable { get; init; }
    public DateOnly Issued { get; init; }
    public DateOnly Due { get; init; }
    public string InvoiceNumber { get; init; } = "";
    public decimal InvoiceValue { get; init; }
    public string Number { get; init; } = "";
    public decimal Value { get; init; }

    /// <summary>"Clientes", "Fornecedores" and so on; empty for a name that is not registered.</summary>
    public string PartyTable { get; init; } = "";
    public int PartyId { get; init; }
    public string PartyName { get; init; } = "";
    public string PartyTaxId { get; init; } = "";
    public int AccountId { get; init; }
    public int CostCentreId { get; init; }
    public int DocumentTypeId { get; init; }
    public int ChartId { get; init; }
    public string ChartCode { get; init; } = "";
    public string DigitableLine { get; init; } = "";
    public string BankNumber { get; init; } = "";
    public string Fine { get; init; } = "";
    public string Interest { get; init; } = "";
    public int ProtestDays { get; init; }
    public int BankId { get; init; }
    public decimal Addition { get; init; }
    public decimal Rebate { get; init; }
    public decimal Deduction { get; init; }
    public decimal LateCharges { get; init; }
    public decimal Charged { get; init; }
    public string Notes { get; init; } = "";
    public DateOnly? SettledOn { get; init; }
    public int SettlementAccountId { get; init; }
}

public sealed record LateAmounts(int Days, decimal Interest, decimal Fine, decimal Adjustment, decimal Total);

public sealed record TitleLists(
    IReadOnlyList<LookupItem> Accounts, IReadOnlyList<LookupItem> CostCentres,
    IReadOnlyList<LookupItem> DocumentTypes, IReadOnlyList<LookupItem> Chart, IReadOnlyList<LookupItem> Banks);

/// <summary>A line of the account ledger.</summary>
public sealed record LedgerEntry(
    string Date, string Document, string Description, bool Credit, string Value, string Balance, int Id = 0,
    int DocumentType = 0);

/// <summary>The sums of the statement of an account (VB6 formFinanceiroContaExtrato).</summary>
public static class LedgerRules
{
    /// <summary>
    /// "Agrupar Movimento": one line for each day, document type and side, with the values added up. Such a line
    /// has no document number or balance, and is described by its document type.
    /// </summary>
    public static IReadOnlyList<LedgerEntry> Group(
        IEnumerable<LedgerEntry> entries, IReadOnlyDictionary<int, string> documentTypes) =>
    [
        .. entries.GroupBy(e => (e.Date, e.DocumentType, e.Credit)).Select(g => new LedgerEntry(
            g.Key.Date, "", documentTypes.GetValueOrDefault(g.Key.DocumentType, ""), g.Key.Credit,
            g.Sum(e => ProductRules.Number(e.Value)).ToString("0.00", CultureInfo.InvariantCulture), "",
            g.First().Id, g.Key.DocumentType)),
    ];

    /// <summary>The balance after each entry, taken in the order given and starting from nothing.</summary>
    public static IReadOnlyList<decimal> Balances(IEnumerable<(bool Credit, decimal Value)> entries)
    {
        var balance = 0m;
        return [.. entries.Select(e => balance += e.Credit ? e.Value : -e.Value)];
    }
}

public interface ITitleRepository
{
    IReadOnlyList<NfeRow> Search(TitleFilter filter, int limit);

    NfeRow? Find(int id);

    TitleLists Lists();

    /// <summary>The names on the stored titles that start with, or contain, the text.</summary>
    IReadOnlyList<string> Names(string text, bool anywhere);

    IReadOnlyList<LookupItem> Parties(string table, string namePrefix);

    string PartyTaxId(string table, int id);

    /// <summary>Stores the title and, when it is settled or reopened, moves the account balance.</summary>
    int Save(TitleData title);

    void Delete(int id);

    /// <summary>Settles open titles at their face value and returns how many.</summary>
    int Settle(IReadOnlyList<int> ids, DateOnly on, int accountId);

    IReadOnlyList<LedgerEntry> Ledger(int accountId, DateOnly from, DateOnly to);

    /// <summary>The stored balance of an account.</summary>
    decimal Balance(int accountId);

    /// <summary>The balance that all the entries of the account add up to.</summary>
    decimal CalculatedBalance(int accountId);

    /// <summary>Rewrites the balance of every entry of the account, and of the account, from its entries.</summary>
    void RecalculateBalance(int accountId);

    /// <summary>A manual entry on an account (VB6 formFinanceiroContaMov).</summary>
    void Post(int accountId, bool credit, DateOnly date, string document, string description, decimal value);
}

public static class TitleRules
{
    /// <summary>
    /// Fine and daily interest of a title on a date, as VB6 AtualizaCobranca: a title due at a weekend
    /// may be paid on the following Monday without charges.
    /// </summary>
    public static LateAmounts Late(
        decimal value, DateOnly due, DateOnly on, string fineRate, string interestRate, decimal addition,
        decimal rebate, decimal deduction, int decimals = 2)
    {
        var working = due.DayOfWeek switch
        {
            DayOfWeek.Sunday => due.AddDays(1),
            DayOfWeek.Saturday => due.AddDays(2),
            _ => due,
        };
        var from = on > working ? due : working;
        var days = Math.Max(0, on.DayNumber - from.DayNumber);
        decimal fine = 0, interest = 0;
        if (days > 0)
        {
            fine = Round(Round(value * Rate(fineRate), decimals) / 100, decimals);
            interest = Round(value * Rate(interestRate) / 100, decimals) * days;
        }

        var adjustment = Round(fine + interest, decimals) + addition - rebate - deduction;
        return new LateAmounts(days, interest, fine, adjustment, Round(value + adjustment, decimals));
    }

    /// <summary>The amount charged: the value plus additions and late charges, less rebates.</summary>
    public static decimal Charged(TitleData title) =>
        title.Value + title.Addition + title.LateCharges - title.Rebate - title.Deduction;

    public static string? Problem(TitleData title)
    {
        if (title.DocumentTypeId == 0)
        {
            return "Selecione o tipo de documento.";
        }

        if (title.Issued > title.Due)
        {
            return "A data de emissão não pode ser posterior à data de vencimento.";
        }

        if (title.PartyId == 0 && title.PartyTable.Trim() != "")
        {
            return "O Sacado/Cedente não está vinculado ao banco de dados. Favor verificar!";
        }

        if (title.PartyName.Trim() == "")
        {
            return "Informe o Sacado/Cedente.";
        }

        return title.SettledOn is not null && title.SettlementAccountId == 0
            ? "Selecione uma conta para lançamento da quitação!"
            : null;
    }

    private static decimal Rate(string text) => decimal.TryParse(
        text.Replace(",", ".").Replace("%", "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var rate)
        ? Round(rate, 3) : 0;

    private static decimal Round(decimal value, int decimals) => PreSaleRules.Round(value, decimals);
}
