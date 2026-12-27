using A1.Core.Common;
using A1.Core.Customers;

namespace A1.Core.Sales;

/// <summary>A receivable of a customer that has not been paid, with its values as stored.</summary>
public sealed record OwedTitle(
    int Id, string CustomerName, string Number, DateOnly DueDate, decimal Value, string FineRate, string InterestRate,
    decimal Addition, decimal Rebate, decimal Deduction);

/// <summary>
/// The data of the VB6 "Gerenciador de Clientes" (menu "Gerenciador de Pré-Venda"): what one seller's customers
/// have bought, quoted and still owe. Each row of a list is the text of its columns.
/// </summary>
public interface ISalesDeskRepository
{
    /// <summary>The employees, as "001 - NAME".</summary>
    IReadOnlyList<LookupItem> Sellers();

    /// <summary>Id, name, document, phone, last contact, last purchase, overdue titles, titles to come due.</summary>
    IReadOnlyList<string[]> Customers(int sellerId, string name);

    /// <summary>Number, issue date, total, validity, invoice as "number [key]".</summary>
    IReadOnlyList<string[]> PreSales(int customerId, int year);

    /// <summary>The unpaid receivables of a customer due up to <paramref name="until"/>.</summary>
    IReadOnlyList<OwedTitle> OwedByCustomer(int customerId, DateOnly until);

    /// <summary>The unpaid receivables due up to <paramref name="until"/> of all the customers of a seller.</summary>
    IReadOnlyList<OwedTitle> OwedToSeller(int sellerId, DateOnly until);

    /// <summary>Id, date and time, text.</summary>
    IReadOnlyList<string[]> Contacts(int customerId);

    /// <summary>Records a contact with the customer, or changes the one with <paramref name="id"/>.</summary>
    void SaveContact(int id, int customerId, string text);

    void DeleteContact(int id);

    /// <summary>Id, customer, issue date, number, access key, pre-sale.</summary>
    IReadOnlyList<string[]> Invoices(int sellerId, string customerName);

    /// <summary>The fifteen columns of the lines of an invoice.</summary>
    IReadOnlyList<string[]> InvoiceItems(string accessKey);

    /// <summary>Access key, issue date, number, customer, product: lines whose product has all the words.</summary>
    IReadOnlyList<string[]> InvoicedProducts(int sellerId, string words);
}
