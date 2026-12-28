using System.Globalization;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>Prints the document of a title, chosen by its document type as in VB6.</summary>
internal static class TitleDocuments
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public static void Print(IWin32Window owner, Services services, int titleId, DateOnly on)
    {
        var title = services.Titles.Find(titleId) ?? throw new IssueException("Título não encontrado.");
        switch (Kind(services, title))
        {
            case "01":
                var (data, codes) = Slip(services.Boletos, titleId, title["DataQuitacao"] == "", on);
                BoletoPrinter.Preview(owner, data, codes);
                break;
            case "02":
                Duplicate(owner, services, title);
                break;
            case "03":
                break;
            default:
                throw new IssueException("Erro ao localizar documento de impressão.");
        }
    }

    /// <summary>
    /// Prints the documents of all the titles of an invoice. Bank slips go straight to the printer, chosen once,
    /// one after another.
    /// </summary>
    public static void PrintInvoice(IWin32Window owner, Services services, IReadOnlyList<int> titleIds, DateOnly on)
    {
        var slips = new List<(BoletoData Data, BoletoCodes Codes)>();
        foreach (var titleId in titleIds)
        {
            var title = services.Titles.Find(titleId) ?? throw new IssueException("Título não encontrado.");
            if (Kind(services, title) == "01")
            {
                slips.Add(Slip(services.Boletos, titleId, title["DataQuitacao"] == "", on));
            }
            else
            {
                Print(owner, services, titleId, on);
            }
        }

        if (slips.Count > 0)
        {
            using var document = BoletoPrinter.Document(slips);
            Common.Preview.Print(owner, document);
        }
    }

    // The first two characters of the document type say what is printed.
    private static string Kind(Services services, NfeRow title)
    {
        var type = int.TryParse(title["TpDocumento"], out var id)
            ? services.Rows.Get("financeirotipodocumento", id)?.GetValueOrDefault("Impressao") ?? ""
            : "";
        return type.Length >= 2 ? type[..2] : "";
    }

    private static void Duplicate(IWin32Window owner, Services services, NfeRow title)
    {
        if (title["ContaPR"] != "R")
        {
            throw new IssueException("Este tipo de documento só é permitido para documentos A RECEBER.");
        }

        var empty = new Dictionary<string, string>();
        var table = title["Tabela"].ToLowerInvariant();
        var payer = table is "clientes" or "fornecedores" or "transportadoras" && int.TryParse(title["idSacado"], out var id)
            ? services.Rows.Get(table, id)
            : null;
        DuplicatePrinter.Preview(
            owner, title, services.Rows.Get("empresas", services.CompanyId, shared: true) ?? empty, payer ?? empty);
    }

    // As VB6, printing a slip records its codes on the title.
    private static (BoletoData Data, BoletoCodes Codes) Slip(
        IBoletoRepository boletos, int titleId, bool open, DateOnly on)
    {
        var data = boletos.Load(titleId);
        if (open && data.Due < on && Messages.Confirm("Deseja imprimir o boleto com os valores atualizados?"))
        {
            // The updated copy is not stored: the title keeps its original due date and codes.
            var late = TitleRules.Late(data.Value, data.Due, on, data.Fine, data.Interest, 0, 0, 0);
            var charges = late.Fine + late.Interest;
            var updated = data with
            {
                Due = on,
                LateCharges = charges,
                Charged = data.Value + charges + data.Addition - data.Rebate - data.Deduction,
                Note3 = string.Create(Brazil, $"Vencimento / Valor original: {data.Due:dd/MM/yyyy} / {data.Value:#,##0.00}"),
            };
            return (updated, BoletoRules.Codes(updated));
        }

        var codes = BoletoRules.Codes(data);
        boletos.SaveCodes(data.TitleId, codes);
        return (data, codes);
    }
}
