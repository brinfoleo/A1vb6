using System.Globalization;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>The cancellation protocol of an invoice (VB6 rptNFeProtCanc).</summary>
internal static class CancellationProtocolPrinter
{
    public static IReadOnlyList<string[]> Lines(NfeRow invoice)
    {
        var issued = DateTime.TryParse(invoice["ide_dEmi"], CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            : invoice["ide_dEmi"];
        return
        [
            ["Nome/Razão Social:", invoice["dest_xNome"]],
            ["Num. Nota Fiscal:", invoice["ide_nNF"]],
            ["Data de Emissão:", issued],
            ["Versão da Nota:", invoice["Versao"]],
            ["Chave de Acesso:", invoice["IdNFe"]],
            ["Protocolo de Autorização:", $"{invoice["nProt"]}  {invoice["dhProt"]}".Trim()],
            ["Protocolo de Cancelamento:", $"{invoice["canc_nProt"]}  {invoice["canc_dhRecbto"]}".Trim()],
            ["Justificativa:", invoice["canc_xJust"]],
            ["Status:", invoice["canc_Status"] == "" ? "Cancelamento ainda não confirmado pela SEFAZ" : invoice["canc_Status"]],
        ];
    }

    public static void Preview(IWin32Window owner, NfeRow invoice) => Grids.Print(
        owner, [("Protocolo de Cancelamento", 190), ("", 500)], Lines(invoice), "Protocolo de Cancelamento", []);
}
