using System.Drawing.Printing;
using System.Globalization;
using A1.Core.Common;
using A1.Core.Registers;

namespace A1.Desktop.Invoicing;

/// <summary>The letter sent to the recipient of a corrected invoice (VB6 rptNFeCC).</summary>
internal static class CorrectionLetterPrinter
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public static void Preview(IWin32Window owner, Row letter, string companyName, string companyDocument, string town)
    {
        using var document = new PrintDocument { DocumentName = "Carta de Correção" };
        document.DefaultPageSettings.Margins = new Margins(70, 70, 60, 60);
        document.PrintPage += (_, e) => Draw(e.Graphics!, e.MarginBounds, letter, companyName, companyDocument, town, DateTime.Today);
        using var preview = new PrintPreviewDialog { Document = document, WindowState = FormWindowState.Maximized };
        preview.ShowDialog(owner);
    }

    internal static void Draw(
        Graphics page, Rectangle area, Row letter, string companyName, string companyDocument, string town, DateTime today)
    {
        using var body = new Font("Arial", 10F);
        using var bold = new Font("Arial", 10F, FontStyle.Bold);
        using var heading = new Font("Arial", 12F, FontStyle.Bold);
        float y = area.Top;

        void Write(string text, Font font, float after = 6, StringAlignment alignment = StringAlignment.Near)
        {
            using var format = new StringFormat { Alignment = alignment };
            var height = page.MeasureString(text, font, area.Width, format).Height;
            page.DrawString(text, font, Brushes.Black, new RectangleF(area.Left, y, area.Width, height), format);
            y += height + after;
        }

        Write($"{town}, {today.ToString("dd 'de' MMMM 'de' yyyy", Brazil)}".ToUpper(Brazil), body, 24, StringAlignment.Far);
        Write($"CARTA DE CORREÇÃO EM DOCUMENTOS FISCAIS N°.{letter.Id:00000}", heading, 24, StringAlignment.Center);
        Write(letter["Nome"], bold, 2);
        Write($"CNPJ/CPF: {TaxNumber(letter["Doc"])}", body, 24);
        Write("Dados da Nota Fiscal", bold);
        page.DrawLine(Pens.Black, area.Left, y, area.Right, y);
        y += 8;
        Write($"Chave de Acesso: {letter["ChvNFe"]}", body);
        Write($"Protocolo de Autorização: {letter["nProt"]}", body);
        Write($"Data de Emissão: {Day(letter["dEmi"])}", body);
        Write($"Numero da Nota Fiscal: {letter["nNF"]}", body, 24);
        Write("RETIFICAÇÕES A SEREM CONSIDERADAS", bold);
        page.DrawLine(Pens.Black, area.Left, y, area.Right, y);
        y += 8;
        Write(letter["Correcao"], body, 30);
        Write("QUANDO NECESSÁRIO, SERÁ EMITIDA NOTA FISCAL COMPLEMENTAR.", body, 16);
        Write("Para evitar-se qualquer sanção fiscal, solicitamos acusarem o recebimento desta.", body, 30);
        Write("Atenciosamente,", body, 48);
        Write(companyName.ToUpper(Brazil), bold, 2);
        Write(TaxNumber(companyDocument), body);
    }

    private static string Day(string stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            : stored;

    private static string TaxNumber(string digits)
    {
        var d = new string([.. digits.Where(char.IsAsciiDigit)]);
        return d.Length switch
        {
            14 => $"{d[..2]}.{d[2..5]}.{d[5..8]}/{d[8..12]}-{d[12..]}",
            11 => $"{d[..3]}.{d[3..6]}.{d[6..9]}-{d[9..]}",
            _ => digits,
        };
    }
}
