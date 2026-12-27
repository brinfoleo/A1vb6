using System.Drawing.Printing;
using System.Globalization;
using A1.Core.Common;
using A1.Core.Invoicing;

namespace A1.Desktop.Finance;

/// <summary>The duplicata of a receivable title (VB6 rptFatura): two copies on one A4 page.</summary>
internal static class DuplicatePrinter
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public static void Preview(
        IWin32Window owner, NfeRow title, IReadOnlyDictionary<string, string> company,
        IReadOnlyDictionary<string, string> payer)
    {
        using var document = Document(title, company, payer);
        using var preview = new PrintPreviewDialog { Document = document, Width = 900, Height = 800 };
        preview.ShowDialog(owner);
    }

    public static PrintDocument Document(
        NfeRow title, IReadOnlyDictionary<string, string> company, IReadOnlyDictionary<string, string> payer)
    {
        var document = new PrintDocument { DocumentName = "Duplicata_" + title["NumDuplicata"].Replace('/', '-') };
        document.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
        document.OriginAtMargins = false;
        document.PrintPage += (_, e) =>
        {
            var graphics = e.Graphics!;
            graphics.PageUnit = GraphicsUnit.Millimeter;
            Draw(graphics, title, company, payer);
        };
        return document;
    }

    public static void Draw(
        Graphics graphics, NfeRow title, IReadOnlyDictionary<string, string> company,
        IReadOnlyDictionary<string, string> payer)
    {
        Copy(graphics, title, company, payer, 10);
        using var cut = new Pen(Color.Gray, 0.1F) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash };
        graphics.DrawLine(cut, 10, 148, 200, 148);
        Copy(graphics, title, company, payer, 158);
    }

    private static void Copy(
        Graphics graphics, NfeRow title, IReadOnlyDictionary<string, string> company,
        IReadOnlyDictionary<string, string> payer, float top)
    {
        string Company(string column) => company.GetValueOrDefault(column) ?? "";
        string Payer(string column) => payer.GetValueOrDefault(column) ?? "";
        static decimal Number(string stored) =>
            decimal.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;
        static string Money(decimal value) => "R$ " + value.ToString("#,##0.00", Brazil);
        static string Day(string stored) =>
            DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var day)
                ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : stored;

        using var pen = new Pen(Color.Black, 0.2F);
        using var label = new Font("Arial", 6);
        using var value = new Font("Arial", 9);
        using var bold = new Font("Arial", 11, FontStyle.Bold);

        void Box(float x, float y, float width, float height, string caption, string text)
        {
            graphics.DrawRectangle(pen, x, top + y, width, height);
            graphics.DrawString(caption, label, Brushes.Black, x + 0.5F, top + y + 0.5F);
            graphics.DrawString(text, value, Brushes.Black, new RectangleF(x + 0.5F, top + y + 3.5F, width - 1, height - 4));
        }

        var charged = Number(title["VlCobrado"]) is var amount && amount != 0 ? amount : Number(title["VlDuplicata"]);
        graphics.DrawString(Company("Nome"), bold, Brushes.Black, 10, top);
        graphics.DrawString(
            $"{Company("Lgr")}, {Company("Nro")} - {Company("Bairro")} - {Company("Mun")}/{Company("UF")}\n" +
            $"CNPJ {Company("CNPJ")}   IE {Company("IE")}   Fone {Company("Fone")}",
            value, Brushes.Black, 10, top + 6);
        graphics.DrawString("DUPLICATA", bold, Brushes.Black, 165, top);
        graphics.DrawString("Emissão: " + Day(title["Emissao"]), value, Brushes.Black, 165, top + 6);

        Box(10, 17, 38, 11, "N. DA FATURA", title["NumFatura"]);
        Box(48, 17, 38, 11, "VALOR DA FATURA", Money(Number(title["VlFatura"])));
        Box(86, 17, 38, 11, "N. DA DUPLICATA", title["NumDuplicata"]);
        Box(124, 17, 38, 11, "VALOR DA DUPLICATA", Money(charged));
        Box(162, 17, 38, 11, "VENCIMENTO", Day(title["Vencimento"]));

        Box(10, 30, 190, 11, "SACADO", title["Nome"]);
        Box(10, 41, 190, 11, "ENDEREÇO", $"{Payer("xLgr")} {Payer("nro")} {Payer("xCpl")}".Trim());
        Box(10, 52, 95, 11, "MUNICÍPIO", Payer("xMun"));
        Box(105, 52, 20, 11, "ESTADO", Payer("UF"));
        Box(125, 52, 75, 11, "CEP", Payer("CEP"));
        Box(10, 63, 95, 11, "CNPJ / CPF", title["CNPJ"]);
        Box(105, 63, 95, 11, "INSCRIÇÃO ESTADUAL", Payer("IE"));

        var words = AmountInWords.Reais(charged).ToUpper(Brazil) + " ";
        Box(10, 76, 190, 14, "VALOR POR EXTENSO", words.PadRight(160, '*'));
        Box(10, 92, 190, 14, "OBSERVAÇÕES", title["Obs"]);
        graphics.DrawString(
            "Reconheço(emos) a exatidão desta duplicata de venda mercantil, na importância acima, que pagarei(emos) " +
            "à empresa emitente ou à sua ordem, na praça e vencimento indicados.",
            value, Brushes.Black, new RectangleF(10, top + 109, 190, 10));
        graphics.DrawLine(pen, 10, top + 128, 60, top + 128);
        graphics.DrawString("Data do aceite", label, Brushes.Black, 10, top + 129);
        graphics.DrawLine(pen, 90, top + 128, 200, top + 128);
        graphics.DrawString("Assinatura do sacado", label, Brushes.Black, 90, top + 129);
    }
}
