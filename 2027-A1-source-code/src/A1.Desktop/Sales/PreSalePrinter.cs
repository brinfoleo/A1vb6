using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Globalization;
using System.Reflection;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Core.Sales;
using A1.Desktop.Common;

namespace A1.Desktop.Sales;

/// <summary>
/// The quotation/order and the packing list (romaneio), laid out as the VB6 report rptPreVenda.
/// Positions are the twips of that report, drawn on A4.
/// </summary>
internal sealed class PreSalePrinter(Services services, PreSale preSale, bool withPrices)
{
    private const float TwipsPerMm = 56.6929F;
    private const float Left = 12, Top = 10, FooterTop = 283;
    private const float ReportHeader = 1469, PageHeader = 1920, Item = 931, Closing = 5955;
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private IReadOnlyDictionary<string, string> _company = new Dictionary<string, string>();
    private string _address = "";
    private List<(int First, int Count, bool Closing)> _pages = [];
    private int _page;

    public void Preview(IWin32Window owner)
    {
        using var document = Document();
        Common.Preview.Show(owner, document);
    }

    public PrintDocument Document()
    {
        var document = new PrintDocument { DocumentName = $"Documento_{preSale.Id:0000000000}-{preSale.IssueDate:dd_MM_yyyy}" };
        document.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
        document.OriginAtMargins = false;
        document.BeginPrint += (_, _) => _page = 0;
        document.PrintPage += (_, e) =>
        {
            var graphics = e.Graphics!;
            graphics.PageUnit = GraphicsUnit.Millimeter;
            e.HasMorePages = DrawPage(graphics);
        };
        return document;
    }

    /// <summary>Draws the next page; true when there are more.</summary>
    public bool DrawPage(Graphics g)
    {
        if (_page == 0)
        {
            Load();
            _pages = Paginate(g);
        }

        var (first, count, closing) = _pages[_page];
        g.SmoothingMode = SmoothingMode.AntiAlias;
        var y = Top;
        if (_page == 0)
        {
            Heading(g, y);
            y += Mm(ReportHeader);
        }

        Customer(g, y);
        y += Mm(PageHeader);
        for (var i = first; i < first + count; i++)
        {
            y += Line(g, preSale.Items[i], y);
        }

        if (closing)
        {
            Totals(g, y);
        }

        Footer(g, _page + 1, _pages.Count);
        _page++;
        return _page < _pages.Count;
    }

    private void Load()
    {
        _company = services.Rows.Get("empresas", services.CompanyId, shared: true) ?? new Dictionary<string, string>();
        var customer = services.Customers.FindById(preSale.CustomerId);
        _address = customer is null
            ? ""
            : $"{customer.Address.Street} {customer.Address.Number} {customer.Address.Complement}".Trim();
    }

    // The closing block is never split, so it may take a page of its own.
    private List<(int, int, bool)> Paginate(Graphics g)
    {
        var pages = new List<(int, int, bool)>();
        var (first, used) = (0, Top + Mm(ReportHeader + PageHeader));
        for (var i = 0; i < preSale.Items.Count; i++)
        {
            var height = Height(g, preSale.Items[i]);
            if (used + height > FooterTop && i > first)
            {
                pages.Add((first, i - first, false));
                (first, used) = (i, Top + Mm(PageHeader));
            }

            used += height;
        }

        if (used + Mm(Closing) > FooterTop)
        {
            pages.Add((first, preSale.Items.Count - first, false));
            pages.Add((preSale.Items.Count, 0, true));
        }
        else
        {
            pages.Add((first, preSale.Items.Count - first, true));
        }

        return pages;
    }

    // The item columns have no currency sign.
    private static string Amount(decimal value) => value.ToString("#,##0.00", Brazil);

    private static float Mm(float twips) => twips / TwipsPerMm;

    private string Company(string column) => _company.TryGetValue(column, out var value) ? value : "";

    private static void Text(
        Graphics g, string text, float x, float top, float left, float y, float width, float height = 225,
        float points = 8.25F, bool bold = false, StringAlignment alignment = StringAlignment.Near, Brush? brush = null)
    {
        using var font = new Font("Arial", points, bold ? FontStyle.Bold : FontStyle.Regular);
        using var format = new StringFormat { Alignment = alignment, Trimming = StringTrimming.EllipsisCharacter };
        if (height <= 285)
        {
            // A single line: a label slightly wider than its box must not wrap out of sight.
            format.FormatFlags = StringFormatFlags.NoWrap;
            format.Trimming = StringTrimming.None;
            if (alignment == StringAlignment.Near)
            {
                format.FormatFlags |= StringFormatFlags.NoClip;
            }
        }

        // The boxes of the report are tight: a little slack keeps GDI+ from dropping the last line.
        g.DrawString(text, font, brush ?? Brushes.Black,
            new RectangleF(x + Mm(left), top + Mm(y), Mm(width), Mm(height) + 1), format);
    }

    private static void Box(Graphics g, float top, float left, float y, float width, float height)
    {
        var (x, t, w, h, r) = (Left + Mm(left), top + Mm(y), Mm(width), Mm(height), 3F);
        using var path = new GraphicsPath();
        path.AddArc(x, t, r, r, 180, 90);
        path.AddArc(x + w - r, t, r, r, 270, 90);
        path.AddArc(x + w - r, t + h - r, r, r, 0, 90);
        path.AddArc(x, t + h - r, r, r, 90, 90);
        path.CloseFigure();
        using var pen = new Pen(Color.Black, 0.2F);
        g.DrawPath(pen, path);
    }

    private static void Rule(Graphics g, float top, float x1, float y1, float x2, float y2, float thickness = 0.2F)
    {
        using var pen = new Pen(Color.Black, thickness);
        g.DrawLine(pen, Left + Mm(x1), top + Mm(y1), Left + Mm(x2), top + Mm(y2));
    }

    // The logo and the company on the left, the kind of document on the right.
    private void Heading(Graphics g, float top)
    {
        Box(g, top, 71, 71, 7674, 1350);
        Box(g, top, 7865, 70, 2552, 1350);
        var logo = Company("fLogotipo");
        var drawn = false;
        if (File.Exists(logo))
        {
            try
            {
                using var image = Image.FromFile(logo);
                var scale = Math.Min(Mm(4020) / image.Width, Mm(1100) / image.Height);
                g.DrawImage(image, Left + Mm(120), top + Mm(200), image.Width * scale, image.Height * scale);
                drawn = true;
            }
            catch (OutOfMemoryException)
            {
                // Not a picture GDI+ can read: the name is printed instead.
            }
        }

        if (!drawn)
        {
            Text(g, Company("Nome"), Left, top, 150, 350, 3950, 900, 11, bold: true);
        }

        string[] lines =
        [
            $"CNPJ: {Company("CNPJ")}  I.E.: {Company("IE")}",
            $"{Company("Lgr")} n. {Company("Nro")}  -  {Company("Bairro")}",
            $"{Company("Mun")} - {Company("UF")}  CEP:{Company("CEP")}",
            $"Tel.: {Company("Fone")}",
            $"e-mail: {Company("Mail")}",
        ];
        for (var i = 0; i < lines.Length; i++)
        {
            Text(g, lines[i], Left, top, 4237, 242 + i * 225, 3480);
        }

        var kind = !withPrices ? "ROMANEIO" : preSale.Status switch { 1 => "Orçamento", 2 => "Pedido", _ => "PRE-VENDA" };
        Text(g, kind, Left, top, 7936, 212, 2421, 405, 14.25F, bold: true, alignment: StringAlignment.Center);
        Text(g, "Numero:", Left, top, 7936, 793, 760);
        Text(g, preSale.Id.ToString("00000", CultureInfo.InvariantCulture), Left, top, 8715, 733, 1617, 285, 12, bold: true);
        Text(g, "Data:", Left, top, 8134, 1133, 500);
        Text(g, preSale.IssueDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), Left, top, 8715, 1133, 1200);
    }

    // The customer and the titles of the columns, repeated on every page.
    private void Customer(Graphics g, float top)
    {
        Box(g, top, 42, 128, 10375, 840);
        Rule(g, top, 7654, 142, 7654, 960);
        Text(g, "Cliente:", Left, top, 62, 184, 871, alignment: StringAlignment.Far);
        Text(g, "Endereço:", Left, top, 62, 425, 871, alignment: StringAlignment.Far);
        Text(g, "CPF/CNPJ:", Left, top, 62, 638, 871, alignment: StringAlignment.Far);
        Text(g, preSale.CustomerName, Left, top, 992, 184, 6620, bold: true);
        Text(g, _address, Left, top, 992, 423, 6592);
        Text(g, preSale.TaxId, Left, top, 992, 638, 2906, bold: true);
        Text(g, "Telefone:", Left, top, 3967, 638, 871, alignment: StringAlignment.Far);
        Text(g, preSale.Phone, Left, top, 4897, 638, 2622);
        Text(g, "Sua Referencia", Left, top, 7709, 113, 1695);
        Text(g, preSale.CustomerReference, Left, top, 7725, 326, 2620, 610, 9.75F, bold: true);

        using var grey = new SolidBrush(Color.FromArgb(160, 160, 160));
        g.FillRectangle(grey, Left + Mm(71), top + Mm(1205), Mm(10416), Mm(354));
        Text(g, "PRODUTOS", Left, top, 71, 1215, 10416, 354, 11, bold: true, alignment: StringAlignment.Center,
            brush: Brushes.White);

        void Title(string text, float x, float width, StringAlignment alignment = StringAlignment.Near) =>
            Text(g, text, Left, top, x, 1630, width, 213, 7.5F, bold: true, alignment: alignment);
        Title("Quantidade", 99, 1000);
        Title("Unid.", 1105, 560);
        Title("Descrição", 1699, 4650, StringAlignment.Center);
        if (withPrices)
        {
            Title("Vl. Unitario", 6490, 1474, StringAlignment.Far);
            Title("IPI(%)", 8078, 608);
            Title("Subtotal", 8784, 1458, StringAlignment.Far);
        }

        Rule(g, top, 28, 1872, 10500, 1872);
    }

    private static float Measure(Graphics g, string text)
    {
        using var font = new Font("Arial", 8.25F);
        return text == "" ? 0 : g.MeasureString(text, font, new SizeF(Mm(4650), 250)).Height * TwipsPerMm;
    }

    // Where the NCM line and the notes start, and the height of the whole item, in twips.
    private static (float Ncm, float Notes, float Height) Places(Graphics g, PreSaleItem item)
    {
        var ncm = Math.Max(354, 63 + Measure(g, item.Description) + 40);
        var notes = ncm + 284;
        return (ncm, notes, Math.Max(Item, notes + Measure(g, item.Notes) + 40));
    }

    private static float Height(Graphics g, PreSaleItem item) => Mm(Places(g, item).Height);

    private IbsCbsAmounts TaxReform(PreSaleItem item) => PreSaleRules.TaxReform(
        item, preSale.MaterialUse,
        new NfeRow(_company.ToDictionary(c => c.Key, c => (string?)c.Value, StringComparer.OrdinalIgnoreCase)));

    private float Line(Graphics g, PreSaleItem item, float top)
    {
        var (ncm, notes, height) = Places(g, item);
        Text(g, item.Quantity.ToString("0.###", Brazil), Left, top, 99, 63, 700, alignment: StringAlignment.Far);
        Text(g, item.Unit, Left, top, 1105, 63, 560);
        Text(g, item.Description, Left, top, 1699, 63, 4650, ncm - 63);
        Text(g, "NCM:", Left, top, 1700, ncm, 480);
        Text(g, item.Ncm, Left, top, 2197, ncm, 1558);
        if (withPrices)
        {
            Text(g, "ICMS:", Left, top, 3969, ncm, 560);
            Text(g, item.IcmsRate.ToString("0.##", Brazil), Left, top, 4535, ncm, 1140);
            var taxes = TaxReform(item);
            Text(g, $"IBS: {Amount(taxes.State + taxes.City)}   CBS: {Amount(taxes.Cbs)}", Left, top, 6490, ncm, 3752,
                alignment: StringAlignment.Far);
            Text(g, Amount(item.UnitPrice), Left, top, 6490, 63, 1474, alignment: StringAlignment.Far);
            Text(g, item.IpiRate.ToString("0.##", Brazil), Left, top, 8078, 71, 608);
            Text(g, Amount(item.Total), Left, top, 8784, 63, 1458, alignment: StringAlignment.Far);
        }

        Text(g, item.Notes, Left, top, 1701, notes, 4680, height - notes);
        return Mm(height);
    }

    // Totals, conditions, carrier, seller, notes and the three signatures.
    private void Totals(Graphics g, float top)
    {
        var totals = preSale.Totals;
        if (withPrices)
        {
            (string Label, decimal Value)[] charges =
            [
                ("Frete (+):", preSale.Freight), ("Seguro (+):", preSale.Insurance), ("Outros (+):", preSale.OtherCosts),
                ("Desconto (-):", totals.Discount), ("ICMS-ST (+):", totals.Substitution),
            ];
            for (var i = 0; i < charges.Length; i++)
            {
                var y = i == 4 ? 991 : 142 + i * 212;
                Text(g, charges[i].Label, Left, top, 7227, y, 1488, alignment: StringAlignment.Far);
                Text(g, MoneyText.Format(charges[i].Value), Left, top, 8786, y, 1488, alignment: StringAlignment.Far);
            }

            var reform = preSale.Items.Select(TaxReform).ToList();
            (string Label, decimal Value)[] foreseen =
            [
                ("Base IBS/CBS:", reform.Sum(t => t.Base)), ("IBS:", reform.Sum(t => t.State + t.City)),
                ("CBS:", reform.Sum(t => t.Cbs)),
            ];
            Text(g, "Tributos da reforma (previsão, já incluídos no preço)", Left, top, 113, 142, 5000, bold: true);
            for (var i = 0; i < foreseen.Length; i++)
            {
                Text(g, foreseen[i].Label, Left, top, 113, 354 + i * 212, 1500, alignment: StringAlignment.Far);
                Text(g, MoneyText.Format(foreseen[i].Value), Left, top, 1700, 354 + i * 212, 1488,
                    alignment: StringAlignment.Far);
            }

            Rule(g, top, 7510, 1240, 10345, 1240);
            Text(g, "Total:", Left, top, 7227, 1276, 952, 285, 12, bold: true);
            Text(g, MoneyText.Format(totals.Total), Left, top, 8165, 1275, 2109, 285, 9.75F, bold: true,
                alignment: StringAlignment.Far);
        }

        Rule(g, top, 28, 50, 10500, 50);
        void Framed(float x, float y, float width, string caption, string value)
        {
            Box(g, top, x, y, width, 570);
            Text(g, caption, Left, top, x + 60, y, width - 120, alignment: StringAlignment.Center);
            Text(g, value, Left, top, x + 60, y + 285, width - 120, bold: true, alignment: StringAlignment.Center);
        }

        var lookups = services.Lookups;
        Framed(56, 1634, 2840, "Validade (em dias)", preSale.ValidityDays);
        Framed(2974, 1634, 2776, "Prazo de Entrega", preSale.DeliveryTime);
        var terms = "";
        if (withPrices)
        {
            var document = lookups.Find(LookupKind.DocumentType, preSale.DocumentTypeId)?.Text;
            terms = lookups.Find(LookupKind.PaymentTerms, preSale.PaymentTermsId)?.Text
                + (document is null ? "" : $" ({document})");
        }

        Framed(5810, 1634, 4614, "Condições de Pagamento", terms);

        var carrier = !preSale.Delivered ? preSale.CustomerName
            : preSale.CarrierId == 0 ? Company("Nome")
            : lookups.Find(LookupKind.Carrier, preSale.CarrierId)?.Text ?? "";
        Box(g, top, 56, 2270, 6733, 915);
        Text(g, "Transportador(a):", Left, top, 211, 2290, 1563);
        Text(g, carrier, Left, top, 213, 2553, 6523, bold: true);
        Text(g, "Frete por conta:", Left, top, 213, 2908, 1335);
        Text(g, preSale.FreightPaidByRecipient ? "1 - Destinatário" : "0 - Emitente", Left, top, 1562, 2908, 2689,
            bold: true);

        var (seller, role) = Seller();
        Box(g, top, 6874, 2267, 3540, 919);
        Text(g, "Vendedor", Left, top, 6942, 2290, 3393, alignment: StringAlignment.Center);
        Text(g, seller, Left, top, 6942, 2725, 3393, bold: true, alignment: StringAlignment.Center);
        Text(g, role, Left, top, 6942, 2945, 3393, alignment: StringAlignment.Center);

        Box(g, top, 56, 3261, 10345, 1960);
        Text(g, "Observações:", Left, top, 113, 3317, 10195, 270, alignment: StringAlignment.Center);
        Text(g, preSale.Notes, Left, top, 113, 3601, 10195, 1510);

        foreach (var (x, width, caption) in new[]
        {
            (56F, 3469F, "Cadastro"), (3763F, 3540F, "Gerencia"), (7377F, 3043F, "Almoxarifado"),
        })
        {
            Box(g, top, x, 5321, width, 630);
            Text(g, caption, Left, top, x, 5330, width, alignment: StringAlignment.Center);
        }
    }

    // The signature and the job title of the employee whose code heads the seller's name.
    private (string Name, string Role) Seller()
    {
        if (PreSaleRules.EmployeeCode(preSale.SalesRep) is not { } code
            || services.Rows.Get("rhfuncionariocadastro", code) is not { } employee)
        {
            return (preSale.SalesRep, "");
        }

        string Value(string column) => employee.TryGetValue(column, out var value) ? value : "";
        var name = Value("Assinatura") is { Length: > 0 } signature ? signature : Value("xNome");
        return (name, Value("Cargo").TrimStart("0123456789 -".ToCharArray()).Trim());
    }

    private static void Footer(Graphics g, int page, int pages)
    {
        var version = Assembly.GetExecutingAssembly().GetName().Version?.ToString(3);
        Text(g, "A1 - v." + version, Left, FooterTop, 213, 70, 3000, points: 6);
        Text(g, $"Pagina: {page} de {pages}", Left, FooterTop, 3827, 70, 2832, alignment: StringAlignment.Center);
        Text(g, $"Data/Hora Impressão: {DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)}",
            Left, FooterTop, 6733, 70, 3700, points: 6, alignment: StringAlignment.Far);
        Rule(g, FooterTop, 28, 0, 10500, 0);
    }
}
