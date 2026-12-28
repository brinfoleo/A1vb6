using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>
/// Our own DANFE, after the portrait model of NT 2026.010 (tax reform). A4, all measures in millimetres from the
/// edge of the sheet. The content comes ready from <see cref="Danfe"/>.
/// </summary>
internal sealed class DanfePrinter(Danfe danfe, string logoPath = "")
{
    private const float Left = 7, Width = 196, Top = 6, Bottom = 290;
    private const float TitleHeight = 3.6F, BoxHeight = 6.4F, TaxLine = 2.25F, ExtraHeight = 34, ColumnsHeight = 6;
    private const float NotesWidth = 130;

    // Title, width and alignment of the items table (NT 2026.010, model of page 11).
    private static readonly (string Title, float Width, StringAlignment Alignment)[] Columns =
    [
        ("DESCRIÇÃO DO PRODUTO / SERVIÇO", 50, StringAlignment.Near),
        ("CST /\nCFOP", 11, StringAlignment.Center),
        ("QTD / UN", 15, StringAlignment.Far),
        ("VLR UNIT", 17, StringAlignment.Far),
        ("VLR TOTAL", 17, StringAlignment.Far),
        ("BASES DE CÁLCULO", 27, StringAlignment.Near),
        ("ALÍQUOTAS", 27, StringAlignment.Near),
        ("VALOR DOS TRIBUTOS", 32, StringAlignment.Near),
    ];

    private sealed class Page
    {
        public List<int> Items { get; } = [];
        public float ItemsTop;
        public string Notes = "";
    }

    public void Preview(IWin32Window owner)
    {
        using var print = Document();
        Common.Preview.Show(owner, print);
    }

    public void Print(IWin32Window owner)
    {
        using var print = Document();
        Common.Preview.Print(owner, print);
    }

    public PrintDocument Document()
    {
        var pages = Paginate();
        return A4Page.Document(
            "DANFE_" + danfe.Number,
            [.. pages.Select((page, i) => (Action<Graphics>)(g => Draw(g, page, i + 1, pages.Count)))]);
    }

    // Which items and which part of the notes go on each sheet, so that "FOLHA x/y" is known.
    private List<Page> Paginate()
    {
        using var scratch = new Bitmap(10, 10);
        scratch.SetResolution(600, 600);
        using var g = Graphics.FromImage(scratch);
        g.PageUnit = GraphicsUnit.Millimeter;

        var pages = new List<Page>();
        var item = 0;
        do
        {
            var first = pages.Count == 0;
            var page = new Page { ItemsTop = HeaderBlocks(g, first, 1, 1) };
            var limit = first ? Bottom - ExtraHeight : Bottom;
            var y = page.ItemsTop + TitleHeight + ColumnsHeight;
            while (item < danfe.Items.Count)
            {
                var height = ItemHeight(g, danfe.Items[item]);
                // An item taller than a sheet is cut rather than left out.
                if (y + height > limit && page.Items.Count > 0)
                {
                    break;
                }

                page.Items.Add(item++);
                y += height;
            }

            pages.Add(page);
        }
        while (item < danfe.Items.Count);

        // Notes that do not fit in the box of the first sheet continue on the following ones.
        var rest = danfe.Notes;
        for (var i = 0; rest.Length > 0; i++)
        {
            if (i == pages.Count)
            {
                pages.Add(new Page { ItemsTop = HeaderBlocks(g, false, 1, 1) });
            }

            var page = pages[i];
            float top;
            if (i == 0)
            {
                top = Bottom - ExtraHeight + TitleHeight + 3;
            }
            else
            {
                top = page.ItemsTop + TitleHeight;
                if (page.Items.Count > 0)
                {
                    top += TitleHeight + ColumnsHeight + page.Items.Sum(n => ItemHeight(g, danfe.Items[n]));
                }
            }

            var fitted = Fitted(g, rest, i == 0 ? NotesWidth - 1 : Width - 1, Bottom - top - 0.5F);
            page.Notes = rest[..fitted].Trim();
            rest = rest[fitted..].TrimStart();
        }

        return pages;
    }

    private static int Fitted(Graphics g, string text, float width, float height)
    {
        if (height < 3)
        {
            return 0;
        }

        using var font = Font(6);
        using var format = new StringFormat(StringFormatFlags.LineLimit) { Trimming = StringTrimming.Word };
        g.MeasureString(text, font, new SizeF(width, height), format, out var characters, out _);
        return characters;
    }

    private void Draw(Graphics g, Page page, int number, int count)
    {
        var first = number == 1;
        var y = HeaderBlocks(g, first, number, count);
        if (page.Items.Count > 0 || first)
        {
            y = Items(g, y, page, first ? Bottom - ExtraHeight : Bottom);
        }

        if (first)
        {
            Additional(g, Bottom - ExtraHeight, page.Notes);
        }
        else if (page.Notes != "")
        {
            y = Title(g, y, "DADOS ADICIONAIS (CONTINUAÇÃO)");
            Frame(g, Left, y, Width, Bottom - y);
            Text(g, page.Notes, Left + 0.5F, y + 0.3F, Width - 1, Bottom - y - 0.5F, 6, wrap: true);
        }

        if (danfe.Warning != "")
        {
            Watermark(g, danfe.Warning);
        }
    }

    // Everything above the items; returns where they start.
    private float HeaderBlocks(Graphics g, bool first, int page, int count)
    {
        var y = Top;
        if (first)
        {
            y = Stub(g, y);
        }

        y = Heading(g, y, page, count);
        if (!first)
        {
            return y;
        }

        y = Recipient(g, y);
        y = Instalments(g, y);

        y = Title(g, y, "TOTAL DOS PRODUTOS E TOTAL DA NOTA");
        y = Boxes(g, y, [.. danfe.NoteTotals.Take(danfe.NoteTotals.Count - 1)], 5);
        y = Boxes(g, y, [danfe.NoteTotals[^1]], 1, bold: true);

        y = Title(g, y, "TOTAL DO ICMS / IPI");
        y = Boxes(g, y, danfe.IcmsTotals, 5);
        y = Boxes(g, y, danfe.IcmsOptional, 4);

        y = Title(g, y, "TOTAL DO IBS / CBS / IS");
        y = Boxes(g, y, danfe.ReformTotals, 4);
        y = Boxes(g, y, danfe.ReformOptional, 4);

        if (danfe.Services.Count > 0)
        {
            y = Title(g, y, "CÁLCULO DO ISSQN");
            y = Boxes(g, y, danfe.Services, 4);
        }

        return Transport(g, y);
    }

    // The receipt the recipient signs and returns.
    private float Stub(Graphics g, float y)
    {
        const float side = 36;
        var total = danfe.NoteTotals[^1].Value;
        Frame(g, Left, y, Width - side, 7);
        Text(g,
            $"RECEBEMOS DE {danfe.Issuer.Name} OS PRODUTOS/SERVIÇOS CONSTANTES DA NOTA FISCAL ELETRÔNICA INDICADA AO LADO. " +
            $"EMISSÃO: {danfe.IssueDate}  VALOR TOTAL: {total}  DESTINATÁRIO: {danfe.Recipient.Name}",
            Left + 0.5F, y + 0.6F, Width - side - 1, 6, 5.5F, FontStyle.Bold, wrap: true);
        Box(g, Left, y + 7, 40, BoxHeight, "DATA DE RECEBIMENTO", "");
        Box(g, Left + 40, y + 7, Width - side - 40, BoxHeight, "IDENTIFICAÇÃO E ASSINATURA DO RECEBEDOR", "");

        var x = Left + Width - side;
        Frame(g, x, y, side, 7 + BoxHeight);
        Text(g, "NF-e", x, y + 1, side, 4.5F, 10, FontStyle.Bold, StringAlignment.Center);
        Text(g, $"Nº {danfe.Number}\nSÉRIE {danfe.Series}", x, y + 6, side, 7, 8, FontStyle.Bold,
            StringAlignment.Center, wrap: true);

        using var cut = new Pen(Color.Gray, 0.1F) { DashStyle = DashStyle.Dash };
        y += 7 + BoxHeight + 1.5F;
        g.DrawLine(cut, Left, y, Left + Width, y);
        return y + 1.5F;
    }

    private float Heading(Graphics g, float y, int page, int count)
    {
        const float issuer = 80, middle = 36, height = 31;
        var who = danfe.Issuer;
        Frame(g, Left, y, issuer, height);
        var top = y + 1;
        if (File.Exists(logoPath))
        {
            try
            {
                using var logo = Image.FromFile(logoPath);
                var scale = Math.Min(34F / logo.Width, 11F / logo.Height);
                var width = logo.Width * scale;
                g.DrawImage(logo, Left + (issuer - width) / 2, top, width, logo.Height * scale);
                top += 12;
            }
            catch (OutOfMemoryException)
            {
                // Not a picture GDI+ can read: print without it.
            }
        }

        Text(g, who.Name, Left + 1, top, issuer - 2, 8, 9, FontStyle.Bold, StringAlignment.Center, wrap: true);
        Text(g,
            $"{who.Street} - {who.District}\n{who.City}/{who.State} - CEP {who.PostCode}\nFone: {who.Phone}",
            Left + 1, top + 8, issuer - 2, y + height - top - 8, 7, alignment: StringAlignment.Center, wrap: true);

        var x = Left + issuer;
        Frame(g, x, y, middle, height);
        Text(g, "DANFE", x, y + 0.5F, middle, 5, 12, FontStyle.Bold, StringAlignment.Center);
        Text(g, "DOCUMENTO AUXILIAR DA NOTA\nFISCAL ELETRÔNICA", x, y + 5.5F, middle, 6, 5.5F,
            alignment: StringAlignment.Center, wrap: true);
        Text(g, "0 - ENTRADA\n1 - SAÍDA", x + 4, y + 13, 20, 6, 6.5F, wrap: true);
        Frame(g, x + 25, y + 13, 6, 6);
        Text(g, danfe.Direction, x + 25, y + 14, 6, 5, 10, FontStyle.Bold, StringAlignment.Center);
        Text(g, $"Nº {danfe.Number}\nSÉRIE {danfe.Series}   FOLHA {page}/{count}", x, y + 21, middle, 8, 7.5F,
            FontStyle.Bold, StringAlignment.Center, wrap: true);

        x += middle;
        var right = Left + Width - x;
        Frame(g, x, y, right, height);
        var key = danfe.AccessKey;
        if (key.Length == 44 && key.All(char.IsAsciiDigit))
        {
            Bars(g, key, x + 4, y + 1.5F, right - 8, 12);
        }

        Box(g, x, y + 15, right, 8, "CHAVE DE ACESSO", string.Join(" ", key.Chunk(4).Select(c => new string(c))),
            StringAlignment.Center, FontStyle.Bold, 7.5F);
        Text(g,
            "Consulta de autenticidade no portal nacional da NF-e\nwww.nfe.fazenda.gov.br/portal ou no site da SEFAZ autorizadora",
            x + 1, y + 24.5F, right - 2, 6, 6, alignment: StringAlignment.Center, wrap: true);
        y += height;

        y = Row(g, y, ("NATUREZA DA OPERAÇÃO", danfe.Nature, 116), ("PROTOCOLO DE AUTORIZAÇÃO DE USO", danfe.Protocol, 0));
        y = Row(g, y, ("INSCRIÇÃO ESTADUAL", who.StateRegistration, 65),
            ("INSCRIÇÃO ESTADUAL DO SUBSTITUTO TRIBUTÁRIO", danfe.SubstituteRegistration, 66), ("CNPJ / CPF", who.TaxId, 0));
        // The second box is reserved: SEFAZ has not yet said where its content comes from (NT 4.6).
        return Row(g, y, ("CÓDIGO DO REGIME TRIBUTÁRIO", danfe.Regime, 116),
            ("TIPO DE REGIME DE APURAÇÃO DO IBS E DA CBS", "", 0));
    }

    private static void Bars(Graphics g, string key, float x, float y, float width, float height)
    {
        var widths = Code128.Widths(key);
        var module = width / widths.Sum();
        for (var i = 0; i < widths.Count; i++)
        {
            if (i % 2 == 0)
            {
                g.FillRectangle(Brushes.Black, x, y, widths[i] * module, height);
            }

            x += widths[i] * module;
        }
    }

    private float Recipient(Graphics g, float y)
    {
        var who = danfe.Recipient;
        y = Title(g, y, "DESTINATÁRIO / REMETENTE");
        y = Row(g, y, ("NOME / RAZÃO SOCIAL", who.Name, 126), ("CNPJ / CPF", who.TaxId, 42),
            ("DATA DE EMISSÃO", danfe.IssueDate, 0));
        y = Row(g, y, ("ENDEREÇO", who.Street, 100), ("BAIRRO / DISTRITO", who.District, 46), ("CEP", who.PostCode, 22),
            ("DATA DE ENTRADA / SAÍDA", danfe.ExitDate, 0));
        return Row(g, y, ("MUNICÍPIO", who.City, 90), ("FONE / FAX", who.Phone, 34), ("UF", who.State, 10),
            ("INSCRIÇÃO ESTADUAL", who.StateRegistration, 34), ("HORA DE SAÍDA", danfe.ExitTime, 0));
    }

    private float Instalments(Graphics g, float y)
    {
        if (danfe.Instalments.Count == 0)
        {
            return y;
        }

        const int across = 4, most = 12;
        var width = Width / across;
        var shown = danfe.Instalments.Take(most).ToList();
        y = Title(g, y, danfe.Instalments.Count > most
            ? $"FATURA / DUPLICATAS ({most} DE {danfe.Instalments.Count})"
            : "FATURA / DUPLICATAS");
        for (var i = 0; i < shown.Count; i++)
        {
            var (x, top) = (Left + i % across * width, y + i / across * 3.6F);
            Frame(g, x, top, width, 3.6F);
            Text(g, $"{shown[i].Number}   {shown[i].Due}   R$ {shown[i].Value}", x + 0.5F, top + 0.4F, width - 1, 3, 6.5F);
        }

        return y + (shown.Count + across - 1) / across * 3.6F;
    }

    private float Transport(Graphics g, float y)
    {
        var t = danfe.Transport;
        y = Title(g, y, "TRANSPORTADOR / VOLUMES TRANSPORTADOS");
        if (!t.HasDetail)
        {
            return Row(g, y, ("FRETE POR CONTA", t.Freight, 0));
        }

        y = Row(g, y, ("RAZÃO SOCIAL", t.Name, 68), ("FRETE POR CONTA", t.Freight, 36), ("CÓDIGO ANTT", t.Rntc, 22),
            ("PLACA DO VEÍCULO", t.Plate, 22), ("UF", t.PlateState, 8), ("CNPJ / CPF", t.TaxId, 0));
        y = Row(g, y, ("ENDEREÇO", t.Address, 90), ("MUNICÍPIO", t.City, 58), ("UF", t.State, 8),
            ("INSCRIÇÃO ESTADUAL", t.StateRegistration, 0));
        return Row(g, y, ("QUANTIDADE", t.Quantity, 25), ("ESPÉCIE", t.Kind, 40), ("MARCA", t.Brand, 40),
            ("NUMERAÇÃO", t.Numbering, 31), ("PESO BRUTO", t.GrossWeight, 30), ("PESO LÍQUIDO", t.NetWeight, 0));
    }

    private static string Description(DanfeItem item)
    {
        var codes = string.Join("  ", new[]
        {
            item.Code == "" ? "" : $"Cód. {item.Code}",
            item.Ncm == "" ? "" : $"[NCM {item.Ncm}]",
            item.TaxClass == "" ? "" : $"[cClassTrib {item.TaxClass}]",
        }.Where(c => c != ""));
        return string.Join("\n", new[]
        {
            item.Description, item.Extra, codes, item.Discount == "" ? "" : $"Desconto: {item.Discount}",
        }.Where(part => part != ""));
    }

    private static float ItemHeight(Graphics g, DanfeItem item)
    {
        var taxes = Math.Max(item.Bases.Count, Math.Max(item.Rates.Count, item.Amounts.Count));
        using var font = Font(5.8F);
        var text = g.MeasureString(Description(item), font, new SizeF(Columns[0].Width, 200)).Height;
        return Math.Max(taxes * TaxLine, Math.Max(text, 5)) + 0.8F;
    }

    private float Items(Graphics g, float y, Page page, float bottom)
    {
        y = Title(g, y, "DADOS DOS PRODUTOS / SERVIÇOS");
        var top = y;
        var x = Left;
        foreach (var column in Columns)
        {
            var lines = column.Title.Contains('\n') ? 2 : 1;
            Text(g, column.Title, x, y + (ColumnsHeight - lines * 2.2F) / 2, column.Width, ColumnsHeight, 5.5F,
                FontStyle.Bold, StringAlignment.Center, wrap: true);
            x += column.Width;
        }

        using var pen = new Pen(Color.Black, 0.15F);
        y += ColumnsHeight;
        g.DrawLine(pen, Left, y, Left + Width, y);
        foreach (var item in page.Items.Select(n => danfe.Items[n]))
        {
            var height = Math.Min(ItemHeight(g, item), bottom - y);
            Item(g, item, y + 0.3F, height - 0.4F);
            y += height;
            g.DrawLine(pen, Left, y, Left + Width, y);
        }

        // The last sheet of items keeps its table open down to the next block, unless notes follow it.
        var end = page.Notes != "" && bottom == Bottom ? y : bottom;
        g.DrawRectangle(pen, Left, top, Width, end - top);
        x = Left;
        foreach (var column in Columns[..^1])
        {
            x += column.Width;
            g.DrawLine(pen, x, top, x, end);
        }

        return end;
    }

    private static void Item(Graphics g, DanfeItem item, float y, float height)
    {
        var x = Left;
        string[] cells =
        [
            Description(item), $"{item.Cst}\n{item.Cfop}", $"{item.Quantity}\n{item.Unit}", item.UnitPrice, item.Total,
        ];
        for (var i = 0; i < cells.Length; i++)
        {
            Text(g, cells[i], x + 0.3F, y, Columns[i].Width - 0.6F, height, 5.8F, alignment: Columns[i].Alignment, wrap: true);
            x += Columns[i].Width;
        }

        foreach (var (lines, column) in new[] { (item.Bases, 5), (item.Rates, 6), (item.Amounts, 7) })
        {
            var width = Columns[column].Width;
            for (var i = 0; i < lines.Count && (i + 1) * TaxLine <= height + 0.5F; i++)
            {
                var top = y + i * TaxLine;
                Text(g, lines[i].Tax, x + 0.5F, top, width - 1, TaxLine + 0.4F, 5.3F);
                Text(g, lines[i].Figure, x + 0.5F, top, width - 1, TaxLine + 0.4F, 5.3F, alignment: StringAlignment.Far);
            }

            x += width;
        }
    }

    private void Additional(Graphics g, float y, string notes)
    {
        y = Title(g, y, "DADOS ADICIONAIS");
        Frame(g, Left, y, NotesWidth, Bottom - y);
        Frame(g, Left + NotesWidth, y, Width - NotesWidth, Bottom - y);
        Text(g, "INFORMAÇÕES COMPLEMENTARES", Left + 0.5F, y + 0.3F, NotesWidth - 1, 3, 5);
        Text(g, notes, Left + 0.5F, y + 3, NotesWidth - 1, Bottom - y - 3.3F, 6, wrap: true);
        Text(g, "RESERVADO AO FISCO", Left + NotesWidth + 0.5F, y + 0.3F, Width - NotesWidth - 1, 3, 5);
        Text(g, danfe.FiscalNotes, Left + NotesWidth + 0.5F, y + 3, Width - NotesWidth - 1, Bottom - y - 3.3F, 6, wrap: true);
    }

    private static void Watermark(Graphics g, string warning)
    {
        using var font = new Font("Arial", 48, FontStyle.Bold);
        using var brush = new SolidBrush(Color.FromArgb(70, Color.Red));
        var state = g.Save();
        g.TranslateTransform(Left + Width / 2, 165);
        g.RotateTransform(-35);
        var size = g.MeasureString(warning, font);
        g.DrawString(warning, font, brush, -size.Width / 2, -size.Height / 2);
        g.Restore(state);
    }

    private static Font Font(float points, FontStyle style = FontStyle.Regular) => new("Arial", points, style);

    private static void Text(
        Graphics g, string text, float x, float y, float width, float height, float points,
        FontStyle style = FontStyle.Regular, StringAlignment alignment = StringAlignment.Near, bool wrap = false)
    {
        using var font = Font(points, style);
        using var format = new StringFormat(wrap ? 0 : StringFormatFlags.NoWrap)
        {
            Alignment = alignment,
            Trimming = StringTrimming.EllipsisCharacter,
        };
        g.DrawString(text, font, Brushes.Black, new RectangleF(x, y, width, height), format);
    }

    private static void Frame(Graphics g, float x, float y, float width, float height)
    {
        using var pen = new Pen(Color.Black, 0.15F);
        g.DrawRectangle(pen, x, y, width, height);
    }

    private static void Box(
        Graphics g, float x, float y, float width, float height, string caption, string value,
        StringAlignment alignment = StringAlignment.Near, FontStyle style = FontStyle.Regular, float points = 7.5F)
    {
        Frame(g, x, y, width, height);
        Text(g, caption, x + 0.3F, y + 0.2F, width - 0.6F, 2.4F, 4.8F);
        Text(g, value, x + 0.3F, y + 2.6F, width - 0.6F, height - 2.6F, points, style, alignment);
    }

    // A line of boxes of given widths across the page; the last one takes what is left.
    private static float Row(Graphics g, float y, params (string Caption, string Value, float Width)[] boxes)
    {
        var x = Left;
        for (var i = 0; i < boxes.Length; i++)
        {
            var width = i == boxes.Length - 1 ? Left + Width - x : boxes[i].Width;
            Box(g, x, y, width, BoxHeight, boxes[i].Caption, boxes[i].Value);
            x += width;
        }

        return y + BoxHeight;
    }

    // Money boxes of equal width, so many to a line. No boxes, no line.
    private static float Boxes(Graphics g, float y, IReadOnlyList<DanfeBox> boxes, int across, bool bold = false)
    {
        var width = Width / across;
        for (var i = 0; i < boxes.Count; i++)
        {
            Box(g, Left + i % across * width, y + i / across * BoxHeight, width, BoxHeight, boxes[i].Caption,
                boxes[i].Value, StringAlignment.Far, bold ? FontStyle.Bold : FontStyle.Regular);
        }

        return y + (boxes.Count + across - 1) / across * BoxHeight;
    }

    private static float Title(Graphics g, float y, string text)
    {
        Text(g, text, Left, y + 0.6F, Width, 3, 6, FontStyle.Bold);
        return y + TitleHeight;
    }
}
