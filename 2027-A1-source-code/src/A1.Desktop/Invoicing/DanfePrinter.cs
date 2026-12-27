using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Globalization;
using A1.Core.Invoicing;

namespace A1.Desktop.Invoicing;

/// <summary>
/// The "espelho" of the DANFE (VB6 rptDANFe), drawn from the stored invoice for when UniDANFe cannot print it.
/// A4, all measures in millimetres.
/// </summary>
internal sealed class DanfePrinter(NfeDocument document, string logoPath = "")
{
    private const float Left = 7, Width = 196, Bottom = 290, RowHeight = 3.2F;
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    // Title, width and whether the column is a figure.
    private static readonly (string Title, float Width, bool Right)[] Columns =
    [
        ("CÓDIGO", 14, false), ("DESCRIÇÃO DO PRODUTO", 37, false), ("NCM", 13, false), ("CST", 7, false),
        ("CFOP", 8, false), ("UN", 7, false), ("QTD", 13, true), ("V. UNIT", 14, true), ("V. TOTAL", 15, true),
        ("BC ICMS", 13, true), ("V. ICMS", 11, true), ("V. IPI", 10, true), ("ICMS%", 7, true), ("IPI%", 7, true),
        ("V. IBS", 10, true), ("V. CBS", 10, true),
    ];

    private readonly NfeRow _h = document.Header;
    private int _item;
    private int _page;

    public void Preview(IWin32Window owner)
    {
        using var print = Document();
        using var preview = new PrintPreviewDialog { Document = print, Width = 900, Height = 800 };
        preview.ShowDialog(owner);
    }

    public PrintDocument Document()
    {
        var print = new PrintDocument { DocumentName = "DANFE_" + _h["ide_nNF"] };
        print.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
        print.OriginAtMargins = false;
        print.BeginPrint += (_, _) => (_item, _page) = (0, 0);
        print.PrintPage += (_, e) =>
        {
            var graphics = e.Graphics!;
            graphics.PageUnit = GraphicsUnit.Millimeter;
            e.HasMorePages = DrawPage(graphics);
        };
        return print;
    }

    /// <summary>Why the print has no fiscal value, or empty.</summary>
    public static string Warning(NfeRow header) =>
        header["canc_nProt"].Trim() != "" ? "CANCELADA"
        : header["nProt"].Trim() == "" || header["ide_tpAmb"] != "1" ? "SEM VALOR FISCAL"
        : "";

    /// <summary>Draws the next page; true when more items remain.</summary>
    public bool DrawPage(Graphics graphics)
    {
        var first = _page == 0;
        _page++;
        var y = 6F;
        if (first)
        {
            y = Stub(graphics, y);
        }

        y = Heading(graphics, y);
        if (first)
        {
            y = Recipient(graphics, y);
            y = Charges(graphics, y);
            y = Taxes(graphics, y);
            y = Transport(graphics, y);
        }

        var more = Items(graphics, y, first ? Bottom - 34 : Bottom);
        if (first)
        {
            Extra(graphics, Bottom - 32);
        }

        if (Warning(_h) is { Length: > 0 } warning)
        {
            using var font = new Font("Arial", 48, FontStyle.Bold);
            using var brush = new SolidBrush(Color.FromArgb(70, Color.Red));
            var state = graphics.Save();
            graphics.TranslateTransform(Left + Width / 2, 160);
            graphics.RotateTransform(-35);
            var size = graphics.MeasureString(warning, font);
            graphics.DrawString(warning, font, brush, -size.Width / 2, -size.Height / 2);
            graphics.Restore(state);
        }

        return more;
    }

    private static string Money(string stored) =>
        decimal.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("#,##0.00", Brazil) : "0,00";

    private static string Quantity(string stored) =>
        decimal.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("#,##0.####", Brazil) : stored;

    private static string UnitPrice(string stored) =>
        decimal.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("#,##0.00##", Brazil) : stored;

    private static string Day(string stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : stored;

    private static string TaxId(string digits) => digits.Length switch
    {
        14 => $"{digits[..2]}.{digits[2..5]}.{digits[5..8]}/{digits[8..12]}-{digits[12..]}",
        11 => $"{digits[..3]}.{digits[3..6]}.{digits[6..9]}-{digits[9..]}",
        _ => digits,
    };

    private string Value(string column) => _h[column].ToUpperInvariant();

    private static void Text(
        Graphics graphics, string text, float x, float y, float width, float height, float points,
        FontStyle style = FontStyle.Regular, StringAlignment alignment = StringAlignment.Near, bool wrap = false)
    {
        using var font = new Font("Arial", points, style);
        using var format = new StringFormat(wrap ? 0 : StringFormatFlags.NoWrap)
        {
            Alignment = alignment,
            Trimming = StringTrimming.EllipsisCharacter,
        };
        graphics.DrawString(text, font, Brushes.Black, new RectangleF(x, y, width, height), format);
    }

    private static void Box(
        Graphics graphics, float x, float y, float width, float height, string caption, string text,
        StringAlignment alignment = StringAlignment.Near)
    {
        using var pen = new Pen(Color.Black, 0.15F);
        graphics.DrawRectangle(pen, x, y, width, height);
        Text(graphics, caption, x + 0.5F, y + 0.3F, width - 1, 2.6F, 5);
        Text(graphics, text, x + 0.5F, y + 3F, width - 1, height - 3F, 8, alignment: alignment);
    }

    // A line of boxes across the page; the last one takes what is left.
    private static float Line(Graphics graphics, float y, params (string Caption, string Text, float Width)[] boxes)
    {
        var x = Left;
        for (var i = 0; i < boxes.Length; i++)
        {
            var width = i == boxes.Length - 1 ? Left + Width - x : boxes[i].Width;
            Box(graphics, x, y, width, 7, boxes[i].Caption, boxes[i].Text);
            x += width;
        }

        return y + 7;
    }

    private static float Title(Graphics graphics, float y, string text)
    {
        Text(graphics, text, Left, y + 0.8F, Width, 3, 6, FontStyle.Bold);
        return y + 4;
    }

    // The receipt the recipient signs and returns.
    private float Stub(Graphics graphics, float y)
    {
        var received =
            $"RECEBEMOS DE {Value("emit_xNome")} OS PRODUTOS E/OU SERVIÇOS CONSTANTES DA NOTA FISCAL ELETRÔNICA " +
            $"INDICADA AO LADO. EMISSÃO: {Day(_h["ide_dEmi"])} VALOR TOTAL: {Money(_h["total_vNF"])} " +
            $"DESTINATÁRIO: {Value("dest_xNome")} - {TaxId(_h["dest_CNPJ"])}";
        using var pen = new Pen(Color.Black, 0.15F);
        graphics.DrawRectangle(pen, Left, y, 160, 8);
        Text(graphics, received, Left + 0.5F, y + 0.5F, 159, 7.4F, 5.5F, wrap: true);
        Box(graphics, Left, y + 8, 40, 7, "DATA DE RECEBIMENTO", "");
        Box(graphics, Left + 40, y + 8, 120, 7, "IDENTIFICAÇÃO E ASSINATURA DO RECEBEDOR", "");
        graphics.DrawRectangle(pen, Left + 160, y, Width - 160, 15);
        Text(graphics, "NF-e", Left + 160, y + 1, Width - 160, 4, 9, FontStyle.Bold, StringAlignment.Center);
        Text(graphics, "N.° " + _h["ide_nNF"], Left + 160, y + 6, Width - 160, 4, 9, FontStyle.Bold,
            StringAlignment.Center);
        Text(graphics, "SÉRIE " + _h["ide_Serie"], Left + 160, y + 10, Width - 160, 4, 8,
            alignment: StringAlignment.Center);
        using var cut = new Pen(Color.Gray, 0.1F) { DashStyle = DashStyle.Dash };
        graphics.DrawLine(cut, Left, y + 17, Left + Width, y + 17);
        return y + 19;
    }

    private float Heading(Graphics graphics, float y)
    {
        using var pen = new Pen(Color.Black, 0.15F);
        const float issuer = 80, middle = 34, height = 32;
        graphics.DrawRectangle(pen, Left, y, issuer, height);
        var top = y + 1;
        if (File.Exists(logoPath))
        {
            try
            {
                using var logo = Image.FromFile(logoPath);
                var scale = Math.Min(30F / logo.Width, 12F / logo.Height);
                graphics.DrawImage(logo, Left + 1, top, logo.Width * scale, logo.Height * scale);
                top += 13;
            }
            catch (OutOfMemoryException)
            {
                // Not a picture GDI+ can read: print without it.
            }
        }

        Text(graphics, Value("emit_xNome"), Left + 1, top, issuer - 2, 8, 9, FontStyle.Bold, wrap: true);
        Text(graphics,
            $"{Value("emit_xLgr")}, {Value("emit_nro")} {Value("emit_xcpl")} - {Value("emit_Bairro")}\n" +
            $"{Value("emit_xMun")} - {Value("emit_UF")}  CEP {_h["emit_CEP"]}  Fone {_h["emit_fone"]}",
            Left + 1, top + 8, issuer - 2, y + height - top - 8, 6.5F, wrap: true);

        var x = Left + issuer;
        graphics.DrawRectangle(pen, x, y, middle, height);
        Text(graphics, "DANFE", x, y + 1, middle, 5, 12, FontStyle.Bold, StringAlignment.Center);
        Text(graphics, "Documento Auxiliar da\nNota Fiscal Eletrônica", x, y + 7, middle, 7, 6,
            alignment: StringAlignment.Center, wrap: true);
        Text(graphics, "0 - ENTRADA\n1 - SAÍDA", x + 2, y + 15, 20, 7, 6.5F, wrap: true);
        graphics.DrawRectangle(pen, x + 25, y + 15, 6, 6);
        Text(graphics, _h["ide_tpNF"], x + 25, y + 16, 6, 5, 10, FontStyle.Bold, StringAlignment.Center);
        Text(graphics, $"N.° {_h["ide_nNF"]}\nSÉRIE {_h["ide_Serie"]}", x, y + 22, middle, 7, 8, FontStyle.Bold,
            StringAlignment.Center, wrap: true);
        Text(graphics, $"FOLHA {_page}", x, y + 28.5F, middle, 3, 6, alignment: StringAlignment.Center);

        x += middle;
        var right = Left + Width - x;
        graphics.DrawRectangle(pen, x, y, right, height);
        var key = _h["idNFe"];
        if (key.Length == 44 && key.All(char.IsAsciiDigit))
        {
            Bars(graphics, key, x + 3, y + 1.5F, right - 6, 12);
        }

        Box(graphics, x, y + 15, right, 8, "CHAVE DE ACESSO",
            string.Join(" ", key.Chunk(4).Select(c => new string(c))), StringAlignment.Center);
        Text(graphics,
            "Consulta de autenticidade no portal nacional da NF-e\nwww.nfe.fazenda.gov.br ou no site da SEFAZ autorizadora",
            x + 1, y + 24, right - 2, 8, 6.5F, alignment: StringAlignment.Center, wrap: true);
        y += height;

        y = Line(graphics, y, ("NATUREZA DA OPERAÇÃO", Value("ide_natOp"), 114),
            ("PROTOCOLO DE AUTORIZAÇÃO DE USO", $"{_h["nProt"]}  {_h["dhProt"]}", 0));
        return Line(graphics, y, ("INSCRIÇÃO ESTADUAL", Value("emit_IE"), 65),
            ("INSC. ESTADUAL DO SUBST. TRIB.", Value("emit_IEST"), 65), ("CNPJ", TaxId(_h["emit_CNPJ"]), 0));
    }

    private static void Bars(Graphics graphics, string key, float x, float y, float width, float height)
    {
        var widths = Code128.Widths(key);
        var module = width / widths.Sum();
        for (var i = 0; i < widths.Count; i++)
        {
            if (i % 2 == 0)
            {
                graphics.FillRectangle(Brushes.Black, x, y, widths[i] * module, height);
            }

            x += widths[i] * module;
        }
    }

    private float Recipient(Graphics graphics, float y)
    {
        y = Title(graphics, y, "DESTINATÁRIO / REMETENTE");
        y = Line(graphics, y, ("NOME / RAZÃO SOCIAL", Value("dest_xNome"), 128),
            ("CNPJ / CPF", TaxId(_h["dest_CNPJ"]), 42), ("DATA DA EMISSÃO", Day(_h["ide_dEmi"]), 0));
        y = Line(graphics, y,
            ("ENDEREÇO", $"{Value("dest_xLgr")} {Value("dest_nro")} {Value("dest_xCpl")}", 98),
            ("BAIRRO / DISTRITO", Value("dest_Bairro"), 50), ("CEP", _h["dest_CEP"], 22),
            ("DATA SAÍDA/ENTRADA", Day(_h["ide_dSaiEnt"]), 0));
        return Line(graphics, y, ("MUNICÍPIO", Value("dest_xMun"), 88), ("FONE / FAX", _h["dest_fone"], 35),
            ("UF", Value("dest_UF"), 10), ("INSCRIÇÃO ESTADUAL", Value("dest_IE"), 37),
            ("HORA DA SAÍDA", _h["ide_hSaiEnt"], 0));
    }

    private float Charges(Graphics graphics, float y)
    {
        if (_h["impfatura"] != "1")
        {
            return y;
        }

        y = Title(graphics, y, "FATURA / DUPLICATAS");
        const int across = 3;
        var width = Width / across;
        var shown = document.Charges.Take(9).ToList();
        for (var i = 0; i < shown.Count; i++)
        {
            var charge = shown[i];
            Text(graphics, $"{charge["cobr_nDup"]}   {Day(charge["cobr_dVenc"])}   R$ {Money(charge["cobr_vDup"])}",
                Left + i % across * width, y + i / across * RowHeight, width - 1, RowHeight, 7);
        }

        return y + (shown.Count + across - 1) / across * RowHeight + 0.5F;
    }

    private float Taxes(Graphics graphics, float y)
    {
        y = Title(graphics, y, "CÁLCULO DO IMPOSTO");
        y = Line(graphics, y, ("BASE DE CÁLC. DO ICMS", Money(_h["total_vBC"]), 39),
            ("VALOR DO ICMS", Money(_h["total_vICMS"]), 39), ("BASE DE CÁLC. ICMS ST", Money(_h["total_vBCST"]), 39),
            ("VALOR DO ICMS ST", Money(_h["total_vICMSST"]), 39),
            ("VALOR TOTAL DOS PRODUTOS", Money(_h["total_vProd"]), 0));
        y = Line(graphics, y, ("VALOR DO FRETE", Money(_h["total_vFrete"]), 32),
            ("VALOR DO SEGURO", Money(_h["total_vSeg"]), 32), ("DESCONTO", Money(_h["total_vDesc"]), 32),
            ("OUTRAS DESPESAS", Money(_h["total_vOutro"]), 32), ("VALOR DO IPI", Money(_h["total_vIPI"]), 29),
            ("VALOR TOTAL DA NOTA", Money(_h["total_vNF"]), 0));
        // The taxes of the reform (LC 214/2025), which the VB6 report predates.
        return Line(graphics, y, ("BASE DE CÁLC. IBS/CBS", Money(_h["total_vBCIBSCBS"]), 49),
            ("VALOR DO IBS ESTADUAL", Money(_h["total_IBSUFvIBSUF"]), 49),
            ("VALOR DO IBS MUNICIPAL", Money(_h["total_IBSMunvIBSMun"]), 49),
            ("VALOR DA CBS", Money(_h["total_CBSvCBS"]), 0));
    }

    private float Transport(Graphics graphics, float y)
    {
        y = Title(graphics, y, "TRANSPORTADOR / VOLUMES TRANSPORTADOS");
        y = Line(graphics, y, ("RAZÃO SOCIAL", Value("transp_xNome"), 86),
            ("FRETE POR CONTA", _h["transp_modFrete"] == "0" ? "0-EMIT." : "1-DESTINAT.", 26),
            ("PLACA DO VEÍCULO", Value("transp_VeicPlaca"), 30), ("UF", Value("transp_VeicUF"), 10),
            ("CNPJ / CPF", TaxId(_h["transp_CNPJ"]), 0));
        y = Line(graphics, y, ("ENDEREÇO", Value("transp_xEnder"), 86), ("MUNICÍPIO", Value("transp_xMun"), 66),
            ("UF", Value("transp_UF"), 10), ("INSCRIÇÃO ESTADUAL", Value("transp_IE"), 0));
        return Line(graphics, y, ("QUANTIDADE", _h["transp_qVol"], 25), ("ESPÉCIE", Value("transp_esp"), 40),
            ("MARCA", Value("transp_Marca"), 40), ("NUMERAÇÃO", Value("transp_nVol"), 31),
            ("PESO BRUTO", _h["transp_PesoB"], 30), ("PESO LÍQUIDO", _h["transp_PesoL"], 0));
    }

    private static string[] Cells(NfeRow item) =>
    [
        item["det_cProd"], $"{item["det_xProd"]} {item["det_InfAdProd"]}".Trim(), item["det_NCM"],
        item["ICMS_origem"] + item["ICMS_CST"], item["det_CFOP"], item["det_uCom"], Quantity(item["det_qCom"]),
        UnitPrice(item["det_vUnCom"]), Money(item["det_vProd"]), Money(item["ICMS_vBc"]), Money(item["ICMS_vICMS"]),
        Money(item["IPI_vIPI"]), Quantity(item["ICMS_pICMS"]), Quantity(item["IPI_pIPI"]),
        Money(item["IBSCBS_vIBS"]), Money(item["IBSCBS_vCBS"]),
    ];

    private bool Items(Graphics graphics, float y, float bottom)
    {
        y = Title(graphics, y, "DADOS DOS PRODUTOS / SERVIÇOS");
        using var pen = new Pen(Color.Black, 0.15F);
        var top = y;
        var x = Left;
        foreach (var column in Columns)
        {
            Text(graphics, column.Title, x, y + 0.5F, column.Width, 3, 4.5F, FontStyle.Bold,
                column.Right ? StringAlignment.Far : StringAlignment.Near);
            x += column.Width;
        }

        y += 3.5F;
        graphics.DrawLine(pen, Left, y, Left + Width, y);
        using var description = new Font("Arial", 6);
        while (_item < document.Items.Count)
        {
            var cells = Cells(document.Items[_item]);
            // Only the description runs over more than one line.
            var height = Math.Max(RowHeight,
                graphics.MeasureString(cells[1], description, new SizeF(Columns[1].Width, 60)).Height + 0.4F);
            if (y + height > bottom)
            {
                break;
            }

            x = Left;
            for (var i = 0; i < Columns.Length; i++)
            {
                Text(graphics, cells[i], x, y + 0.2F, Columns[i].Width, height, 6,
                    alignment: Columns[i].Right ? StringAlignment.Far : StringAlignment.Near, wrap: i == 1);
                x += Columns[i].Width;
            }

            y += height;
            _item++;
        }

        graphics.DrawRectangle(pen, Left, top, Width, bottom - top);
        return _item < document.Items.Count;
    }

    private void Extra(Graphics graphics, float y)
    {
        y = Title(graphics, y, "DADOS ADICIONAIS");
        using var pen = new Pen(Color.Black, 0.15F);
        graphics.DrawRectangle(pen, Left, y, 130, Bottom - y);
        graphics.DrawRectangle(pen, Left + 130, y, Width - 130, Bottom - y);
        Text(graphics, "INFORMAÇÕES COMPLEMENTARES", Left + 0.5F, y + 0.3F, 129, 3, 5);
        Text(graphics, Value("infAdic_InfCpl"), Left + 0.5F, y + 3, 129, Bottom - y - 3.5F, 6, wrap: true);
        Text(graphics, "RESERVADO AO FISCO", Left + 130.5F, y + 0.3F, Width - 131, 3, 5);
    }
}
