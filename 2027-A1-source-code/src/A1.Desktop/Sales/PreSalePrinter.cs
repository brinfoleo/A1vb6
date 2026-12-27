using System.Drawing.Printing;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Sales;

namespace A1.Desktop.Sales;

/// <summary>The quotation/order and the packing list (romaneio), in place of the VB6 data reports.</summary>
internal sealed class PreSalePrinter(Services services, PreSale preSale, bool withPrices)
{
    private int _next;

    public void Preview(IWin32Window owner)
    {
        using var document = Document();
        using var preview = new PrintPreviewDialog
        {
            Document = document, Width = 900, Height = 700, StartPosition = FormStartPosition.CenterScreen,
        };
        preview.ShowDialog(owner);
    }

    public PrintDocument Document()
    {
        var document = new PrintDocument { DocumentName = $"Documento_{preSale.Id:0000000000}" };
        document.DefaultPageSettings.Margins = new Margins(50, 50, 50, 50);
        document.BeginPrint += (_, _) => _next = 0;
        document.PrintPage += Print;
        return document;
    }

    private void Print(object sender, PrintPageEventArgs e)
    {
        var g = e.Graphics!;
        var area = e.MarginBounds;
        using var normal = new Font("Arial", 8.5F);
        using var bold = new Font("Arial", 8.5F, FontStyle.Bold);
        using var title = new Font("Arial", 13F, FontStyle.Bold);
        using var right = new StringFormat { Alignment = StringAlignment.Far };
        float y = area.Top;

        void Line(string text, Font font)
        {
            var height = g.MeasureString(text, font, area.Width).Height;
            g.DrawString(text, font, Brushes.Black, new RectangleF(area.Left, y, area.Width, height));
            y += height + 1;
        }

        void Rule()
        {
            g.DrawLine(Pens.Black, area.Left, y + 2, area.Right, y + 2);
            y += 6;
        }

        var company = services.PreSales.Company();
        Line(company.Name, title);
        Line($"CNPJ: {company.TaxId}   I.E.: {company.StateRegistration}", normal);
        Line($"{company.Address}   Fone: {company.Phone}", normal);
        Rule();
        var kind = !withPrices ? "ROMANEIO" : preSale.Status switch { 1 => "Orçamento", 2 => "Pedido", _ => "PRE-VENDA" };
        Line($"{kind}   Número: {preSale.Id:00000}   Data: {preSale.IssueDate:dd/MM/yyyy}", title);
        var customer = services.Customers.FindById(preSale.CustomerId);
        Line($"Cliente: {preSale.CustomerName}", bold);
        Line($"CPF/CNPJ: {preSale.TaxId}   Telefone: {preSale.Phone}", normal);
        if (customer is not null)
        {
            Line($"Endereço: {customer.Address.Street} {customer.Address.Number} {customer.Address.Complement}", normal);
        }

        Line($"Sua Referência: {preSale.CustomerReference}", normal);
        Rule();

        float[] widths = withPrices ? [68, 40, 0, 80, 45, 90] : [68, 40, 0];
        widths[2] = area.Width - widths.Sum();
        string[] titles = withPrices
            ? ["Quantidade", "Unid.", "Descrição", "Vl. Unitário", "IPI(%)", "Subtotal"]
            : ["Quantidade", "Unid.", "Descrição"];

        float Row(string[] cells, Font font)
        {
            var height = g.MeasureString(cells[2], font, (int)widths[2]).Height;
            float x = area.Left;
            for (var i = 0; i < cells.Length; i++)
            {
                var box = new RectangleF(x, y, widths[i], height);
                g.DrawString(cells[i], font, Brushes.Black, box, i >= 3 ? right : StringFormat.GenericDefault);
                x += widths[i];
            }

            return height + 3;
        }

        y += Row(titles, bold);
        while (_next < preSale.Items.Count)
        {
            var item = preSale.Items[_next];
            var description = item.Description
                + (withPrices ? $"\nNCM: {item.Ncm}   ICMS: {item.IcmsRate:0.##}%" : $"\nNCM: {item.Ncm}")
                + (item.Notes == "" ? "" : "\n" + item.Notes);
            string[] cells = withPrices
                ?
                [
                    item.Quantity.ToString("0.###"), item.Unit, description, MoneyText.Format(item.UnitPrice),
                    item.IpiRate.ToString("0.##"), MoneyText.Format(item.Total),
                ]
                : [item.Quantity.ToString("0.###"), item.Unit, description];
            // At least one line is printed on every page, however long.
            if (y + g.MeasureString(description, normal, (int)widths[2]).Height > area.Bottom && y > area.Top + 250)
            {
                e.HasMorePages = true;
                return;
            }

            y += Row(cells, normal);
            _next++;
        }

        // The closing block is kept together.
        if (y + 230 > area.Bottom && preSale.Items.Count > 0 && y > area.Top + 250)
        {
            e.HasMorePages = true;
            return;
        }

        Rule();
        var totals = preSale.Totals;
        if (withPrices)
        {
            Line($"Frete (+): {MoneyText.Format(preSale.Freight)}   Seguro (+): {MoneyText.Format(preSale.Insurance)}   "
                + $"Outros (+): {MoneyText.Format(preSale.OtherCosts)}", normal);
            Line($"Desconto (-): {MoneyText.Format(totals.Discount)}   ICMS-ST (+): {MoneyText.Format(totals.Substitution)}",
                normal);
            Line($"Total: {MoneyText.Format(totals.Total)}", title);
        }

        var lookups = services.Lookups;
        var carrier = !preSale.Delivered ? preSale.CustomerName
            : preSale.CarrierId == 0 ? company.Name
            : lookups.Find(LookupKind.Carrier, preSale.CarrierId)?.Text ?? "";
        var rep = PreSaleRules.EmployeeCode(preSale.SalesRep) is { } code
            ? lookups.Find(LookupKind.SalesRep, code)?.Text ?? preSale.SalesRep
            : preSale.SalesRep;
        Line($"Observações: {preSale.Notes}", normal);
        Line($"Prazo de Entrega: {preSale.DeliveryTime}   Validade (em dias): {preSale.ValidityDays}", normal);
        if (withPrices)
        {
            var terms = lookups.Find(LookupKind.PaymentTerms, preSale.PaymentTermsId)?.Text;
            var document = lookups.Find(LookupKind.DocumentType, preSale.DocumentTypeId)?.Text;
            Line($"Condições de Pagamento: {terms}   ({document})", normal);
        }

        Line($"Transportador(a): {carrier}", normal);
        Line($"Frete por conta: {(preSale.FreightPaidByRecipient ? "1 - Destinatário" : "0 - Emitente")}", normal);
        Line($"Vendedor: {rep}", normal);
    }
}
