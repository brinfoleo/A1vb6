using System.Globalization;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>Actions on an invoice that more than one screen offers.</summary>
internal static class InvoiceActions
{
    /// <summary>
    /// Our own DANFE, from the XML that UniNFe files when SEFAZ authorises. Without it, the XML generated in the
    /// storage folder, or else the stored invoice, is previewed, marked as not authorised.
    /// </summary>
    public static void PrintDanfe(IWin32Window owner, Services services, string accessKey, bool onScreen = false)
    {
        var context = Context(services, accessKey);
        var cancelled = context.Invoice["canc_nProt"].Trim() != "";
        var logo = context.Company["fLogotipo"];
        // UniNFe files what SEFAZ authorised under the month of issue.
        var month = DateTime.TryParse(context.Invoice["ide_dEmi"], CultureInfo.InvariantCulture, out var issued)
            ? issued.ToString("yyyyMM", CultureInfo.InvariantCulture) : "";
        var authorised = Read(
            Path.Combine(context.Config["pBackup"], "Autorizados", month, accessKey + "-procNFe.xml"), cancelled);
        if (authorised is not null)
        {
            var printer = new DanfePrinter(authorised, logo);
            // The VB6 setting: preview first, or go straight to the printer.
            if (onScreen || NfeExport.Ticked(context.Config["DANFEVisualizar"]))
            {
                printer.Preview(owner);
            }
            else
            {
                printer.Print(owner);
            }

            return;
        }

        // Without authorisation it is always previewed, never sent straight to the printer.
        var generated = Read(
            Path.Combine(context.Config["pFileArmazenamento"], NfeXml.FileName(context.Invoice)), cancelled);
        // The name has the number only, which may have been used again for another invoice.
        if (generated?.AccessKey != accessKey)
        {
            var document = services.Invoices.Load(accessKey, needsCharges: false)
                ?? throw new IssueException("Erro ao localizar a NF-e ou seus itens.");
            generated = Danfe.FromStored(document);
        }

        new DanfePrinter(generated, logo).Preview(owner);
    }

    // Null when the file is not there or cannot be read.
    private static Danfe? Read(string path, bool cancelled)
    {
        if (!File.Exists(path))
        {
            return null;
        }

        try
        {
            return Danfe.FromXml(File.ReadAllText(path), cancelled);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or FormatException
            or System.Xml.XmlException)
        {
            Messages.Info($"Não foi possível ler o XML.\n{path}\n{e.Message}");
            return null;
        }
    }

    /// <summary>VB6 formRHFuncionarioTrocarComissao: who earns the commission. True when changed.</summary>
    public static bool ChangeSeller(IWin32Window owner, Services services, string accessKey, string number)
    {
        if (!services.Permissions.For("formRHFuncionarioTrocarComissao").Edit)
        {
            throw new IssueException("Acesso NEGADO!");
        }

        using var dialog = new Form
        {
            Text = $"Trocar vendedor da NF-e {number}", ClientSize = new Size(380, 90),
            Font = new Font("Microsoft Sans Serif", 8.25F), StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
        };
        var seller = Grids.Combo(new Point(12, 14), 350);
        Grids.Fill(seller, services.Payroll.EmployeeNames());
        Grids.Select(
            seller,
            int.TryParse(Context(services, accessKey).Invoice["ger_Vendedor"], out var current) ? current : 0);
        var ok = new Button { Text = "&Salvar", DialogResult = DialogResult.OK, Location = new Point(282, 50), Size = new Size(80, 28) };
        dialog.Controls.AddRange([seller, ok]);
        if (dialog.ShowDialog(owner) != DialogResult.OK || Grids.Id(seller) <= 0)
        {
            return false;
        }

        services.Payroll.ChangeSeller(accessKey, Grids.Id(seller));
        Messages.Info("Registro alterado com sucesso!");
        return true;
    }

    private static EventContext Context(Services services, string accessKey) =>
        services.InvoiceEvents.Load(accessKey) ?? throw new IssueException("Nota Fiscal não encontrada.");
}
