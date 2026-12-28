using System.Globalization;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>Actions on an invoice that more than one screen offers.</summary>
internal static class InvoiceActions
{
    /// <summary>
    /// Our own DANFE, from the XML that UniNFe files when SEFAZ authorises. Without it, the stored invoice can be
    /// previewed, marked as having no fiscal value.
    /// </summary>
    public static void PrintDanfe(IWin32Window owner, Services services, string accessKey, bool onScreen = false)
    {
        var context = Context(services, accessKey);
        // UniNFe files what SEFAZ authorised under the month of issue.
        var month = DateTime.TryParse(context.Invoice["ide_dEmi"], CultureInfo.InvariantCulture, out var issued)
            ? issued.ToString("yyyyMM", CultureInfo.InvariantCulture) : "";
        var xml = Path.Combine(context.Config["pBackup"], "Autorizados", month, accessKey + "-procNFe.xml");
        var logo = context.Company["fLogotipo"];
        var problem = "Arquivo XML autorizado não encontrado.";
        if (File.Exists(xml))
        {
            try
            {
                var printer = new DanfePrinter(
                    Danfe.FromXml(File.ReadAllText(xml), context.Invoice["canc_nProt"].Trim() != ""), logo);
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
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or FormatException)
            {
                problem = $"Não foi possível ler o XML autorizado.\n{e.Message}";
            }
        }

        if (!Messages.Confirm(
            $"{problem}\n{xml}\n\nDeseja visualizar o DANFE com os dados gravados (sem valor fiscal)?"))
        {
            return;
        }

        var document = services.Invoices.Load(accessKey, needsCharges: false)
            ?? throw new IssueException("Erro ao localizar a NF-e ou seus itens.");
        new DanfePrinter(Danfe.FromStored(document), logo).Preview(owner);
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
