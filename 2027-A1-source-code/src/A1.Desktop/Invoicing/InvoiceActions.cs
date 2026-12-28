using System.Globalization;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>Actions on an invoice that more than one screen offers.</summary>
internal static class InvoiceActions
{
    // As VB6: UniDANFe prints from the authorised XML; when it cannot, our own "espelho" is offered.
    public static void PrintDanfe(IWin32Window owner, Services services, string accessKey)
    {
        var context = Context(services, accessKey);
        var program = Path.Combine(context.Config["pUniDANFe"], "Unidanfe.exe");
        // UniNFe files what SEFAZ authorised under the month of issue.
        var month = DateTime.TryParse(context.Invoice["ide_dEmi"], CultureInfo.InvariantCulture, out var issued)
            ? issued.ToString("yyyyMM", CultureInfo.InvariantCulture) : "";
        var xml = Path.Combine(context.Config["pBackup"], "Autorizados", month, accessKey + "-procNFe.xml");
        var logo = context.Company["fLogotipo"];
        var missing = !File.Exists(xml) ? "Arquivo XML não encontrado."
            : !File.Exists(program) ? "UniDANFe não encontrado. Confira a pasta em Configurações."
            : "";
        if (missing == "")
        {
            var cancelled = context.Invoice["canc_nProt"] == "" ? 0 : 1;
            var show = context.Config["DANFEVisualizar"] is { Length: > 0 } value ? value : "0";
            // The argument style UniDANFe reads, so it is not passed as a list.
            using var process = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(program)
            {
                Arguments = $"I=\"selecionar\" A=\"{xml}\" CC=\"{cancelled}\" M=1 V={show} L=\"{logo}\"",
                UseShellExecute = false,
            });
            return;
        }

        if (!Messages.Confirm($"{missing}\n\nDeseja visualizar o espelho da nota fiscal?"))
        {
            return;
        }

        var document = services.Invoices.Load(accessKey, needsCharges: false)
            ?? throw new IssueException("Erro ao localizar a NF-e ou seus itens.");
        new DanfePrinter(document, logo).Preview(owner);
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
