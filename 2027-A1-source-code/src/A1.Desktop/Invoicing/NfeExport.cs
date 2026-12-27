using A1.Core.Invoicing;

namespace A1.Desktop.Invoicing;

/// <summary>Writes the UniNFe text file where the user chooses, as VB6 does: Windows-1252, final line break.</summary>
internal static class NfeExport
{
    public static void Save(IWin32Window owner, NfeDocument document)
    {
        if (Common.Prompts.SaveText(owner, NfeText.FileName(document.Header), NfeText.Lines(document)))
        {
            Messages.Info("Arquivo gerado.");
        }
    }
}
