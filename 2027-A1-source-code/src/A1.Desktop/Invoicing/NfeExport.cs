using System.Xml;
using A1.Core.Invoicing;

namespace A1.Desktop.Invoicing;

/// <summary>
/// Writes the UniNFe text files in the storage folder of the settings, as VB6 does: Windows-1252, final line
/// break. The file is then copied to the UniNFe send folder, which transmits it to SEFAZ.
/// </summary>
internal static class NfeExport
{
    /// <summary>A check box of the VB6 settings or invoice type, as stored.</summary>
    public static bool Ticked(string value) => value.Trim() is not ("" or "0" or "False");

    /// <summary>
    /// The path written, or null when the user gave up. Asks where to save only when the storage folder cannot be
    /// used. <paramref name="toSend"/> leaves out the advice to copy the file by hand.
    /// </summary>
    public static string? SaveFile(
        IWin32Window owner, Services services, string fileName, IEnumerable<string> lines, bool toSend = false)
    {
        var advice = toSend ? "" : "\n\nPara enviá-lo à SEFAZ, copie-o para a pasta de envio do UniNFe.";
        var folder = services.Products.Settings().FileFolder.Trim();
        var problem = "A pasta de armazenamento de arquivos não está informada nas Configurações.";
        if (folder != "")
        {
            var path = Path.Combine(folder, fileName);
            try
            {
                if (Path.IsPathFullyQualified(folder) && Directory.Exists(folder))
                {
                    Common.Prompts.WriteText(path, lines);
                    if (!toSend)
                    {
                        Messages.Info($"Arquivo gravado em:\n{path}{advice}");
                    }

                    return path;
                }

                problem = $"A pasta de armazenamento de arquivos não foi encontrada:\n{folder}";
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                problem = $"Não foi possível gravar o arquivo:\n{e.Message}";
            }
        }

        Messages.Info(problem + "\n\nEscolha onde salvar o arquivo.");
        if (Common.Prompts.SaveText(owner, fileName, lines) is not { } chosen)
        {
            return null;
        }

        if (!toSend)
        {
            Messages.Info("Arquivo gerado." + advice);
        }

        return chosen;
    }

    /// <summary>
    /// The text file of an invoice and, beside it, its XML without signature. Only the text file is ever sent: with
    /// the XML in the send folder, UniNFe would transmit the invoice twice.
    /// </summary>
    public static string? SaveInvoice(
        IWin32Window owner, Services services, NfeDocument document, bool toSend, string sendFolder)
    {
        if (SaveFile(owner, services, NfeText.FileName(document.Header), NfeText.Lines(document), toSend) is not { } path)
        {
            return null;
        }

        var folder = Path.GetDirectoryName(Path.GetFullPath(path))!;
        var send = sendFolder.Trim();
        if (send != "" && Path.IsPathFullyQualified(send) && string.Equals(
            Path.TrimEndingDirectorySeparator(Path.GetFullPath(send)), folder, StringComparison.OrdinalIgnoreCase))
        {
            return path;
        }

        try
        {
            NfeXml.Build(document).Save(Path.Combine(folder, NfeXml.FileName(document.Header)));
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or XmlException or ArgumentException)
        {
            // The invoice goes on by its text file.
            Messages.Info($"O arquivo XML não foi gravado:\n{e.Message}");
        }

        return path;
    }

    /// <summary>Writes the file of an event or a query and sends it. True when it reached the send folder.</summary>
    public static bool SaveAndSend(
        IWin32Window owner, Services services, EventFile file, string sendFolder, string subject) =>
        SaveFile(owner, services, file.Name, file.Lines, toSend: true) is { } path && Send(path, sendFolder, subject);

    /// <summary>Copies the file to the UniNFe send folder, as VB6 MoverPastaEnvio_UniNFe. True when done.</summary>
    public static bool Send(string path, string sendFolder, string subject)
    {
        var folder = sendFolder.Trim();
        var problem = "A pasta de envio do UniNFe não está informada nas Configurações.";
        if (folder != "")
        {
            try
            {
                if (Path.IsPathFullyQualified(folder) && Directory.Exists(folder))
                {
                    var target = Path.Combine(folder, Path.GetFileName(path));
                    if (!Path.GetFullPath(target).Equals(Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase))
                    {
                        File.Copy(path, target, overwrite: true);
                    }

                    Messages.Info($"{subject}: arquivo enviado para a pasta do UniNFe.\n{target}");
                    return true;
                }

                problem = $"A pasta de envio do UniNFe não foi encontrada:\n{folder}";
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                problem = e.Message;
            }
        }

        Messages.Error($"{subject}: o arquivo NÃO foi enviado.\n\n{problem}\n\nO arquivo está em:\n{path}");
        return false;
    }
}
