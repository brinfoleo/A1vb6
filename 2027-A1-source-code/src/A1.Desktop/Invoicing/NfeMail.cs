using System.Globalization;
using System.Net;
using System.Net.Mail;
using A1.Core.Invoicing;

namespace A1.Desktop.Invoicing;

/// <summary>A message with the XML of an invoice, sent through the server in the company settings.</summary>
internal sealed record NfeMail(string To, string Subject, string Body, string Attachment)
{
    /// <summary>The text VB6 writes, for the invoice or for its cancellation.</summary>
    public static NfeMail Compose(NfeRow invoice, string companyName, string attachment, bool cancellation)
    {
        var (number, recipient) = (invoice["ide_nNF"], invoice["dest_xNome"]);
        var issued = DateTime.TryParse(invoice["ide_dEmi"], CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
            : invoice["ide_dEmi"];
        var subject = $"{(cancellation ? "CANCELAMENTO da " : "")}NFe n.{number} de {issued} - {recipient}";
        var opening = cancellation
            ? $"Você está recebendo o CANCELAMENTO da Nota Fiscal Eletrônica número {number}, de {companyName}.\r\n" +
              "Anexo à este e-mail você está recebendo também o arquivo XML do cancelamento da Nota Fiscal Eletrônica."
            : $"Você está recebendo a Nota Fiscal Eletrônica número {number}, de {companyName}. Além disso, junto com " +
              "a mercadoria seguirá o DANFE (Documento Auxiliar da Nota Fiscal Eletrônica), impresso em papel que " +
              "acompanha o transporte das mesmas.\r\n" +
              "Anexo à este e-mail você está recebendo também o arquivo XML da Nota Fiscal Eletrônica.";
        var body =
            "Prezado cliente,\r\n\r\n" + opening +
            " Este arquivo deve ser armazenado eletronicamente por sua empresa pelo prazo de 05 (cinco) anos, conforme " +
            "previsto na legislação tributária (Art. 173 do Código Tributário Nacional e § 4º da Lei 5.172 de " +
            "25/10/1966).\r\n" +
            "Para se certificar que esta NF-e é válida, queira por favor consultar sua autenticidade no site nacional " +
            "do projeto NF-e (www.nfe.fazenda.gov.br), utilizando a chave de acesso.\r\n\r\n" +
            $"Atenciosamente,\r\n\r\n{companyName}\r\n\r\n" +
            "Esse e-mail, bem como seu(s) anexo(s), foi gerado pelo sistema A1.";
        return new NfeMail("", subject, body, attachment);
    }

    /// <summary>Sends with the settings of the company. Throws <see cref="IssueException"/> when it cannot.</summary>
    public void Send(NfeRow config, string senderName)
    {
        var (host, sender) = (config["MailSMTP"].Trim(), config["MailEndereco"].Trim());
        if (host == "" || sender == "")
        {
            throw new IssueException("Preencha o servidor SMTP e o endereço de e-mail em Configurações.");
        }

        var port = int.TryParse(config["MailSMTPPorta"], out var number) && number > 0 ? number : 25;
        if (port == 465)
        {
            throw new IssueException("A porta 465 não é suportada. Use a porta 587 do servidor de e-mail.");
        }

        try
        {
            using var message = new MailMessage { Subject = Subject, Body = Body, From = new(sender, senderName) };
            foreach (var address in To.Split([';', ','], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                message.To.Add(address);
            }

            using var file = new Attachment(Attachment);
            message.Attachments.Add(file);
            using var client = new SmtpClient(host, port) { EnableSsl = port == 587, Timeout = 60_000 };
            if (config["MailLogin"].Trim() is { Length: > 0 } login)
            {
                client.Credentials = new NetworkCredential(login, config["MailSenha"]);
            }

            client.Send(message);
        }
        catch (Exception e) when (e is SmtpException or FormatException or InvalidOperationException or IOException)
        {
            throw new IssueException($"Falha no envio do e-mail.\n\n{e.InnerException?.Message ?? e.Message}");
        }
    }
}
