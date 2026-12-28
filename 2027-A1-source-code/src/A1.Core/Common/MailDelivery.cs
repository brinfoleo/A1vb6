using System.Net;
using System.Net.Mail;

namespace A1.Core.Common;

/// <summary>Hands a message to an SMTP server.</summary>
public static class MailDelivery
{
    /// <summary>
    /// With <paramref name="secure"/>, the connection is encrypted when the server offers it. Otherwise the message,
    /// password included, goes as VB6 sends it, without encryption.
    /// </summary>
    public static void Send(MailMessage message, string host, int port, NetworkCredential? credentials, bool secure)
    {
        using var client = new SmtpClient(host, port) { EnableSsl = secure, Timeout = 60_000 };
        client.Credentials = credentials;
        try
        {
            client.Send(message);
        }
        // Raised before the password or the message is sent; the runtime has no code of its own for it.
        catch (SmtpException e) when (secure && e.Message.Contains("secure connections", StringComparison.Ordinal))
        {
            Send(message, host, port, credentials, secure: false);
        }
    }
}
