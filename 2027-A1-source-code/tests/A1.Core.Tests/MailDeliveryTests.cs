using System.Net;
using System.Net.Mail;
using System.Net.Sockets;
using A1.Core.Common;

namespace A1.Core.Tests;

/// <summary>Servers that offer no secure connection, such as the one the VB6 application was set up with.</summary>
public class MailDeliveryTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task AServerWithoutSecureConnectionStillReceivesTheMessage(bool secure)
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        var commands = new List<string>();
        var server = Task.Run(() => Serve(listener, commands));
        using var message = new MailMessage("nfe@example.com", "cliente@example.com", "NFe", "XML");

        MailDelivery.Send(
            message, "127.0.0.1", ((IPEndPoint)listener.LocalEndpoint).Port,
            new NetworkCredential("nfe@example.com", "secret"), secure);

        await server.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Contains(commands, c => c.StartsWith("AUTH", StringComparison.Ordinal));
        Assert.Contains("DATA", commands);
    }

    // Accepts connections until one of them delivers a message.
    private static void Serve(TcpListener listener, List<string> commands)
    {
        while (!commands.Contains("DATA"))
        {
            using var connection = listener.AcceptTcpClient();
            using var reader = new StreamReader(connection.GetStream());
            using var writer = new StreamWriter(connection.GetStream()) { NewLine = "\r\n", AutoFlush = true };
            writer.WriteLine("220 test");
            while (reader.ReadLine() is { } line)
            {
                commands.Add(line);
                if (line.StartsWith("EHLO", StringComparison.Ordinal))
                {
                    writer.WriteLine("250-test");
                    writer.WriteLine("250 AUTH LOGIN");
                }
                else if (line.StartsWith("AUTH", StringComparison.Ordinal))
                {
                    writer.WriteLine("334 VXNlcm5hbWU6");
                    if (line.Split(' ').Length < 3)
                    {
                        reader.ReadLine();
                        writer.WriteLine("334 UGFzc3dvcmQ6");
                    }

                    reader.ReadLine();
                    writer.WriteLine("235 ok");
                }
                else if (line == "DATA")
                {
                    writer.WriteLine("354 go");
                    while (reader.ReadLine() is not (null or "."))
                    {
                    }

                    writer.WriteLine("250 ok");
                }
                else if (line == "QUIT")
                {
                    writer.WriteLine("221 bye");
                    break;
                }
                else
                {
                    writer.WriteLine("250 ok");
                }
            }
        }
    }
}
