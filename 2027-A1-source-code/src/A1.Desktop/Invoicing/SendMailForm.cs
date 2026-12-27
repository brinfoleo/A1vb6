using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>Checks the message before it goes (VB6 formFaturamentoSendMail).</summary>
internal sealed class SendMailForm : Form
{
    private readonly ComboBox _to = new() { Location = new Point(90, 12), Width = 470 };
    private readonly TextBox _subject = new() { Location = new Point(90, 42), Width = 470 };
    private readonly TextBox _attachment = new() { Location = new Point(90, 72), Width = 470, ReadOnly = true };
    private readonly TextBox _body = new()
    {
        Location = new Point(12, 104), Size = new Size(548, 260), Multiline = true, ScrollBars = ScrollBars.Vertical,
    };
    private readonly Action<NfeMail> _send;

    /// <param name="send">Sends the message; it throws <see cref="IssueException"/> when that fails.</param>
    public SendMailForm(NfeMail mail, IReadOnlyList<MailAddress> addresses, Action<NfeMail> send)
    {
        _send = send;
        Font = new Font("Microsoft Sans Serif", 8.25F);
        Text = "Enviar XML por e-mail";
        ClientSize = new Size(572, 412);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;

        var known = addresses.Where(a => a.Address.Trim() != "").ToList();
        _to.Items.AddRange([.. known.Select(a => $"{a.Label}: {a.Address.Trim().ToLowerInvariant()}")]);
        _to.Text = known.FirstOrDefault(a => a.Label == "NFe")?.Address.Trim().ToLowerInvariant() ?? "";
        // Picking an entry leaves only the address in the box.
        _to.SelectionChangeCommitted += (_, _) => BeginInvoke(() =>
        {
            if (_to.SelectedIndex >= 0)
            {
                var address = known[_to.SelectedIndex].Address.Trim().ToLowerInvariant();
                _to.SelectedIndex = -1;
                _to.Text = address;
            }
        });
        (_subject.Text, _body.Text, _attachment.Text) = (mail.Subject, mail.Body, mail.Attachment);

        var cancel = new Button { Text = "&Cancelar", Location = new Point(470, 372), Size = new Size(90, 28), DialogResult = DialogResult.Cancel };
        Controls.AddRange(
        [
            Grids.Caption("Para:", 12, 15), _to, Grids.Caption("Assunto:", 12, 45), _subject,
            Grids.Caption("Anexo:", 12, 75), _attachment, _body,
            Grids.Button("&Enviar", 370, 372, Send, 90), cancel,
        ]);
        CancelButton = cancel;
    }

    private void Send()
    {
        if (_to.Text.Trim() == "")
        {
            Messages.Info("Informe um e-mail, por favor!");
            return;
        }

        Cursor.Current = Cursors.WaitCursor;
        try
        {
            _send(new NfeMail(_to.Text.Trim(), _subject.Text, _body.Text, _attachment.Text));
            DialogResult = DialogResult.OK;
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
        finally
        {
            Cursor.Current = Cursors.Default;
        }
    }
}
