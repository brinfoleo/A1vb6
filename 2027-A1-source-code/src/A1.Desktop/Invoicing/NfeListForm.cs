using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>
/// The invoice manager, laid out as the VB6 screen. Nothing is put in the UniNFe send folder by itself: the
/// files are only written where the user chooses, and placing one there is what sends it to SEFAZ.
/// </summary>
internal sealed partial class NfeListForm : Form
{
    private const int Seconds = 10;

    private readonly INfeRepository _invoices;
    private readonly INfeEventRepository _events;
    private readonly Permissions _permissions;
    private readonly Services _services;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 1000 };
    private int _countdown = Seconds;

    public NfeListForm(Services services)
    {
        _services = services;
        _invoices = services.Invoices;
        _events = services.InvoiceEvents;
        _permissions = services.Permissions.For("formFaturamentoNFeGerenciador");
        Font = new Font("Microsoft Sans Serif", 8.25F);
        InitializeComponent();
        WindowState = FormWindowState.Maximized;
        BuildToolbar();
        BuildGrid();

        txtObs.ReadOnly = true;
        txtObs.ScrollBars = ScrollBars.Vertical;
        cboCliente.DropDown += (_, _) => FillRecipients();
        foreach (var box in new[] { txtnNFIni, txtnNFFin })
        {
            box.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        }

        optListagem_0.Checked = chkNFeEnviadasRF.Checked = true;
        foreach (var option in new[] { optListagem_0, optListagem_1, optListagem_2 })
        {
            option.CheckedChanged += (_, _) => EnableFilters();
        }

        EnableFilters();
        chkAtualizar.CheckedChanged += (_, _) => ShowCountdown(Seconds);
        chkAtualizar.Checked = true;
        _timer.Tick += (_, _) => Tick();
    }

    private void BuildToolbar()
    {
        Button("refresh", "Atualizar", Reload);
        Split("danfe", "Imprimir Danfe", ("DANFe", () => OnSelected(PrintDanfe)),
            ("Protocolo de Cancelamento", () => OnSelected(PrintCancellation)));
        Separator();
        Button("delete", "Excluir NFe", () => OnSelected(Remove));
        Separator();
        Button("authorise", "Solicitar Autorização da SEFAZ", () => OnSelected(Export));
        Button("nfestatus", "Consultar Situação NF-e", () => OnSelected(Consult));
        Button("nfecancel", "Cancelar NF-e", () => OnSelected(Cancel));
        Split(
            "xml", "Exportar XML",
            ("Exportar XML Autorização", () => OnSelected(invoice => ExportXml(invoice, "-procNFe.xml"))),
            ("Exportar XML Cancelamento", () => OnSelected(invoice => ExportXml(invoice, "-procCancNFe.xml"))));
        Separator();
        Button("invoiceprint", "Imprimir Fatura(s)", () => OnSelected(PrintCharges));
        Separator();
        Split(
            "mail", "Enviar XML por e-mail",
            ("Enviar XML da NFe por e-mail", () => OnSelected(invoice => SendXml(invoice, cancellation: false))),
            ("Enviar XML Cancelamento por e-mail", () => OnSelected(invoice => SendXml(invoice, cancellation: true))));
        Separator();
        Button("edit", "Carta de Correção", () => OnSelected(Correct));
        Button("useredit", "Trocar vendedor", () => OnSelected(ChangeSeller));
        Controls.Add(_toolbar);
    }

    private void Separator() => _toolbar.Items.Add(new ToolStripSeparator());

    private static Bitmap Picture(string name)
    {
        using var stream = typeof(NfeListForm).Assembly.GetManifestResourceStream($"{name}.ico")!;
        using var icon = new Icon(stream, 16, 16);
        return icon.ToBitmap();
    }

    private void Button(string icon, string tooltip, Action action) =>
        _toolbar.Items.Add(new ToolStripButton(tooltip, Picture(icon), (_, _) => action())
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        });

    // The first entry is also what clicking the button does, as on the VB6 toolbar.
    private void Split(string icon, string tooltip, params (string Text, Action Action)[] entries)
    {
        var button = new ToolStripSplitButton(tooltip, Picture(icon)) { DisplayStyle = ToolStripItemDisplayStyle.Image };
        button.ButtonClick += (_, _) => entries[0].Action();
        foreach (var (text, action) in entries)
        {
            button.DropDownItems.Add(text, null, (_, _) => action());
        }

        _toolbar.Items.Add(button);
    }

    private void BuildGrid()
    {
        msfgNotas.ReadOnly = true;
        msfgNotas.AllowUserToAddRows = msfgNotas.AllowUserToDeleteRows = msfgNotas.AllowUserToResizeRows = false;
        msfgNotas.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        msfgNotas.MultiSelect = false;
        msfgNotas.RowHeadersVisible = false;
        msfgNotas.BackgroundColor = SystemColors.ControlDark;
        foreach (var (title, width) in new[]
        {
            ("ID", 45), ("Numero da NF", 95), ("Chave de Acesso", 270), ("Num. Protocolo", 100), ("Emissão", 70),
            ("Destinatário", 270), ("Status", 330), ("Usuário", 80),
        })
        {
            msfgNotas.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = title, Width = width });
        }

        // Looking at an invoice stops the automatic update, so it does not move under the user.
        msfgNotas.CellClick += (_, _) => chkAtualizar.Checked = false;
        msfgNotas.SelectionChanged += (_, _) => ShowSelected();
    }

    // VB6 Form_Resize: the filter and the grid take the width, the two bottom boxes share it.
    protected override void OnLayout(LayoutEventArgs levent)
    {
        base.OnLayout(levent);
        if (msfgNotas is null || ClientSize.Width < 200 || ClientSize.Height < 250)
        {
            return;
        }

        var margin = frmFiltro.Left;
        var width = ClientSize.Width - 2 * margin;
        var bottom = txtObs.Height;
        frmFiltro.Width = width;
        msfgNotas.SetBounds(margin, frmFiltro.Bottom + 6, width, ClientSize.Height - frmFiltro.Bottom - bottom - 18);
        var half = (width - margin) / 2;
        txtObs.SetBounds(margin, msfgNotas.Bottom + 6, half, bottom);
        frmEnvioEmail.SetBounds(margin + half + margin, txtObs.Top, width - half - margin, bottom);
        lstEnvMail.Size = new Size(frmEnvioEmail.Width - 2 * lstEnvMail.Left, bottom - lstEnvMail.Top - 6);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (!_permissions.View)
        {
            Messages.Error("Acesso NEGADO!");
            Close();
            return;
        }

        Reload();
        _timer.Start();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _timer.Dispose();
        }

        base.Dispose(disposing);
    }

    private void EnableFilters()
    {
        dtpDtInicio.Enabled = dtpDtFinal.Enabled = optListagem_0.Checked;
        txtnNFIni.Enabled = txtnNFFin.Enabled = optListagem_1.Checked;
        cboCliente.Enabled = optListagem_2.Checked;
    }

    private void ShowCountdown(int seconds)
    {
        _countdown = seconds;
        chkAtualizar.Font = new Font(Font, chkAtualizar.Checked ? FontStyle.Bold : FontStyle.Regular);
        chkAtualizar.Text = chkAtualizar.Checked
            ? $"Atualizar automaticamente...{seconds}" : "Atualizar automaticamente...";
    }

    private void Tick()
    {
        // Not while a question or a dialog is open over the screen.
        if (!chkAtualizar.Checked || !CanFocus)
        {
            return;
        }

        if (_countdown > 1)
        {
            ShowCountdown(_countdown - 1);
            return;
        }

        ShowCountdown(Seconds);
        try
        {
            Reload();
        }
        catch
        {
            // Otherwise the same failure comes back every ten seconds.
            chkAtualizar.Checked = false;
            throw;
        }
    }

    private void FillRecipients()
    {
        var typed = cboCliente.Text;
        cboCliente.Items.Clear();
        cboCliente.Items.AddRange([.. _invoices.Recipients(typed)]);
        cboCliente.Text = typed;
    }

    // Null while the chosen filter is incomplete, when VB6 lists nothing.
    private NfeListFilter? Filter()
    {
        var by = optListagem_1.Checked ? NfeListBy.Number
            : optListagem_2.Checked ? NfeListBy.Recipient : NfeListBy.IssueDate;
        var (first, last, recipient) = (txtnNFIni.Text.Trim(), txtnNFFin.Text.Trim(), cboCliente.Text.Trim());
        return by == NfeListBy.Number && (first == "" || last == "") || by == NfeListBy.Recipient && recipient == ""
            ? null
            : new NfeListFilter(
                by, DateOnly.FromDateTime(dtpDtInicio.Value), DateOnly.FromDateTime(dtpDtFinal.Value),
                first, last, recipient, chkNFeEnviadasRF.Checked);
    }

    private NfeSummary? Selected => msfgNotas.CurrentRow?.Tag as NfeSummary;

    private void Reload()
    {
        var selected = Selected?.Id;
        var invoices = Filter() is { } filter ? _invoices.List(filter) : [];
        if (ReadReturns(invoices) && Filter() is { } again)
        {
            invoices = _invoices.List(again);
        }

        msfgNotas.Rows.Clear();
        foreach (var invoice in invoices)
        {
            var index = msfgNotas.Rows.Add(
                invoice.Id, invoice.Number, invoice.AccessKey, invoice.Protocol,
                invoice.IssueDate?.ToString("dd/MM/yyyy") ?? "", invoice.Recipient, invoice.Status, invoice.User);
            msfgNotas.Rows[index].Tag = invoice;
            if (invoice.Id == selected)
            {
                msfgNotas.CurrentCell = msfgNotas.Rows[index].Cells[0];
            }
        }

        ShowSelected();
    }

    // VB6 reads what UniNFe answered while listing; no file is moved or deleted.
    private bool ReadReturns(IReadOnlyList<NfeSummary> invoices)
    {
        var changed = false;
        foreach (var invoice in invoices.Where(i => i.AwaitsReturn))
        {
            if (_events.Load(invoice.AccessKey) is not { } context || !Directory.Exists(context.Config["pRetorno"]))
            {
                continue;
            }

            try
            {
                var values = NfeEvents.Returns(context.Invoice, name =>
                {
                    var path = Path.Combine(context.Config["pRetorno"], name);
                    return File.Exists(path) ? File.ReadAllText(path) : null;
                });
                if (values.Count > 0)
                {
                    _events.Update(invoice.AccessKey, values);
                    changed = true;
                }
            }
            catch (IOException)
            {
                // UniNFe may still be writing the file: the next update reads it.
            }
        }

        return changed;
    }

    private void ShowSelected()
    {
        lstEnvMail.Items.Clear();
        if (Selected is not { } invoice)
        {
            txtObs.Text = "";
            return;
        }

        var correction = _events.LastCorrection(invoice.AccessKey);
        txtObs.Text = string.Join(
            Environment.NewLine,
            invoice.AccessKey, invoice.Status, correction == "" ? "" : $"Carta de Correção: {correction}",
            $"Emissor: {invoice.User}");
        lstEnvMail.Items.AddRange([.. _invoices.EmailLog(invoice.AccessKey)]);
    }

    private void OnSelected(Action<NfeSummary> action)
    {
        if (Selected is not { } invoice)
        {
            Messages.Info("Selecione uma Nota Fiscal!");
            return;
        }

        chkAtualizar.Checked = false;
        try
        {
            action(invoice);
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
        catch (Exception problem) when (problem is IOException or UnauthorizedAccessException
            or System.ComponentModel.Win32Exception or System.Drawing.Printing.InvalidPrinterException)
        {
            Messages.Error(problem.Message);
        }
    }

    private EventContext Context(NfeSummary invoice) =>
        _events.Load(invoice.AccessKey) ?? throw new IssueException("Nota Fiscal não encontrada.");

    private void Cancel(NfeSummary invoice)
    {
        Require(_permissions.Delete);
        var context = Context(invoice);
        if (context.Invoice["nProt"].Trim() == "")
        {
            throw new IssueException("Nota Fiscal NAO REGISTRADA NA RECEITA FEDERAL. Será impossivel cancelar!");
        }

        if (Prompts.Text(this, $"Justificativa do cancelamento da NF-e {invoice.Number} (mínimo 15 caracteres):") is not { } reason)
        {
            return;
        }

        if (NfeEvents.WhyNotCancel(context, reason, DateTime.Now) is { } problem)
        {
            throw new IssueException(problem);
        }

        if (!Messages.Confirm(
            $"Cancelar a NF-e {invoice.Number}? O estoque é estornado e as contas a receber são excluídas."))
        {
            return;
        }

        var file = NfeEvents.Cancellation(context, reason);
        _events.Cancel(context, reason);
        Messages.Info("Cancelamento registrado.");
        NfeExport.SaveFile(this, _services, file.Name, file.Lines);
        Reload();
    }

    private void Correct(NfeSummary invoice)
    {
        Require(_permissions.Edit);
        var context = Context(invoice);
        if (context.Invoice["nProt"].Trim() == "")
        {
            throw new IssueException("A carta de correção só é possível em NF-e autorizada.");
        }

        var text = Prompts.Text(
            this, $"Correção da NF-e {invoice.Number} (mínimo 15 caracteres):",
            _events.LastCorrection(invoice.AccessKey), multiline: true);
        if (text is null)
        {
            return;
        }

        if (text.Trim().Length < 15)
        {
            throw new IssueException("Tamanho mínimo de 15 caracteres.");
        }

        var file = NfeEvents.Correction(context, _events.SaveCorrection(context, text), text);
        NfeExport.SaveFile(this, _services, file.Name, file.Lines);
        ShowSelected();
    }

    private void Remove(NfeSummary invoice)
    {
        Require(_permissions.Delete);
        var context = Context(invoice);
        if (context.Invoice["nProt"].Trim() != "")
        {
            throw new IssueException("Nota Fiscal JA REGISTRADA NA RECEITA FEDERAL. Será impossivel excluir!");
        }

        if (Messages.Confirm(
            $"EXCLUIR a NF-e {invoice.Number}, seus itens e contas a receber? Não é possível desfazer."))
        {
            _events.Delete(context);
            Reload();
        }
    }

    // UniNFe files what SEFAZ authorised under the month of issue.
    private static string Authorised(EventContext context, NfeSummary invoice, string suffix) => Path.Combine(
        context.Config["pBackup"], "Autorizados", invoice.IssueDate?.ToString("yyyyMM") ?? "",
        invoice.AccessKey + suffix);

    // As VB6: UniDANFe prints from the authorised XML; when it cannot, our own "espelho" is offered.
    private void PrintDanfe(NfeSummary invoice)
    {
        Require(_permissions.Print);
        var context = Context(invoice);
        var program = Path.Combine(context.Config["pUniDANFe"], "Unidanfe.exe");
        var xml = Authorised(context, invoice, "-procNFe.xml");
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

        var document = _invoices.Load(invoice.AccessKey, needsCharges: false)
            ?? throw new IssueException("Erro ao localizar a NF-e ou seus itens.");
        new DanfePrinter(document, logo).Preview(this);
    }

    private void PrintCancellation(NfeSummary invoice)
    {
        Require(_permissions.Print);
        var row = Context(invoice).Invoice;
        if (row["canc_nProt"] == "" && row["canc_xJust"] == "")
        {
            throw new IssueException("Essa Nota Fiscal não foi cancelada.");
        }

        CancellationProtocolPrinter.Preview(this, row);
    }

    private void Consult(NfeSummary invoice)
    {
        var context = Context(invoice);
        if (!Messages.Confirm($"Deseja consultar a SITUAÇÃO CADASTRAL da nota fiscal {invoice.Number}?"))
        {
            return;
        }

        var file = NfeEvents.Situation(context);
        if (NfeExport.SaveFile(this, _services, file.Name, file.Lines) is null)
        {
            return;
        }

        // With no status code the list looks for the answer again.
        _events.Update(invoice.AccessKey, new Dictionary<string, string>
        {
            ["cStat"] = "",
            ["StatusNFe"] = "Consultando a Situação da NFe junto a SEFAZ...",
        });
        Reload();
    }

    // As VB6, each title of the invoice prints the document of its type.
    private void PrintCharges(NfeSummary invoice)
    {
        Require(_permissions.Print);
        var titles = _invoices.TitleIds(invoice.AccessKey);
        if (titles.Count == 0)
        {
            throw new IssueException("Erro ao localizar a referência da NFe no Financeiro.");
        }

        foreach (var id in titles)
        {
            Finance.TitleDocuments.Print(this, _services, id, DateOnly.FromDateTime(DateTime.Today));
        }
    }

    private void SendXml(NfeSummary invoice, bool cancellation)
    {
        Require(_permissions.Print);
        var context = Context(invoice);
        if (context.Invoice["nProt"].Trim() == "")
        {
            throw new IssueException("Nota Fiscal NAO REGISTRADA NA RECEITA FEDERAL. Será impossivel Enviar!");
        }

        var xml = Authorised(context, invoice, cancellation ? "_110111_01-procEventoNFe.xml" : "-procNFe.xml");
        if (!File.Exists(xml))
        {
            throw new IssueException("Arquivo XML não encontrado. Envio cancelado!");
        }

        var customer = int.TryParse(context.Invoice["dest_idDest"], out var id) ? id : 0;
        var company = context.Company["Nome"];
        var kind = cancellation ? "XML de CANCELAMENTO" : "XML da NFe";
        using var dialog = new SendMailForm(
            NfeMail.Compose(context.Invoice, company, xml, cancellation), _invoices.MailAddresses(customer), mail =>
            {
                try
                {
                    mail.Send(context.Config, company);
                }
                catch (IssueException)
                {
                    _invoices.LogEmail(invoice.AccessKey, customer, $"Falha no envio do {kind} para {mail.To}");
                    throw;
                }

                _invoices.LogEmail(invoice.AccessKey, customer, $"Enviado {kind} com sucesso para {mail.To}");
            });
        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            Messages.Info("E-mail enviado com sucesso.");
        }

        ShowSelected();
    }

    // VB6 copies the file UniNFe keeps in its backup folder.
    private void ExportXml(NfeSummary invoice, string suffix)
    {
        var source = Authorised(Context(invoice), invoice, suffix);
        if (!File.Exists(source))
        {
            throw new IssueException("XML não encontrado!");
        }

        using var dialog = new SaveFileDialog { FileName = invoice.AccessKey + suffix, Filter = "XML (*.xml)|*.xml" };
        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            File.Copy(source, dialog.FileName, overwrite: true);
            Messages.Info("NFe exportada com sucesso!");
        }
    }

    // VB6 formRHFuncionarioTrocarComissao: who earns the commission of an invoice.
    private void ChangeSeller(NfeSummary invoice)
    {
        Require(_services.Permissions.For("formRHFuncionarioTrocarComissao").Edit);
        using var dialog = new Form
        {
            Text = $"Trocar vendedor da NF-e {invoice.Number}", ClientSize = new Size(380, 90), Font = Font,
            StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false, MinimizeBox = false,
        };
        var seller = Grids.Combo(new Point(12, 14), 350);
        Grids.Fill(seller, _services.Payroll.EmployeeNames());
        Grids.Select(seller, int.TryParse(Context(invoice).Invoice["ger_Vendedor"], out var current) ? current : 0);
        var ok = new Button { Text = "&Salvar", DialogResult = DialogResult.OK, Location = new Point(282, 50), Size = new Size(80, 28) };
        dialog.Controls.AddRange([seller, ok]);
        if (dialog.ShowDialog(this) == DialogResult.OK && Grids.Id(seller) > 0)
        {
            _services.Payroll.ChangeSeller(invoice.AccessKey, Grids.Id(seller));
            Messages.Info("Registro alterado com sucesso!");
        }
    }

    private static void Require(bool allowed)
    {
        if (!allowed)
        {
            throw new IssueException("Acesso NEGADO!");
        }
    }

    // "Solicitar Autorização": writes the text file of the invoice again and sends it, as VB6 does.
    private void Export(NfeSummary invoice)
    {
        Require(_permissions.Print);
        if (!invoice.Sent)
        {
            throw new IssueException("Essa NFe não poderá ser transmitida a Receita Federal.");
        }

        if (_invoices.Load(invoice.AccessKey) is not { } document)
        {
            throw new IssueException("Erro ao localizar NF-e, seus itens ou a cobrança.");
        }

        var production = invoice.Production ? " de PRODUÇÃO" : "";
        if (!Messages.Confirm($"Deseja realmente enviar a NF-e {invoice.Number}{production} à Receita Federal?"))
        {
            return;
        }

        var path = NfeExport.SaveFile(
            this, _services, NfeText.FileName(document.Header), NfeText.Lines(document), toSend: true);
        if (path is not null && NfeExport.Send(path, Context(invoice).Config["pEnvio"]))
        {
            // As VB6, the old answer is cleared so the list looks for the new one.
            _events.Update(invoice.AccessKey, new Dictionary<string, string> { ["StatusNFe"] = "" });
            Reload();
        }
    }
}
