using A1.Core.Common;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Invoicing;

/// <summary>
/// The stored invoices, with the export of the UniNFe text file. The file is only written where the user
/// chooses: placing it in the UniNFe folder is what sends the invoice to SEFAZ.
/// </summary>
internal sealed class NfeListForm : Form
{
    private readonly INfeRepository _invoices;
    private readonly INfeEventRepository _events;
    private readonly Permissions _permissions;
    private readonly Services _services;
    private readonly TextBox _number = new() { Location = new Point(96, 10), Size = new Size(100, 20), MaxLength = 9 };
    private readonly DataGridView _grid = new()
    {
        Location = new Point(8, 40), Size = new Size(864, 400), ReadOnly = true, AllowUserToAddRows = false,
        AllowUserToDeleteRows = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false,
        RowHeadersVisible = false,
    };

    public NfeListForm(Services services)
    {
        _services = services;
        _invoices = services.Invoices;
        _events = services.InvoiceEvents;
        _permissions = services.Permissions.For("formFaturamentoNFeGerenciador");
        Text = "Gerenciador de NF-e";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(880, 484);

        foreach (var (title, width) in new[]
        {
            ("Número", 70), ("Série", 40), ("Emissão", 75), ("Destinatário", 270), ("Total", 85), ("Ambiente", 80),
            ("Situação", 220),
        })
        {
            _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = title, Width = width });
        }

        var search = new Button { Text = "&Pesquisar", Location = new Point(204, 8), Size = new Size(90, 26) };
        var export = new Button { Text = "&Gerar TXT...", Location = new Point(762, 446), Size = new Size(110, 30) };
        search.Click += (_, _) => Reload();
        export.Click += (_, _) => Export();
        _number.KeyPress += (_, e) => e.Handled = !char.IsControl(e.KeyChar) && !char.IsAsciiDigit(e.KeyChar);
        AcceptButton = search;
        Controls.AddRange([new Label { Text = "Número NF:", Location = new Point(8, 13), AutoSize = true }, _number, search, _grid, export]);

        var x = 8;
        foreach (var (title, action) in new (string, Action<NfeSummary>)[]
        {
            ("Atualizar &retorno", UpdateReturns), ("&Cancelar NF-e...", Cancel), ("Carta de C&orreção...", Correct),
            ("E&xcluir", Remove), ("Trocar &vendedor...", ChangeSeller),
        })
        {
            var button = new Button { Text = title, Location = new Point(x, 446), Size = new Size(130, 30) };
            button.Click += (_, _) => OnSelected(action);
            Controls.Add(button);
            x += 136;
        }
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
    }

    private void Reload()
    {
        _grid.Rows.Clear();
        foreach (var invoice in _invoices.Latest(_number.Text, 200))
        {
            var row = _grid.Rows.Add(
                invoice.Number, invoice.Series, invoice.IssueDate, invoice.Recipient, invoice.Total,
                invoice.Production ? "Produção" : "Homologação", invoice.Status);
            _grid.Rows[row].Tag = invoice;
        }
    }

    private void OnSelected(Action<NfeSummary> action)
    {
        if (_grid.CurrentRow?.Tag is not NfeSummary invoice)
        {
            Messages.Info("Selecione uma Nota Fiscal!");
            return;
        }

        try
        {
            action(invoice);
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
        catch (IOException problem)
        {
            Messages.Error(problem.Message);
        }
    }

    private EventContext Context(NfeSummary invoice) =>
        _events.Load(invoice.AccessKey) ?? throw new IssueException("Nota Fiscal não encontrada.");

    // Reads the answers UniNFe saved, without moving or deleting any file.
    private void UpdateReturns(NfeSummary invoice)
    {
        var context = Context(invoice);
        var folder = context.Config["pRetorno"];
        if (!Directory.Exists(folder))
        {
            throw new IssueException($"Pasta de retorno do UniNFe não encontrada: {folder}");
        }

        var values = NfeEvents.Returns(context.Invoice, name =>
        {
            var path = Path.Combine(folder, name);
            return File.Exists(path) ? File.ReadAllText(path) : null;
        });
        _events.Update(invoice.AccessKey, values);
        Messages.Info(values.Count == 0 ? "Nenhum retorno encontrado." : values.GetValueOrDefault("StatusNFe", "Atualizado."));
        Reload();
    }

    private void Cancel(NfeSummary invoice)
    {
        Require(_permissions.Delete);
        var context = Context(invoice);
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
        Messages.Info("Cancelamento registrado. Salve o arquivo na pasta de envio do UniNFe para enviá-lo à SEFAZ.");
        Prompts.SaveText(this, file.Name, file.Lines);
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
        Prompts.SaveText(this, file.Name, file.Lines);
    }

    private void Remove(NfeSummary invoice)
    {
        Require(_permissions.Delete);
        var context = Context(invoice);
        if (context.Invoice["nProt"].Trim() != "")
        {
            throw new IssueException("Nota Fiscal já registrada na Receita Federal. Não é possível excluir!");
        }

        if (Messages.Confirm(
            $"EXCLUIR a NF-e {invoice.Number}, seus itens e contas a receber? Não é possível desfazer."))
        {
            _events.Delete(context);
            Reload();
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

    private void Export()
    {
        if (!_permissions.Print)
        {
            Messages.Error("Acesso NEGADO!");
            return;
        }

        if (_grid.CurrentRow?.Tag is not NfeSummary invoice || _invoices.Load(invoice.AccessKey) is not { } document)
        {
            Messages.Info("Erro ao localizar NF-e, seus itens ou a cobrança.");
            return;
        }

        if (invoice.Production && !Messages.Confirm(
            $"A NF-e {invoice.Number} é de PRODUÇÃO. Se o arquivo for colocado na pasta do UniNFe, ele será enviado " +
            "à SEFAZ. Deseja gerar o arquivo?"))
        {
            return;
        }

        NfeExport.Save(this, document);
    }
}
