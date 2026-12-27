using System.Globalization;
using A1.Core.Common;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>The financial manager (VB6 formFinanceiroContasPR): titles, their settlement and lists.</summary>
internal sealed class TitleListForm : Form
{
    private const int Limit = 2000;
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private readonly ITitleRepository _titles;
    private readonly Permissions _permissions;
    private readonly IBoletoRepository _boletos;
    private readonly BancoDoBrasilSettings? _bank;

    private readonly ComboBox _date = new() { Location = new Point(8, 8), Width = 100, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly DateTimePicker _from = new() { Location = new Point(114, 8), Width = 100, Format = DateTimePickerFormat.Short };
    private readonly DateTimePicker _to = new() { Location = new Point(240, 8), Width = 100, Format = DateTimePickerFormat.Short };
    private readonly ComboBox _kind = new() { Location = new Point(348, 8), Width = 110, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly ComboBox _state = new() { Location = new Point(464, 8), Width = 100, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox _name = new() { Location = new Point(614, 8), Width = 150 };
    private readonly TextBox _document = new() { Location = new Point(840, 8), Width = 100 };
    private readonly Label _totals = new()
    {
        Location = new Point(8, 512), Size = new Size(960, 18), Font = new Font("Microsoft Sans Serif", 9F, FontStyle.Bold),
        Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
    };
    private readonly DataGridView _grid = Grids.Create(
        new Point(8, 40), new Size(968, 466),
        ("Nome", 250), ("Tipo", 30), ("Emissão", 70), ("Duplicata", 90), ("Valor", 85), ("Vencimento", 70),
        ("Dias", 40), ("Mora/Multa", 70), ("Atualizado", 85), ("Quitação", 70), ("Vl. Quitado", 85));

    public TitleListForm(Services services)
    {
        _titles = services.Titles;
        _boletos = services.Boletos;
        _bank = services.Bank;
        _permissions = services.Permissions.For("formFinanceiroContasPRCadastro");
        Text = "Gerenciador Financeiro";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(984, 568);

        _date.Items.AddRange(["Vencimento", "Emissão", "Quitação"]);
        _kind.Items.AddRange(["Pagar e receber", "A pagar", "A receber"]);
        _state.Items.AddRange(["Em aberto", "Quitados", "Todos"]);
        (_date.SelectedIndex, _kind.SelectedIndex, _state.SelectedIndex) = (0, 0, 0);
        var today = DateTime.Today;
        _from.Value = new DateTime(today.Year, today.Month, 1);
        _to.Value = _from.Value.AddMonths(1).AddDays(-1);

        Controls.AddRange(
        [
            _date, _from, Grids.Caption("até", 218, 11), _to, _kind, _state, Grids.Caption("Nome:", 574, 11), _name,
            Grids.Caption("Documento:", 772, 11), _document, _grid, _totals,
        ]);
        var search = Grids.Button("&Atualizar", 946, 6, Reload, 32);
        search.Text = "🔍";
        Controls.Add(search);
        AcceptButton = search;

        var x = 8;
        foreach (var (title, action) in new (string, Action)[]
        {
            ("&Novo", New), ("A&lterar / Quitar", Edit), ("E&xcluir", Delete), ("&Boleto", PrintBoleto), ("Re&gistrar BB", Register),
            ("&Imprimir lista", PrintList), ("Exportar &CSV", () => Grids.Export(this, _grid, "titulos")),
        })
        {
            var button = Grids.Button(title, x, 534, () => Guard(action), 105);
            button.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            Controls.Add(button);
            x += 109;
        }

        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                Guard(Edit);
            }
        };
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

    private static void Guard(Action action)
    {
        try
        {
            action();
        }
        catch (IssueException problem)
        {
            Messages.Info(problem.Message);
        }
    }

    private static void Require(bool allowed)
    {
        if (!allowed)
        {
            throw new IssueException("Acesso NEGADO!");
        }
    }

    private static decimal Number(string value) =>
        decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    private static DateOnly? Day(string value) =>
        DateOnly.TryParse(value, CultureInfo.InvariantCulture, out var day) ? day : null;

    private static string Show(DateOnly? day) => day?.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) ?? "";

    private static string Money(decimal value) => value.ToString("#,##0.00", Brazil);

    private void Reload()
    {
        var filter = new TitleFilter(
            (TitleDate)(_date.SelectedIndex switch { 1 => 1, 2 => 2, _ => 0 }),
            DateOnly.FromDateTime(_from.Value), DateOnly.FromDateTime(_to.Value),
            _kind.SelectedIndex switch { 1 => "P", 2 => "R", _ => "" },
            _state.SelectedIndex switch { 0 => false, 1 => true, _ => null },
            _name.Text, _document.Text);
        var found = _titles.Search(filter, Limit);
        var today = DateOnly.FromDateTime(DateTime.Today);
        decimal payable = 0, receivable = 0;
        _grid.Rows.Clear();
        foreach (var title in found)
        {
            var value = Number(title["VlDuplicata"]);
            var due = Day(title["Vencimento"]);
            var paid = Day(title["DataQuitacao"]);
            var late = due is { } date
                ? TitleRules.Late(value, date, paid ?? today, title["Multa"], title["Juros"], Number(title["Acrescimo"]),
                    Number(title["Abatimento"]), Number(title["Deducoes"]))
                : new LateAmounts(0, 0, 0, 0, value);
            var pays = title["ContaPR"] == "P";
            if (pays)
            {
                payable += value;
            }
            else
            {
                receivable += value;
            }

            var index = _grid.Rows.Add(
                title["Nome"], pays ? "P" : "R", Show(Day(title["Emissao"])), title["NumDuplicata"], Money(value),
                Show(due), late.Days, Money(late.Adjustment), Money(late.Total), Show(paid),
                paid is null ? "" : Money(Number(title["VlCobrado"])));
            _grid.Rows[index].Tag = title;
            _grid.Rows[index].DefaultCellStyle.ForeColor = pays ? Color.Red : Color.Blue;
        }

        _totals.Text =
            $"{found.Count} título(s){(found.Count == Limit ? " (limite)" : "")}    " +
            $"A pagar (D): R$ {Money(payable)}    A receber (C): R$ {Money(receivable)}";
    }

    private void New()
    {
        Require(_permissions.Create);
        var today = DateOnly.FromDateTime(DateTime.Today);
        Open(new TitleData { Issued = today, Due = today, PartyTable = "CLIENTES" });
    }

    private void Edit()
    {
        Require(_permissions.Edit);
        if (_grid.CurrentRow?.Tag is not NfeRow chosen ||
            !int.TryParse(chosen["Id"], out var id) || _titles.Find(id) is not { } row)
        {
            Messages.Info("Selecione um título.");
            return;
        }

        int Whole(string column) => int.TryParse(row[column], out var number) ? number : 0;
        Open(new TitleData
        {
            Id = id,
            Payable = row["ContaPR"] == "P",
            Issued = Day(row["Emissao"]) ?? DateOnly.FromDateTime(DateTime.Today),
            Due = Day(row["Vencimento"]) ?? DateOnly.FromDateTime(DateTime.Today),
            InvoiceNumber = row["NumFatura"],
            InvoiceValue = Number(row["VlFatura"]),
            Number = row["NumDuplicata"],
            Value = Number(row["VlDuplicata"]),
            PartyTable = row["Tabela"],
            PartyId = Whole("idSacado"),
            PartyName = row["Nome"],
            PartyTaxId = row["CNPJ"],
            AccountId = Whole("Conta"),
            CostCentreId = Whole("CentroCusto"),
            DocumentTypeId = Whole("TpDocumento"),
            ChartId = Whole("PlanoContas"),
            ChartCode = row["planoContasCodigo"],
            DigitableLine = row["LinhaDigitavel"],
            BankNumber = row["NossoNumero"],
            Fine = row["Multa"],
            Interest = row["Juros"],
            ProtestDays = Whole("DiasProtesto"),
            BankId = Whole("IdBanco"),
            Addition = Number(row["Acrescimo"]),
            Rebate = Number(row["Abatimento"]),
            Deduction = Number(row["Deducoes"]),
            LateCharges = Number(row["MultaMora"]),
            Charged = Number(row["VlCobrado"]),
            Notes = row["Obs"],
            SettledOn = Day(row["DataQuitacao"]),
            SettlementAccountId = Whole("IdContaQuitacao"),
        });
    }

    private void Open(TitleData title)
    {
        using var dialog = new TitleForm(_titles, title);
        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            Reload();
        }
    }

    private void Delete()
    {
        Require(_permissions.Delete);
        if (_grid.CurrentRow?.Tag is not NfeRow title || !int.TryParse(title["Id"], out var id))
        {
            Messages.Info("Selecione um título.");
            return;
        }

        if (Messages.Confirm($"Excluir o título {title["NumDuplicata"]} de {title["Nome"]}?"))
        {
            _titles.Delete(id);
            Reload();
        }
    }

    private int Selected() =>
        _grid.CurrentRow?.Tag is NfeRow title && int.TryParse(title["Id"], out var id)
            ? id
            : throw new IssueException("Selecione um título.");

    // As VB6, printing a slip records its codes on the title.
    private void PrintBoleto()
    {
        Require(_permissions.Print);
        var data = _boletos.Load(Selected());
        var today = DateOnly.FromDateTime(DateTime.Today);
        if (data.Due < today && Messages.Confirm("Deseja imprimir o boleto com os valores atualizados?"))
        {
            // The updated copy is not stored: the title keeps its original due date and codes.
            var late = TitleRules.Late(data.Value, data.Due, today, data.Fine, data.Interest, 0, 0, 0);
            var charges = late.Fine + late.Interest;
            var updated = data with
            {
                Due = today,
                LateCharges = charges,
                Charged = data.Value + charges + data.Addition - data.Rebate - data.Deduction,
                Note3 = $"Vencimento / Valor original: {data.Due:dd/MM/yyyy} / {Money(data.Value)}",
            };
            BoletoPrinter.Preview(this, updated, BoletoRules.Codes(updated));
            return;
        }

        var codes = BoletoRules.Codes(data);
        _boletos.SaveCodes(data.TitleId, codes);
        BoletoPrinter.Preview(this, data, codes);
    }

    private void Register()
    {
        Require(_permissions.Edit);
        var data = _boletos.Load(Selected());
        if (data.BankCode != "001")
        {
            throw new IssueException("Fatura não pode ser registrada! Somente faturas do Banco do Brasil.");
        }

        if (_bank is null)
        {
            throw new IssueException(
                "Registro no Banco do Brasil não configurado.\nPreencha as chaves BB_ no arquivo A1.cfg.");
        }

        var target = _bank.Endpoint.Host.Contains(".hm.") ? "HOMOLOGAÇÃO (teste)" : "PRODUÇÃO";
        if (!Messages.Confirm($"Confirma registrar o boleto {data.Number} no Banco do Brasil?\nAmbiente: {target}"))
        {
            return;
        }

        var codes = BoletoRules.Codes(data);
        _boletos.SaveCodes(data.TitleId, codes);
        var json = BoletoRules.RegistrationJson(data, codes);
        using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(60) };
        var client = new BancoDoBrasilClient(http, _bank);
        Cursor.Current = Cursors.WaitCursor;
        try
        {
            Task.Run(() => client.RegisterAsync(json)).GetAwaiter().GetResult();
        }
        catch (Exception e) when (e is HttpRequestException or TaskCanceledException)
        {
            throw new IssueException(
                $"Sem resposta do banco: {e.Message}\nConfira no banco se o boleto foi registrado antes de repetir.");
        }
        finally
        {
            Cursor.Current = Cursors.Default;
        }

        _boletos.MarkRegistered(data.TitleId);
        Messages.Info($"Boleto {data.Number} registrado no Banco do Brasil.");
        Reload();
    }

    private void PrintList()
    {
        Require(_permissions.Print);
        Grids.Print(
            this, _grid, $"Listagem de Títulos - {_date.Text} de {_from.Value:dd/MM/yyyy} a {_to.Value:dd/MM/yyyy}",
            _totals.Text);
    }
}
