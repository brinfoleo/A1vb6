using System.Globalization;
using A1.Core.Common;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>The financial manager, laid out as the VB6 formFinanceiroContasPR.</summary>
internal sealed partial class TitleListForm : Form
{
    private const int ValueColumn = 6;
    private const int CalculationColumn = 8;
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    private readonly Services _services;
    private readonly Permissions _permissions;
    private readonly ToolStrip _toolbar = new() { GripStyle = ToolStripGripStyle.Hidden };
    private TitleFilter _filter;
    private decimal _payable;
    private decimal _receivable;

    public TitleListForm(Services services)
    {
        _services = services;
        _permissions = services.Permissions.For("formFinanceiroContasPRGerenciador");
        // As VB6 opens: what was issued today.
        var today = DateOnly.FromDateTime(DateTime.Today);
        _filter = new TitleFilter(TitleDate.Issue, today, today, "", null, "", "");
        Font = new Font("Microsoft Sans Serif", 8.25F);
        InitializeComponent();
        Text = "Financeiro - Contas a Pagar e Receber";
        WindowState = FormWindowState.Maximized;
        BuildToolbar();
        BuildGrid();
        txtObs.ReadOnly = txtSomaDuplicataC.ReadOnly = txtSomaDuplicataD.ReadOnly = true;
        txtObs.Multiline = true;
        Frame1.Paint += (_, e) => DrawChart(e.Graphics);
    }

    private void BuildToolbar()
    {
        Button("refresh", "Atualizar", Reload);
        Button("search", "Filtro", ChooseFilter);
        Button("edit", "Alterar Documento", Edit);
        var print = new ToolStripSplitButton("Imprimir Documento", Picture("print"))
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        };
        print.ButtonClick += (_, _) => Guard(PrintDocument);
        foreach (var (text, action) in new (string, Action)[]
        {
            ("Imprimir Documento", PrintDocument), ("Lista Simplificada", () => PrintList(0, 1, 5, 6, 7, 11)),
            ("Lista Completa", () => PrintList([.. Enumerable.Range(0, msfgContas.Columns.Count)])),
            ("Lista Plano de Contas", PrintByAccount),
        })
        {
            print.DropDownItems.Add(text, null, (_, _) => Guard(action));
        }

        _toolbar.Items.Add(print);
        _toolbar.Items.Add(new ToolStripSeparator());
        Button("bankregister", "Registrar Fatura", Register);
        _toolbar.Items.Add(new ToolStripSeparator());
        Button("listing", "Exportar CSV", () => Grids.Export(this, msfgContas, "titulos"));
        Controls.Add(_toolbar);
    }

    private static Bitmap Picture(string name)
    {
        using var stream = typeof(TitleListForm).Assembly.GetManifestResourceStream($"{name}.ico")!;
        using var icon = new Icon(stream, 16, 16);
        return icon.ToBitmap();
    }

    private void Button(string icon, string tooltip, Action action) =>
        _toolbar.Items.Add(new ToolStripButton(tooltip, Picture(icon), (_, _) => Guard(action))
        {
            DisplayStyle = ToolStripItemDisplayStyle.Image,
        });

    private void BuildGrid()
    {
        msfgContas.ReadOnly = true;
        msfgContas.AllowUserToAddRows = msfgContas.AllowUserToDeleteRows = msfgContas.AllowUserToResizeRows = false;
        msfgContas.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        msfgContas.MultiSelect = false;
        msfgContas.RowHeadersVisible = false;
        msfgContas.BackgroundColor = SystemColors.ControlDark;
        foreach (var (title, width, right) in new[]
        {
            ("ID", 45, false), ("Nome", 230, false), ("Tipo", 40, false), ("FV", 30, false), ("Emissao", 72, false),
            ("Duplicata", 90, true), ("Valor Duplicata", 95, true), ("Vencimento", 72, false), ("Calc para", 80, false),
            ("Dias Vencidos", 95, false), ("Multa / Mora", 80, true), ("Valor Atualizado", 95, true),
            ("Data Quitação", 95, false), ("Valor Quitado", 90, true), ("Observações", 200, false),
        })
        {
            var column = msfgContas.Columns[msfgContas.Columns.Add(title, title)];
            column.Width = width;
            column.HeaderCell.Style.WrapMode = DataGridViewTriState.False;
            column.DefaultCellStyle.Alignment =
                right ? DataGridViewContentAlignment.MiddleRight : DataGridViewContentAlignment.MiddleLeft;
        }

        // Dates and amounts are compared as such, not as the text shown.
        msfgContas.SortCompare += (_, e) =>
        {
            var first = msfgContas.Rows[e.RowIndex1].Cells[e.Column.Index].Tag as IComparable;
            var second = msfgContas.Rows[e.RowIndex2].Cells[e.Column.Index].Tag as IComparable;
            if (first is not null || second is not null)
            {
                e.SortResult = first is null ? -1 : first.CompareTo(second);
                e.Handled = true;
            }
        };
        msfgContas.SelectionChanged += (_, _) =>
            txtObs.Text = Selected?["Obs"] ?? "";
        msfgContas.CellClick += (_, e) => PlaceCalculationDate(e.ColumnIndex, e.RowIndex);
        msfgContas.Scroll += (_, _) => dtpCalc.Visible = false;
        msfgContas.Sorted += (_, _) => dtpCalc.Visible = false;
        msfgContas.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                Guard(Edit);
            }
        };
        dtpCalc.Visible = false;
        dtpCalc.ValueChanged += (_, _) =>
        {
            if (dtpCalc.Visible && msfgContas.CurrentRow is { Tag: NfeRow title } row)
            {
                Calculate(row, title, DateOnly.FromDateTime(dtpCalc.Value));
            }
        };
    }

    // VB6 Form_Resize: the grid takes what the boxes at the bottom leave.
    protected override void OnLayout(LayoutEventArgs levent)
    {
        base.OnLayout(levent);
        if (msfgContas is null || ClientSize.Width < 300 || ClientSize.Height < 300)
        {
            return;
        }

        var below = frmGrafico.Height + 8;
        var label = Label1.Top - frmGrafico.Top;
        frmContas.SetBounds(frmContas.Left, frmContas.Top, ClientSize.Width - 2 * frmContas.Left,
            ClientSize.Height - frmContas.Top - below);
        msfgContas.SetBounds(msfgContas.Left, msfgContas.Top, frmContas.Width - 2 * msfgContas.Left,
            frmContas.Height - msfgContas.Top - 6);
        frmGrafico.Top = frmtDuplicata.Top = frmContas.Bottom + 4;
        Label1.Top = frmGrafico.Top + label;
        txtObs.SetBounds(txtObs.Left, frmGrafico.Top + 5, ClientSize.Width - txtObs.Left - frmContas.Left,
            frmGrafico.Height - 8);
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

        Guard(Reload);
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

    private NfeRow? Selected => msfgContas.CurrentRow?.Tag as NfeRow;

    private int SelectedId() =>
        Selected is { } title && int.TryParse(title["Id"], out var id)
            ? id
            : throw new IssueException("Selecione um título.");

    private void ChooseFilter()
    {
        using var dialog = new TitleFilterForm(_services.Titles);
        if (dialog.ShowDialog(this) == DialogResult.OK && dialog.Filter is { } chosen)
        {
            _filter = chosen;
            Reload();
        }
    }

    private void Reload()
    {
        // All of them, as VB6: the totals must cover everything the filter matches.
        var found = _services.Titles.Search(_filter, int.MaxValue);
        if (found.Count > 500 && !Messages.Confirm(
            "Esta consulta gerou mais de 500 registros. Deseja realmente visualizar?"))
        {
            return;
        }

        var types = _services.Rows.Rows("financeirotipodocumento")
            .ToDictionary(r => r["Id"], r => r.GetValueOrDefault("Sigla") ?? "");
        var today = DateOnly.FromDateTime(DateTime.Today);
        dtpCalc.Visible = false;
        msfgContas.Rows.Clear();
        (_payable, _receivable) = (0, 0);
        foreach (var title in found)
        {
            var value = Number(title["VlDuplicata"]);
            var pays = title["ContaPR"] == "P";
            if (pays)
            {
                _payable += value;
            }
            else
            {
                _receivable += value;
            }

            var (issued, due, paid) = (Day(title["Emissao"]), Day(title["Vencimento"]), Day(title["DataQuitacao"]));
            var registered = title["gerarCNAB240"] is not ("" or "0" or "False") ? "#" : "";
            var row = msfgContas.Rows[msfgContas.Rows.Add(
                title["Id"], title["Nome"], types.GetValueOrDefault(title["TpDocumento"], ""), title["FixoVariavel"],
                Show(issued), title["NumDuplicata"] + registered, Money(value) + (pays ? "D" : "C"), Show(due), "", "",
                "", "", Show(paid), paid is null ? "" : Money(Number(title["VlCobrado"])), title["Obs"])];
            row.Tag = title;
            row.DefaultCellStyle.ForeColor = pays ? Color.Red : Color.Blue;
            row.Cells[0].Tag = (int)Number(title["Id"]);
            row.Cells[4].Tag = issued;
            row.Cells[ValueColumn].Tag = value;
            row.Cells[7].Tag = due;
            row.Cells[12].Tag = paid;
            row.Cells[13].Tag = paid is null ? null : Number(title["VlCobrado"]);
            Calculate(row, title, paid ?? today);
        }

        txtSomaDuplicataC.Text = Money(_receivable);
        txtSomaDuplicataD.Text = Money(_payable);
        txtObs.Text = Selected?["Obs"] ?? "";
        Frame1.Invalidate();
    }

    private static void Calculate(DataGridViewRow row, NfeRow title, DateOnly on)
    {
        var value = Number(title["VlDuplicata"]);
        var late = Day(title["Vencimento"]) is { } due
            ? TitleRules.Late(value, due, on, title["Multa"], title["Juros"], Number(title["Acrescimo"]),
                Number(title["Abatimento"]), Number(title["Deducoes"]))
            : new LateAmounts(0, 0, 0, 0, value);
        row.Cells[CalculationColumn].Value = Show(on);
        row.Cells[CalculationColumn].Tag = on;
        row.Cells[9].Value = late.Days;
        row.Cells[9].Tag = late.Days;
        row.Cells[10].Value = Money(late.Adjustment);
        row.Cells[10].Tag = late.Adjustment;
        row.Cells[11].Value = Money(late.Total);
        row.Cells[11].Tag = late.Total;
    }

    // As VB6, an open title can be worked out for another day.
    private void PlaceCalculationDate(int column, int index)
    {
        dtpCalc.Visible = false;
        if (column != CalculationColumn || index < 0 || msfgContas.Rows[index] is not { Tag: NfeRow title } row ||
            title["DataQuitacao"] != "")
        {
            return;
        }

        var cell = msfgContas.GetCellDisplayRectangle(column, index, true);
        dtpCalc.Value = row.Cells[column].Tag is DateOnly day ? day.ToDateTime(TimeOnly.MinValue) : DateTime.Today;
        dtpCalc.SetBounds(msfgContas.Left + cell.Left, msfgContas.Top + cell.Top, cell.Width + 20, cell.Height);
        dtpCalc.Visible = true;
        dtpCalc.BringToFront();
    }

    private void DrawChart(Graphics graphics)
    {
        var area = Frame1.ClientRectangle;
        area.Inflate(-8, -8);
        var largest = Math.Max(_payable, _receivable);
        if (largest <= 0 || area.Height <= 0)
        {
            return;
        }

        var x = area.Left + area.Width / 6;
        foreach (var (amount, brush) in new[] { (_payable, Brushes.Red), (_receivable, Brushes.Blue) })
        {
            var height = (int)(area.Height * (amount / largest));
            graphics.FillRectangle(brush, x, area.Bottom - height, area.Width / 4, height);
            x += area.Width / 3 + 8;
        }
    }

    private void Edit()
    {
        Require(_permissions.Edit);
        var form = new TitleForm(_services, SelectedId()) { MdiParent = MdiParent };
        form.FormClosed += (_, _) =>
        {
            if (!IsDisposed)
            {
                Guard(Reload);
            }
        };
        form.Show();
    }

    private void PrintDocument()
    {
        Require(_permissions.Print);
        var id = SelectedId();
        var on = msfgContas.CurrentRow!.Cells[CalculationColumn].Tag is DateOnly day
            ? day : DateOnly.FromDateTime(DateTime.Today);
        TitleDocuments.Print(this, _services, id, on);
    }

    private string Totals() => $"Crédito nominal: R$ {Money(_receivable)}    Débito nominal: R$ {Money(_payable)}";

    private void PrintList(params int[] columns)
    {
        Require(_permissions.Print);
        Grids.Print(
            this,
            [.. columns.Select(c => (msfgContas.Columns[c].HeaderText, msfgContas.Columns[c].Width))],
            [.. msfgContas.Rows.Cast<DataGridViewRow>()
                .Select(r => columns.Select(c => Convert.ToString(r.Cells[c].Value) ?? "").ToArray())],
            "Listagem de Títulos", [Totals()]);
    }

    private void PrintByAccount()
    {
        Require(_permissions.Print);
        var lines = msfgContas.Rows.Cast<DataGridViewRow>()
            .Select(r => (NfeRow)r.Tag!)
            .GroupBy(t => t["PlanoContasCodigo"])
            .OrderBy(g => g.Key, StringComparer.Ordinal)
            .Select(g => new[]
            {
                g.Key == "" ? "(sem plano)" : g.Key,
                Money(g.Where(t => t["ContaPR"] != "P").Sum(t => Number(t["VlDuplicata"]))),
                Money(g.Where(t => t["ContaPR"] == "P").Sum(t => Number(t["VlDuplicata"]))),
            })
            .ToList();
        Grids.Print(
            this, [("Plano de Contas", 200), ("Crédito", 110), ("Débito", 110)], lines,
            "Listagem por Plano de Contas", [Totals()]);
    }

    private void Register()
    {
        Require(_permissions.Edit);
        var data = _services.Boletos.Load(SelectedId());
        if (data.BankCode != "001")
        {
            throw new IssueException("Fatura não pode ser registrada! Somente faturas do Banco do Brasil.");
        }

        if (_services.Bank is not { } bank)
        {
            throw new IssueException(
                "Registro no Banco do Brasil não configurado.\nPreencha as chaves BB_ no arquivo A1.cfg.");
        }

        var target = bank.Endpoint.Host.Contains(".hm.") ? "HOMOLOGAÇÃO (teste)" : "PRODUÇÃO";
        if (!Messages.Confirm($"Confirma registrar o boleto {data.Number} no Banco do Brasil?\nAmbiente: {target}"))
        {
            return;
        }

        var codes = BoletoRules.Codes(data);
        _services.Boletos.SaveCodes(data.TitleId, codes);
        var json = BoletoRules.RegistrationJson(data, codes);
        using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(60) };
        var client = new BancoDoBrasilClient(http, bank);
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

        _services.Boletos.MarkRegistered(data.TitleId);
        Messages.Info($"Boleto {data.Number} registrado no Banco do Brasil.");
        Reload();
    }
}
