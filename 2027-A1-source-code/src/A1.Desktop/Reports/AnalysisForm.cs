using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Reports;
using A1.Desktop.Common;

namespace A1.Desktop.Reports;

/// <summary>The VB6 analysis screens: pick a report, set its filters and see it on screen.</summary>
internal sealed class AnalysisForm : Form
{
    private static readonly string[] InvoicingTitles =
    [
        "Resumo DIARIO de VENDAS", "Resumo MENSAL de VENDAS", "Listagem analítica de VENDAS no periodo",
        "Resumo DIARIO de COMPRAS", "Resumo MENSAL de COMPRAS", "Listagem de COMPRAS no periodo",
        "Analise de COMPRAS por grupo e sub-grupo no periodo", "Listagem sintética de VENDAS por vendedor no periodo",
        "Listagem de VENDAS por cliente no periodo", "Entrada e Saida por grupo e sub-grupo no periodo",
        "Listagem de VENDAS por vendedor acumulado mensal", "Analise de rentabilidade das VENDAS",
        "Entrada e Saida por grupo",
    ];

    private static readonly string[] StockTitles =
    [
        "Listagem de Saldo", "Listagem de Saldo, custo e preço de tabela", "Listagem de saldo negativo",
        "Balanço de estoque pelo custo do produto", "Listagem de Saldo por Grupo e/ou Subgrupo",
        "Analise de saldo no periodo",
    ];

    private readonly Services _services;
    private readonly Permissions _permissions;
    private readonly List<RadioButton> _options = [];
    private readonly DateTimePicker _from = new() { Format = DateTimePickerFormat.Short, Width = 100 };
    private readonly DateTimePicker _to = new() { Format = DateTimePickerFormat.Short, Width = 100 };
    private readonly ComboBox _seller;
    private readonly ComboBox _group;
    private readonly ComboBox _subgroup;
    private readonly ComboBox _order;
    private readonly RadioButton _summarised = new() { Text = "Sintético", AutoSize = true, Checked = true };
    private readonly RadioButton _detailed = new() { Text = "Analítico", AutoSize = true };
    private readonly GroupBox _detail = new() { Text = "Analise", Size = new Size(200, 44) };
    private readonly bool _stock;

    private AnalysisForm(Services services, bool stock, string permission, string title, string[] options)
    {
        _services = services;
        _stock = stock;
        _permissions = services.Permissions.For(permission);
        Text = title;
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        ClientSize = new Size(620, 40 + Math.Max(options.Length * 24, 200) + 50);

        var list = new GroupBox { Text = "Relatório", Bounds = new Rectangle(8, 6, 330, options.Length * 24 + 24) };
        for (var i = 0; i < options.Length; i++)
        {
            var option = new RadioButton { Text = options[i], Location = new Point(10, 18 + i * 24), AutoSize = true };
            option.CheckedChanged += (_, _) => EnableFilters();
            _options.Add(option);
            list.Controls.Add(option);
        }

        _seller = Grids.Combo(new Point(440, 66), 172);
        _group = Grids.Combo(new Point(440, 96), 172);
        _subgroup = Grids.Combo(new Point(440, 126), 172);
        _order = Grids.Combo(new Point(440, 156), 172);
        _from.Location = new Point(440, 10);
        _to.Location = new Point(440, 38);
        Controls.AddRange([list, Grids.Caption("Inicio:", 350, 13), _from, Grids.Caption("Final:", 350, 41), _to]);
        if (stock)
        {
            Fill(_group, services.Analyses.Groups());
            Fill(_subgroup, services.Analyses.Subgroups());
            _order.Items.AddRange(["", "ID", "Referencia", "Descrição"]);
            _summarised.Location = new Point(10, 18);
            _detailed.Location = new Point(110, 18);
            _detail.Location = new Point(412, 186);
            _detail.Controls.AddRange([_summarised, _detailed]);
            Controls.AddRange(
            [
                Grids.Caption("Grupo:", 350, 99), _group, Grids.Caption("Subgrupo:", 350, 129), _subgroup,
                Grids.Caption("Ordenar por:", 350, 159), _order, _detail,
            ]);
        }
        else
        {
            Fill(_seller, services.SalesDesk.Sellers());
            Controls.AddRange([Grids.Caption("Funcionario:", 350, 69), _seller]);
        }

        var run = Grids.Button("&Gerar Relatório", 8, ClientSize.Height - 36, Run, 130);
        AcceptButton = run;
        Controls.Add(run);
        _options[0].Checked = true;
        EnableFilters();
        Shown += (_, _) =>
        {
            if (!_permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
            }
        };
    }

    public static AnalysisForm Invoicing(Services services) =>
        new(services, false, "formFaturamentoAnalise", "Faturamento - Analise", InvoicingTitles);

    public static AnalysisForm Stock(Services services) =>
        new(services, true, "formEstoqueAnalise", "Estoque - Analise", StockTitles);

    private int Chosen => Math.Max(0, _options.FindIndex(o => o.Checked));

    // The first item is empty: no filter.
    private static void Fill(ComboBox combo, IReadOnlyList<LookupItem> items)
    {
        combo.Items.Add(new LookupItem(0, ""));
        combo.Items.AddRange([.. items]);
    }

    private void EnableFilters()
    {
        if (_order is null)
        {
            return;
        }

        if (_stock)
        {
            var kind = (StockAnalysis)Chosen;
            _from.Enabled = _to.Enabled = _detail.Enabled = kind == StockAnalysis.Period;
            _group.Enabled = _subgroup.Enabled = kind is StockAnalysis.ByGroup or StockAnalysis.Period;
            _order.Enabled = kind != StockAnalysis.StockTake;
        }
        else
        {
            _seller.Enabled = (InvoicingAnalysis)Chosen is InvoicingAnalysis.SalesList or InvoicingAnalysis.SalesBySeller
                or InvoicingAnalysis.SellerByMonth;
        }
    }

    private void Run()
    {
        try
        {
            var (from, to) = (DateOnly.FromDateTime(_from.Value), DateOnly.FromDateTime(_to.Value));
            var title = _options[Chosen].Text;
            Report report;
            UseWaitCursor = true;
            if (_stock)
            {
                var kind = (StockAnalysis)Chosen;
                if (kind == StockAnalysis.ByGroup && Grids.Id(_group) == 0 && Grids.Id(_subgroup) == 0)
                {
                    Messages.Info("Favor selecionar um Grupo / Subgrupo!");
                    return;
                }

                var order = _order.Text switch { "ID" => "Id", "Descrição" => "Descricao", var other => other };
                report = _services.Analyses.Stock(kind, new StockFilter(
                    Grids.Id(_group), Grids.Id(_subgroup), order, from, to, _summarised.Checked));
                if (kind == StockAnalysis.Period)
                {
                    title += $" - {from:dd/MM/yyyy} a {to:dd/MM/yyyy}";
                }
            }
            else
            {
                var kind = (InvoicingAnalysis)Chosen;
                var seller = _seller.Enabled ? Grids.Id(_seller) : 0;
                if (kind == InvoicingAnalysis.SellerByMonth && seller == 0)
                {
                    Messages.Info("Selecione um funcionario!");
                    return;
                }

                report = _services.Analyses.Invoicing(kind, from, to, seller);
                title += $" - {from:dd/MM/yyyy} a {to:dd/MM/yyyy}";
                if (kind == InvoicingAnalysis.SellerByMonth)
                {
                    title += $" - {_seller.Text}";
                }
            }

            if (report.Rows.Count == 0)
            {
                Messages.Info("Nenhum registro encontrado.");
                return;
            }

            using var result = new ReportForm(title, _permissions, false, false, (_, _, _) => report, loadAtOnce: true);
            result.StartPosition = FormStartPosition.CenterParent;
            result.ShowDialog(this);
        }
        catch (Exception problem)
        {
            Messages.Error(problem.Message);
        }
        finally
        {
            UseWaitCursor = false;
        }
    }
}
