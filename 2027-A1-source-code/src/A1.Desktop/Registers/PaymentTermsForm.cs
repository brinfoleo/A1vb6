using A1.Core.Common;
using A1.Core.Registers;
using System.Globalization;

namespace A1.Desktop.Registers;

/// <summary>Payment terms and their instalments, migrated from the VB6 formFinanceiroCondicoesPagamento.</summary>
internal sealed partial class PaymentTermsForm : TableForm
{
    private static readonly ChildTableDefinition Instalments = new(
        "financeirocondicoespagamentoparcelas", "IDCondicoes", ["Parcela", "DiasCorridos", "Percentual"]);

    public PaymentTermsForm(Services services)
        : base(services, new("financeirocondicoespagamento", ["Descricao", "Parcelas"]))
    {
        InitializeComponent();
        Kind(txtParcelas, FieldKind.Digits);
        Kind(txtDC, FieldKind.Digits);
        Kind(txtPercentual, FieldKind.Decimal);
        Configure(msfgCondicoes);
        foreach (var (title, width) in new[] { ("Parcela", 60), ("Dias Corridos", 100), ("Percentual", 90) })
        {
            msfgCondicoes.Columns[msfgCondicoes.Columns.Add(title, title)].Width = width;
        }

        txtParcelas.TextChanged += (_, _) =>
        {
            if (IsEditing)
            {
                SplitEvenly();
            }
        };
        msfgCondicoes.CellClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
            {
                lblParcela.Text = Cell(e.RowIndex, 0);
                txtDC.Text = Cell(e.RowIndex, 1);
                txtPercentual.Text = Cell(e.RowIndex, 2);
            }
        };
        btoAdicionar.Click += (_, _) => ApplyInstalment();
        Start();
    }

    protected override string LegacyName => "formFinanceiroCondicoesPagamento";

    private string Cell(int row, int column) => msfgCondicoes.Rows[row].Cells[column].Value?.ToString() ?? "";

    private void SplitEvenly()
    {
        msfgCondicoes.Rows.Clear();
        if (!int.TryParse(txtParcelas.Text, out var count) || count is <= 0 or > 999)
        {
            return;
        }

        var share = (100m / count).ToString("0.000", CultureInfo.InvariantCulture);
        for (var i = 1; i <= count; i++)
        {
            msfgCondicoes.Rows.Add(i.ToString("000"), "", share);
        }
    }

    private void ApplyInstalment()
    {
        var row = msfgCondicoes.CurrentRow;
        if (row is null || lblParcela.Text != row.Cells[0].Value?.ToString())
        {
            Messages.Info("Favor selecionar uma condição de pagamento!");
            return;
        }

        row.Cells[1].Value = txtDC.Text;
        row.Cells[2].Value = txtPercentual.Text;
    }

    protected override string? Validate(Row row)
    {
        if (row.Get("Descricao") == "")
        {
            return "Favor informar a DESCRIÇÃO das condições de pagamento";
        }

        var total = Enumerable.Range(0, msfgCondicoes.Rows.Count).Sum(i =>
            decimal.TryParse(Cell(i, 2), NumberStyles.Number, CultureInfo.InvariantCulture, out var share) ? share : 0);

        // Three equal shares add up to 99.999.
        return Math.Abs(total - 100) > 0.01m
            ? $"Somatório do percentual de pagamentos é de {total} não sendo igual a 100%. Favor verificar"
            : null;
    }

    protected override void SaveLines(int id) => Repository.SaveChildren(Instalments, id,
        Enumerable.Range(0, msfgCondicoes.Rows.Count).Select(i => new Row
        {
            ["Parcela"] = Cell(i, 0),
            ["DiasCorridos"] = Cell(i, 1),
            ["Percentual"] = Cell(i, 2),
        }));

    // VB6 leaves the lines behind; they are removed here with their record.
    protected override void DeleteRecord(int id)
    {
        Repository.SaveChildren(Instalments, id, []);
        base.DeleteRecord(id);
    }

    protected override void LoadLines(int id)
    {
        msfgCondicoes.Rows.Clear();
        lblParcela.Text = "";
        foreach (var line in Repository.Children(Instalments, id))
        {
            msfgCondicoes.Rows.Add(line.Get("Parcela"), line.Get("DiasCorridos"), line.Get("Percentual"));
        }
    }
}
