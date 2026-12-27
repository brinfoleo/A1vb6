using System.Globalization;
using A1.Core.Finance;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>The filter of the financial manager, laid out as the VB6 formFinanceiroContasPRFiltro.</summary>
internal sealed partial class TitleFilterForm : Form
{
    private const string AllNames = "(Todos)";
    private readonly ITitleRepository _titles;
    private readonly List<int> _types = [];
    private readonly List<int> _centres = [];
    private readonly List<string> _codes = [];

    public TitleFilterForm(ITitleRepository titles)
    {
        _titles = titles;
        Font = new Font("Microsoft Sans Serif", 8.25F);
        InitializeComponent();
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;

        foreach (var (combo, choices) in new[]
        {
            (cboTipoConta, new[] { "(TODAS)", "A PAGAR", "A RECEBER" }),
            (cboTipoContaCriterio, ["(TODAS)", "EM ABERTO", "QUITADAS"]),
            (cboContaFV, ["(TODAS)", "FIXAS", "VARIAVEIS"]),
        })
        {
            combo.Items.AddRange(choices);
            combo.SelectedIndex = 0;
        }

        var lists = titles.Lists();
        foreach (var type in lists.DocumentTypes)
        {
            _types.Add(type.Id);
            lstTipoDocumento.Items.Add(type.Text);
        }

        foreach (var centre in lists.CostCentres)
        {
            _centres.Add(centre.Id);
            lstCentroCustos.Items.Add(centre.Text);
        }

        foreach (var account in lists.Chart)
        {
            var open = account.Text.LastIndexOf('(');
            var code = open >= 0 ? account.Text[(open + 1)..].TrimEnd(')') : "";
            _codes.Add(code);
            lstPlanoContas.Items.Add($"{code} - {(open >= 0 ? account.Text[..open].TrimEnd() : account.Text)}");
        }

        foreach (var list in new[] { lstTipoDocumento, lstCentroCustos, lstPlanoContas, lstNomes })
        {
            list.CheckOnClick = true;
        }

        Option1_0.Checked = true;
        ListNames();
        txtNome.TextChanged += (_, _) => ListNames();
        Option1_0.CheckedChanged += (_, _) => ListNames();
        // The first line ticks or clears all the others.
        lstNomes.ItemCheck += (_, e) =>
        {
            if (e.Index == 0)
            {
                for (var i = 1; i < lstNomes.Items.Count; i++)
                {
                    lstNomes.SetItemChecked(i, e.NewValue == CheckState.Checked);
                }
            }
        };
        btoAplicar.Click += (_, _) => Apply();
        btoCancelar.DialogResult = DialogResult.Cancel;
        CancelButton = btoCancelar;
    }

    /// <summary>The chosen filter, once applied.</summary>
    public TitleFilter? Filter { get; private set; }

    private void ListNames()
    {
        lstNomes.Items.Clear();
        var names = _titles.Names(txtNome.Text, Option1_1.Checked);
        if (names.Count > 0)
        {
            lstNomes.Items.Add(AllNames);
            lstNomes.Items.AddRange([.. names]);
        }
    }

    private static decimal? Value(TextBox box) =>
        decimal.TryParse(box.Text, NumberStyles.Number, CultureInfo.GetCultureInfo("pt-BR"), out var value)
            ? value : null;

    private static List<T> Ticked<T>(CheckedListBox list, List<T> values) =>
        [.. list.CheckedIndices.Cast<int>().Select(i => values[i])];

    private void Apply()
    {
        var dated = optPerido_0.Checked || optPerido_1.Checked || optPerido_2.Checked;
        var (from, to) = (Value(txtvDuplDE), Value(txtvDuplATE));
        Filter = new TitleFilter(
            optPerido_0.Checked ? TitleDate.Issue : optPerido_2.Checked ? TitleDate.Settlement : TitleDate.Due,
            dated ? DateOnly.FromDateTime(dtpDtInicio.Value) : null,
            dated ? DateOnly.FromDateTime(dtpDtFinal.Value) : null,
            cboTipoConta.SelectedIndex switch { 1 => "P", 2 => "R", _ => "" },
            cboTipoContaCriterio.SelectedIndex switch { 1 => false, 2 => true, _ => null },
            "", txtnDup.Text)
        {
            Fixed = cboContaFV.SelectedIndex switch { 1 => "F", 2 => "V", _ => "" },
            DocumentTypes = Ticked(lstTipoDocumento, _types),
            CostCentres = Ticked(lstCentroCustos, _centres),
            ChartCodes = Ticked(lstPlanoContas, _codes),
            Names = [.. lstNomes.CheckedItems.Cast<string>().Where(n => n != AllNames)],
            // As VB6, the range counts only when both ends are filled in.
            ValueFrom = from is null || to is null ? null : from,
            ValueTo = from is null || to is null ? null : to,
            BankNumber = txtNossoNumero.Text,
        };
        DialogResult = DialogResult.OK;
    }
}
