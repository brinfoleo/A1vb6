using System.Globalization;
using A1.Core.Common;
using A1.Desktop.Common;

namespace A1.Desktop.Admin;

/// <summary>Tipo de Nota Fiscal and its CFOP table, migrated from the VB6 formFaturamentoTipoNotaFiscal.</summary>
internal sealed class InvoiceTypeForm : EditorForm
{
    private const string Lines = "faturamentotiponotafiscalcfop";

    public InvoiceTypeForm(Services services) : this(services, CfopGrid()) { }

    private InvoiceTypeForm(Services services, DataGridView grid) : base(services, new(
        "Faturamento - Tipo de Nota Fiscal", "faturamentotiponotafiscal", "formFaturamentoTipoNotaFiscal", Fields(services))
    {
        Describe = r => $"{r["Id"]} - {r["Descricao"]}",
        Validate = v => v["Descricao"].Trim() == "" || v["Serie"].Trim() == "" || v["Modelo"].Trim() == ""
            ? "Informe descrição, modelo e série." : null,
        Extra = Extra(services, grid),
    })
    {
    }

    private static DataGridView CfopGrid()
    {
        var grid = new DataGridView
        {
            RowHeadersVisible = true, BackgroundColor = SystemColors.Window, AllowUserToAddRows = true,
        };
        foreach (var (column, title, width) in new[]
        {
            ("Situacao", "Situação (0 dentro / 1 fora)", 150), ("CST", "CST", 60), ("CFOP", "CFOP", 70),
            ("ICMS", "Calcula ICMS (0/1)", 110), ("ICMSST", "Calcula ICMS-ST (0/1)", 130),
        })
        {
            grid.Columns[grid.Columns.Add(column, title)].Width = width;
        }

        return grid;
    }

    private static EditorExtra Extra(Services services, DataGridView grid)
    {
        var store = services.Rows;
        string Cell(DataGridViewRow row, string column) => Convert.ToString(row.Cells[column].Value)?.Trim() ?? "";
        IReadOnlyList<IReadOnlyDictionary<string, string>> Stored(int id) =>
            store.Rows(Lines, "Id", false, id, "idTipoNotaFiscal");

        void Delete(int id)
        {
            foreach (var line in Stored(id))
            {
                store.Delete(Lines, int.Parse(line["Id"], CultureInfo.InvariantCulture));
            }
        }

        return new EditorExtra(
            "CFOP", grid,
            Load: id =>
            {
                grid.Rows.Clear();
                foreach (var line in id == 0 ? [] : Stored(id))
                {
                    var index = grid.Rows.Add(
                        line["Situacao"], line["CST"], line["CFOP"], line["ICMS"], line["ICMSST"]);
                    grid.Rows[index].Tag = line;
                }
            },
            // Lines are updated in place, so an unchanged table is not rewritten.
            Save: id =>
            {
                grid.EndEdit();
                var kept = new HashSet<string>();
                foreach (var row in grid.Rows.Cast<DataGridViewRow>().Where(r => !r.IsNewRow && Cell(r, "CFOP") != ""))
                {
                    var stored = row.Tag as IReadOnlyDictionary<string, string>;
                    var values = new List<ColumnValue>();
                    foreach (var column in new[] { "Situacao", "CST", "CFOP", "ICMS", "ICMSST" })
                    {
                        if (stored is null || stored[column] != Cell(row, column))
                        {
                            values.Add(new ColumnValue(column, Cell(row, column)));
                        }
                    }

                    if (stored is null)
                    {
                        values.Add(new ColumnValue("idTipoNotaFiscal", id.ToString(CultureInfo.InvariantCulture)));
                    }
                    else
                    {
                        kept.Add(stored["Id"]);
                    }

                    if (values.Count > 0)
                    {
                        store.Save(Lines, stored is null ? 0 : int.Parse(stored["Id"], CultureInfo.InvariantCulture), values);
                    }
                }

                foreach (var line in Stored(id).Where(l => !kept.Contains(l["Id"])))
                {
                    var isNew = grid.Rows.Cast<DataGridViewRow>().Any(r => r.Tag is null && !r.IsNewRow &&
                        Cell(r, "CFOP") == line["CFOP"] && Cell(r, "CST") == line["CST"] && Cell(r, "Situacao") == line["Situacao"]);
                    if (!isNew)
                    {
                        store.Delete(Lines, int.Parse(line["Id"], CultureInfo.InvariantCulture));
                    }
                }
            },
            Delete: Delete);
    }

    private static List<EditorField> Fields(Services services)
    {
        static EditorField Check(string column, string label, string tab) => new(column, label, EditorKind.Check, tab);
        var cst = Lists.Fixed(
            ("01", "01"), ("02", "02"), ("04", "04"), ("06", "06"), ("07", "07"), ("08", "08"), ("49", "49"), ("99", "99"));
        const string Note = "Nota", Flow = "Movimentos", Print = "Impressão";
        return
        [
            new("Descricao", "Descrição", EditorKind.Text, Note),
            new("TipoNota", "Tipo", EditorKind.Choice, Note, Lists.Fixed(("0", "0 - Entrada"), ("1", "1 - Saída"))),
            new("Modelo", "Modelo", EditorKind.Text, Note), new("Serie", "Série", EditorKind.Text, Note),
            new("NumInicial", "Número inicial", EditorKind.Text, Note),
            new("NaturezaOperacao", "Natureza da operação", EditorKind.Text, Note),
            new("Finalidade", "Finalidade", EditorKind.Choice, Note, Lists.Fixed(
                ("1", "1 - NF-e Normal"), ("2", "2 - NF-e Complementar"), ("3", "3 - NF-e de Ajuste"), ("4", "4 - NF-e de Devolução"))),
            new("tpEmis", "Tipo de emissão", EditorKind.Text, Note),
            new("ModBC", "Modalidade BC ICMS", EditorKind.Choice, Note, Lists.Fixed(
                ("0", "0 - Margem de valor agregado"), ("1", "1 - Pauta"), ("2", "2 - Preço tabelado"), ("3", "3 - Valor da operação"))),
            new("ModBCST", "Modalidade BC ICMS-ST", EditorKind.Choice, Note, Lists.Fixed(
                ("0", "0 - Preço tabelado"), ("1", "1 - Lista negativa"), ("2", "2 - Lista positiva"), ("3", "3 - Lista neutra"),
                ("4", "4 - Margem de valor agregado"), ("5", "5 - Pauta"))),
            new("CSTPIS", "CST PIS", EditorKind.Choice, Note, cst), new("CSTCOFINS", "CST COFINS", EditorKind.Choice, Note, cst),
            new("Obs", "Observações da nota", EditorKind.Multiline, Note),
            Check("EnvioRF", "Enviar à Receita", Flow), Check("MovFisco", "Movimenta fisco", Flow),
            Check("MovEstoque", "Movimenta estoque", Flow), Check("MovContasPR", "Movimenta financeiro", Flow),
            Check("MovComissao", "Gera comissão", Flow), Check("ChaveAcessoRef", "Exige chave referenciada", Flow),
            new("Conta", "Conta", EditorKind.Choice, Flow, Lists.Table(services, "financeiroconta", Lists.Numbered("Conta"))),
            new("TpDocumento", "Tipo de documento", EditorKind.Choice, Flow,
                Lists.Table(services, "financeirotipodocumento", Lists.Numbered("Descricao"))),
            new("CentroCusto", "Centro de custos", EditorKind.Choice, Flow,
                Lists.Table(services, "financeirocentrocustos", Lists.Numbered("Descricao"))),
            new("PlanoContas", "Plano de contas", EditorKind.Choice, Flow, Lists.Chart(services)),
            Check("ImprCampoFatura", "Imprimir campo fatura", Print), Check("ImprFatura", "Imprimir fatura", Print),
            Check("ImprDataSaida", "Imprimir data de saída", Print), Check("ImprCampoObs", "Imprimir observações", Print),
            Check("ImpBCICMS", "BC ICMS", Print), Check("ImpvICMS", "Valor ICMS", Print),
            Check("ImpBCICMSST", "BC ICMS-ST", Print), Check("ImpvICMSST", "Valor ICMS-ST", Print),
            Check("ImpvTotalProduto", "Total dos produtos", Print), Check("ImpvFrete", "Frete", Print),
            Check("ImpvSeguro", "Seguro", Print), Check("ImpvDesconto", "Desconto", Print),
            Check("ImpvOutrasDesp", "Outras despesas", Print), Check("ImpvIPI", "IPI", Print),
            Check("ImpvTotalNota", "Total da nota", Print),
        ];
    }
}
