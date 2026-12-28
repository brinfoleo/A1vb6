using System.Globalization;
using System.Text;
using A1.Core.Common;
using A1.Core.Customers;
using A1.Core.Invoicing;
using A1.Desktop.Common;
using A1.Desktop.Stock;

namespace A1.Desktop.Invoicing;

/// <summary>Imports a supplier's NF-e XML (VB6 formFaturamentoNFeEntrada).</summary>
internal sealed class EntryForm : Form
{
    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    public EntryForm(Services services)
    {
        var entries = services.Entries;
        var permissions = services.Permissions.For("formFaturamentoNFeEntrada");
        Text = "Faturamento - Entrada de NF-e";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(984, 600);

        var tabs = new TabControl { Dock = DockStyle.Fill };
        var import = new TabPage("Importar XML") { UseVisualStyleBackColor = true };
        var stored = new TabPage("Notas gravadas") { UseVisualStyleBackColor = true };
        // Anchored grids need the pages at their real size before they are added.
        import.Size = stored.Size = new Size(976, 574);
        tabs.TabPages.AddRange([import, stored]);
        Controls.Add(tabs);

        EntryInvoice? invoice = null;
        var supplierId = 0;
        var title = new Label
        {
            Location = new Point(140, 8), Size = new Size(820, 34), Font = new Font("Microsoft Sans Serif", 9F, FontStyle.Bold),
        };
        var items = Grids.Create(
            new Point(8, 46), new Size(956, 270),
            ("Cód. fornecedor", 100), ("Descrição na nota", 250), ("Un.", 40), ("Qtd.", 70), ("Vl. unit.", 75),
            ("Total", 75), ("Produto (ID)", 75), ("Qtd. estoque", 80), ("Vl. estoque", 80), ("Produto", 220));
        items.ReadOnly = false;
        items.SelectionMode = DataGridViewSelectionMode.CellSelect;
        foreach (DataGridViewColumn column in items.Columns)
        {
            column.ReadOnly = column.Index is not (6 or 7 or 8);
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
        }

        var charges = new DataGridView
        {
            Location = new Point(8, 322), Size = new Size(956, 170), BackgroundColor = SystemColors.Window,
            RowHeadersVisible = true,
        };
        charges.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Duplicata", Width = 100 });
        charges.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Vencimento", Width = 90 });
        charges.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Valor", Width = 100 });
        foreach (var name in new[] { "Centro de custos", "Documento", "Plano de contas" })
        {
            charges.Columns.Add(new DataGridViewComboBoxColumn
            {
                HeaderText = name, Width = 200, ValueMember = nameof(LookupItem.Id), DisplayMember = nameof(LookupItem.Text),
                ValueType = typeof(int),
            });
        }

        var stock = new CheckBox { Text = "Movimentar estoque", Location = new Point(8, 500), AutoSize = true, Checked = true };
        var financial = new CheckBox { Text = "Gerar contas a pagar", Location = new Point(160, 500), AutoSize = true, Checked = true };
        var fiscal = new CheckBox { Text = "Movimentar fisco", Location = new Point(320, 500), AutoSize = true, Checked = true };
        var devolution = new CheckBox { Text = "NF de devolução", Location = new Point(460, 500), AutoSize = true };

        var list = Grids.Create(
            new Point(8, 8), new Size(956, 500),
            ("ID", 60), ("NF", 80), ("Emissão", 80), ("Fornecedor", 500), ("Total", 100));

        void Guard(Action action)
        {
            try
            {
                action();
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

        void Forget()
        {
            invoice = null;
            items.Rows.Clear();
            charges.Rows.Clear();
            title.Text = "";
        }

        void Describe(int row)
        {
            var id = int.TryParse(Convert.ToString(items.Rows[row].Cells[6].Value), out var number) ? number : 0;
            items.Rows[row].Cells[9].Value = id == 0 ? "(não identificado)"
                : services.Stock.Find(id) is { } found ? $"{found.Description} [{found.Unit}]" : "(não encontrado)";
        }

        void Open()
        {
            using var dialog = new OpenFileDialog { Filter = "XML da NF-e (*.xml)|*.xml" };
            if (dialog.ShowDialog(this) != DialogResult.OK)
            {
                return;
            }

            Forget();
            var parsed = EntryInvoice.Parse(File.ReadAllText(dialog.FileName, Encoding.UTF8));
            var company = new string([.. entries.CompanyTaxId().Where(char.IsAsciiDigit)]);
            if (parsed["dest_CNPJ"] != company && !Messages.Confirm(
                $"O CNPJ do destinatário ({parsed["dest_CNPJ"]}) difere do CNPJ da empresa ({company}). Continuar?"))
            {
                return;
            }

            invoice = parsed;
            supplierId = entries.SupplierId(parsed["emit_CNPJ"]);
            title.Text = $"NF {parsed["ide_nNF"]} de {parsed.Issued:dd/MM/yyyy} - {parsed["emit_xNome"]} " +
                $"({parsed["emit_CNPJ"]}) - Total R$ {parsed["total_vNF"]}" +
                (supplierId == 0 ? "\nFORNECEDOR NÃO CADASTRADO: cadastre-o e abra o XML novamente." : "");
            foreach (var item in parsed.Items)
            {
                var c = item.Columns;
                item.ProductId = entries.ProductFor(parsed["emit_CNPJ"], c["det_cProd"]);
                var row = items.Rows.Add(
                    c["det_cProd"], c["det_xProd"], c["det_uCom"], c["det_qCom"], c["det_vUnCom"], c["det_vProd"],
                    item.ProductId == 0 ? "" : item.ProductId.ToString(CultureInfo.InvariantCulture),
                    item.StockQuantity.ToString("0.####", Brazil), item.StockUnitValue.ToString("0.######", Brazil));
                Describe(row);
            }

            var defaults = entries.Defaults();
            var lists = services.Titles.Lists();
            var sources = new[] { entries.CostCentres(), lists.DocumentTypes, lists.Chart };
            for (var i = 0; i < sources.Length; i++)
            {
                var column = (DataGridViewComboBoxColumn)charges.Columns[3 + i];
                column.Items.Clear();
                column.Items.Add(new LookupItem(0, ""));
                foreach (var option in sources[i])
                {
                    column.Items.Add(option);
                }
            }

            int Known(IReadOnlyList<LookupItem> source, int id) => source.Any(o => o.Id == id) ? id : 0;
            foreach (var charge in parsed.Charges)
            {
                charges.Rows.Add(
                    charge.Number, charge.Due.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
                    charge.Value.ToString("0.00", Brazil), Known(sources[0], defaults.CostCentreId),
                    Known(sources[1], defaults.DocumentTypeId), Known(sources[2], defaults.ChartId));
            }
        }

        static decimal Number(object? value, string what) =>
            MoneyText.TryParse(Convert.ToString(value) ?? "", out var number) && number >= 0
                ? number
                : throw new IssueException($"{what} inválido: {value}");

        void Save()
        {
            if (!permissions.Create)
            {
                throw new IssueException("Acesso NEGADO!");
            }

            if (invoice is null)
            {
                throw new IssueException("Abra o XML de uma NF-e.");
            }

            items.EndEdit();
            charges.EndEdit();
            for (var i = 0; i < invoice.Items.Count; i++)
            {
                var item = invoice.Items[i];
                item.ProductId = int.TryParse(Convert.ToString(items.Rows[i].Cells[6].Value), out var id) ? id : 0;
                item.StockQuantity = Number(items.Rows[i].Cells[7].Value, "Quantidade");
                item.StockUnitValue = Number(items.Rows[i].Cells[8].Value, "Valor unitário");
            }

            invoice.Charges.Clear();
            foreach (var row in charges.Rows.Cast<DataGridViewRow>().Where(r => !r.IsNewRow))
            {
                if (!DateOnly.TryParseExact(Convert.ToString(row.Cells[1].Value), "dd/MM/yyyy", out var due))
                {
                    throw new IssueException("Vencimento inválido (use dd/mm/aaaa).");
                }

                invoice.Charges.Add(new EntryCharge(
                    Convert.ToString(row.Cells[0].Value) ?? "", due, Number(row.Cells[2].Value, "Valor"),
                    row.Cells[3].Value as int? ?? 0, row.Cells[4].Value as int? ?? 0, row.Cells[5].Value as int? ?? 0));
            }

            var id2 = entries.Save(
                invoice, supplierId,
                new EntryOptions(stock.Checked, financial.Checked, fiscal.Checked, devolution.Checked));
            Messages.Info($"Documento gravado com sucesso! Protocolo: {id2}");
            Forget();
        }

        void Reload()
        {
            list.Rows.Clear();
            foreach (var entry in entries.Latest(200))
            {
                var row = list.Rows.Add(entry.Id, entry.Number, entry.Issued, entry.Supplier, entry.Total);
                list.Rows[row].Tag = entry;
            }
        }

        void Delete()
        {
            if (!permissions.Delete)
            {
                throw new IssueException("Acesso NEGADO!");
            }

            if (list.CurrentRow?.Tag is EntrySummary entry && Messages.Confirm(
                $"EXCLUIR a NF {entry.Number} de {entry.Supplier}? O estoque é estornado e as duplicatas excluídas."))
            {
                entries.Delete(entry.Id);
                Reload();
            }
        }

        items.CellEndEdit += (_, e) =>
        {
            if (e.ColumnIndex == 6)
            {
                Describe(e.RowIndex);
            }
        };
        items.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex is not (6 or 9))
            {
                return;
            }

            items.EndEdit();
            using var picker = new StockManagerForm(services, picking: true);
            if (picker.ShowDialog(this) == DialogResult.OK && picker.Chosen is { } chosen)
            {
                items.Rows[e.RowIndex].Cells[6].Value = chosen.Id.ToString(CultureInfo.InvariantCulture);
                Describe(e.RowIndex);
            }
        };

        import.Controls.AddRange(
        [
            Grids.Button("&Abrir XML...", 8, 8, () => Guard(Open), 120), title, items, charges, stock, financial, fiscal,
            devolution, Grids.Button("&Gravar entrada", 844, 530, () => Guard(Save), 120),
        ]);
        stored.Controls.AddRange([list, Grids.Button("E&xcluir", 8, 530, () => Guard(Delete))]);
        tabs.SelectedIndexChanged += (_, _) =>
        {
            if (tabs.SelectedTab == stored)
            {
                Guard(Reload);
            }
        };
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
            }
        };
    }
}
