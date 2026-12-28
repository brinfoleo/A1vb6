using A1.Core.Common;
using A1.Core.Finance;
using A1.Core.Stock;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>The statement of an account (VB6 formFinanceiroContaExtrato).</summary>
internal sealed class AccountStatementForm : Form
{
    public AccountStatementForm(Services services)
    {
        var titles = services.Titles;
        var permissions = services.Permissions.For("formFinanceiroContaExtrato");
        Text = "Financeiro - Extrato";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(900, 520);

        var account = Grids.Combo(new Point(60, 8), 260);
        var from = new DateTimePicker { Location = new Point(360, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(490, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var grouped = new CheckBox { Text = "Agrupar Movimento", Location = new Point(600, 10), AutoSize = true };
        var grid = Grids.Create(
            new Point(8, 40), new Size(884, 440),
            ("ID", 50), ("Data", 75), ("Documento", 110), ("Descrição", 320), ("Crédito", 100), ("Débito", 100),
            ("Saldo", 105));
        grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        foreach (var column in new[] { 4, 5, 6 })
        {
            grid.Columns[column].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        }

        var balance = new TextBox
        {
            Location = new Point(762, 488), Width = 130, ReadOnly = true, TextAlign = HorizontalAlignment.Right,
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
        };
        var balanceCaption = Grids.Caption("Saldo Atual:", 690, 491);
        balanceCaption.Anchor = balance.Anchor;

        static string Money(string stored) => stored == "" ? "" : MoneyText.Format(ProductRules.Number(stored));

        void Reload()
        {
            grid.Rows.Clear();
            var id = Grids.Id(account);
            balance.Text = MoneyText.Format(id == 0 ? 0 : titles.Balance(id));
            if (id == 0)
            {
                return;
            }

            // The document type table of VB6: its abbreviation beside the document, its name when grouped.
            var types = services.Rows.Rows("financeirotipodocumento");
            string Column(int type, string name) => types
                .FirstOrDefault(r => ProductRules.Number(r["Id"]) == type)?.GetValueOrDefault(name) ?? "";

            var entries = titles.Ledger(id, DateOnly.FromDateTime(from.Value), DateOnly.FromDateTime(to.Value));
            if (grouped.Checked)
            {
                entries = LedgerRules.Group(
                    entries, entries.Select(e => e.DocumentType).Distinct().ToDictionary(t => t, t => Column(t, "Descricao")));
            }

            foreach (var entry in entries)
            {
                var sigla = grouped.Checked ? "" : Column(entry.DocumentType, "Sigla");
                var row = grid.Rows.Add(
                    entry.Id.ToString("00000"), entry.Date,
                    sigla == "" ? entry.Document : $"{entry.Document} ({sigla})", entry.Description,
                    entry.Credit ? Money(entry.Value) : "", entry.Credit ? "" : Money(entry.Value), Money(entry.Balance));
                grid.Rows[row].DefaultCellStyle.ForeColor = entry.Credit ? Color.Blue : Color.Red;
            }
        }

        void Update()
        {
            if (Grids.Id(account) == 0)
            {
                Messages.Info("Selecione uma Conta!");
                return;
            }

            Reload();
            if (grid.Rows.Count == 0)
            {
                Messages.Info("Nenhum historico encontrado!");
            }
        }

        // VB6 adds up every account into one; here only the chosen account, and the result is shown first.
        void Recalculate()
        {
            var id = Grids.Id(account);
            if (!permissions.Edit)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            if (id == 0)
            {
                Messages.Info("Selecione uma Conta!");
                return;
            }

            if (!Messages.Confirm(
                $"Saldo gravado na conta: {MoneyText.Format(titles.Balance(id))}\n" +
                $"Soma de todos os lançamentos: {MoneyText.Format(titles.CalculatedBalance(id))}\n\n" +
                "Gravar o saldo calculado na conta e em cada lançamento?"))
            {
                return;
            }

            titles.RecalculateBalance(id);
            Reload();
            Messages.Info("Saldo recalculado com sucesso!");
        }

        var print = Grids.Button("&Imprimir", 8, 486, () => Grids.Print(this, grid, $"Extrato - {account.Text}"));
        var export = Grids.Button("Exportar &CSV", 114, 486, () => Grids.Export(this, grid, "extrato"));
        var recalculate = Grids.Button("&Recalcular Saldo", 220, 486, Recalculate, 120);
        print.Anchor = export.Anchor = recalculate.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
        Controls.AddRange(
        [
            Grids.Caption("Conta:", 8, 11), account, Grids.Caption("De:", 334, 11), from, Grids.Caption("até", 466, 11), to,
            grouped, Grids.Button("&Atualizar", 760, 6, Update), grid, print, export, recalculate, balanceCaption, balance,
        ]);
        account.SelectedIndexChanged += (_, _) => Reload();
        grouped.CheckedChanged += (_, _) => Reload();
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Grids.Fill(account, titles.Lists().Accounts);
            balance.Text = MoneyText.Format(0);
        };
    }
}
