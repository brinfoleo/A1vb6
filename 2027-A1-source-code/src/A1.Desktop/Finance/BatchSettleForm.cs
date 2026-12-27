using System.Globalization;
using A1.Core.Finance;
using A1.Core.Invoicing;
using A1.Desktop.Common;

namespace A1.Desktop.Finance;

/// <summary>Settles the open titles of a period at once (VB6 formFinanceiroBaixaAutomaticaTitulo).</summary>
internal sealed class BatchSettleForm : Form
{
    public BatchSettleForm(Services services)
    {
        var titles = services.Titles;
        var permissions = services.Permissions.For("formFinanceiroBaixaAutomaticaTitulo");
        var brazil = CultureInfo.GetCultureInfo("pt-BR");
        Text = "Baixa Automática de Títulos";
        Font = new Font("Microsoft Sans Serif", 8.25F);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(760, 500);

        var from = new DateTimePicker { Location = new Point(90, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var to = new DateTimePicker { Location = new Point(220, 8), Width = 100, Format = DateTimePickerFormat.Short };
        var kind = new ComboBox { Location = new Point(340, 8), Width = 120, DropDownStyle = ComboBoxStyle.DropDownList };
        kind.Items.AddRange(["A pagar", "A receber", "Ambos"]);
        kind.SelectedIndex = 1;
        var settledOn = new DateTimePicker { Location = new Point(90, 464), Width = 100, Format = DateTimePickerFormat.Short };
        var account = Grids.Combo(new Point(250, 464), 260);
        var list = new CheckedListBox
        {
            Location = new Point(8, 40), Size = new Size(744, 412), CheckOnClick = true, Font = new Font("Consolas", 9F),
            IntegralHeight = false,
        };
        var ids = new List<int>();

        void Forget()
        {
            list.Items.Clear();
            ids.Clear();
        }

        void Search()
        {
            Forget();
            var found = titles.Search(new TitleFilter(
                TitleDate.Due, DateOnly.FromDateTime(from.Value), DateOnly.FromDateTime(to.Value),
                kind.SelectedIndex switch { 0 => "P", 1 => "R", _ => "" }, false, "", ""), 2000);
            foreach (var title in found)
            {
                var due = DateOnly.TryParse(title["Vencimento"], CultureInfo.InvariantCulture, out var day) ? day : default;
                var value = decimal.TryParse(title["VlDuplicata"], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
                var name = title["Nome"].Length > 40 ? title["Nome"][..40] : title["Nome"];
                ids.Add(int.Parse(title["Id"], CultureInfo.InvariantCulture));
                list.Items.Add(
                    $"{title["ContaPR"]} {due:dd/MM/yyyy} {title["NumDuplicata"],-14} {name,-40} {value.ToString("#,##0.00", brazil),14}");
            }

            if (found.Count == 0)
            {
                Messages.Info("Nenhum título a ser baixado!");
            }
        }

        void Settle()
        {
            if (!permissions.Edit)
            {
                Messages.Error("Acesso NEGADO!");
                return;
            }

            var chosen = list.CheckedIndices.Cast<int>().Select(i => ids[i]).ToList();
            if (chosen.Count == 0 || Grids.Id(account) == 0)
            {
                Messages.Info("Marque os títulos e selecione uma conta.");
                return;
            }

            if (!Messages.Confirm(
                $"Baixar {chosen.Count} título(s) em {settledOn.Value:dd/MM/yyyy} na conta {account.Text}?"))
            {
                return;
            }

            try
            {
                var done = titles.Settle(chosen, DateOnly.FromDateTime(settledOn.Value), Grids.Id(account));
                Messages.Info($"{done} título(s) baixado(s).");
                Forget();
            }
            catch (IssueException problem)
            {
                Messages.Info(problem.Message);
            }
        }

        var search = Grids.Button("&Pesquisar", 472, 6, Search);
        var all = Grids.Button("Marcar &todos", 578, 6, () =>
        {
            for (var i = 0; i < list.Items.Count; i++)
            {
                list.SetItemChecked(i, true);
            }
        });
        Controls.AddRange(
        [
            Grids.Caption("Vencimento:", 8, 11), from, Grids.Caption("até", 196, 11), to, kind, search, all, list,
            Grids.Caption("Pagamento:", 8, 468), settledOn, Grids.Caption("Conta:", 205, 468), account,
            Grids.Button("&Baixar marcados", 520, 462, Settle, 130),
        ]);
        from.ValueChanged += (_, _) => Forget();
        to.ValueChanged += (_, _) => Forget();
        kind.SelectedIndexChanged += (_, _) => Forget();
        Shown += (_, _) =>
        {
            if (!permissions.View)
            {
                Messages.Error("Acesso NEGADO!");
                Close();
                return;
            }

            Grids.Fill(account, titles.Lists().Accounts);
        };
    }
}
