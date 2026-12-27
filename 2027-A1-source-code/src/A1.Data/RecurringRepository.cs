using System.Globalization;
using A1.Core.Common;
using A1.Core.Finance;

namespace A1.Data;

public sealed class RecurringRepository(Database database, Session session) : IRecurringRepository
{
    public int Generate(DateOnly month)
    {
        static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        var first = new DateOnly(month.Year, month.Month, 1);
        var last = first.AddMonths(1).AddDays(-1);
        var company = ("@company", (object?)session.CompanyId);

        return database.InTransaction("Generate recurring titles", transaction =>
        {
            var recurring = transaction.Query(
                "SELECT * FROM financeirocontasprfixa WHERE Id_Empresa = @company AND VencInicial <= @first " +
                "AND VencFinal >= @last",
                NfeRepository.ReadRow, company, ("@first", Iso(first)), ("@last", Iso(last)));
            var created = 0;
            foreach (var row in recurring.Where(r => RecurringRules.RunsIn(r["Meses"], month.Month)))
            {
                if (!int.TryParse(row["VencDia"], out var day))
                {
                    continue;
                }

                var due = Iso(RecurringRules.DueDate(day, row["AntSabDom"] is "1" or "True", first));
                // Any title of this month counts, even one already registered at the bank. A due date brought
                // forward from a weekend can fall in the month before, so that exact day counts as well.
                var exists = transaction.Query(
                    "SELECT Id FROM financeirocontasprcadastro WHERE Id_Empresa = @company AND IdFixa = @id " +
                    "AND (Vencimento BETWEEN @first AND @last OR Vencimento = @due) LIMIT 1",
                    NfeRepository.ReadRow, company, ("@id", row["Id"]), ("@first", Iso(first)), ("@last", Iso(last)),
                    ("@due", due));
                if (exists.Count > 0)
                {
                    continue;
                }

                object? Value(string column) => row.Raw(column);
                transaction.Execute(
                    "INSERT INTO financeirocontasprcadastro (DtHr, Id_Empresa, UsuID, Tabela, ContaPR, Emissao, " +
                    "NumFatura, VlFatura, idSacado, Nome, CNPJ, Conta, CentroCusto, TpDocumento, PlanoContas, " +
                    "Vencimento, NumDuplicata, VlDuplicata, VlCobrado, Multa, Juros, IdBanco, Acrescimo, " +
                    "Abatimento, Deducoes, MultaMora, DiasProtesto, Obs, FixoVariavel, IdFixa) VALUES " +
                    "(@now, @company, @user, @table, @kind, @due, @invoice, @value, @party, @name, @taxId, 0, " +
                    "@centre, @type, @chart, @due, @invoice, @value, @value, '0', '0', '0', '0', '0', '0', '0', 0, " +
                    "@notes, 'F', @id)",
                    company, ("@now", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture)),
                    ("@user", session.UserId), ("@table", Value("Tabela")), ("@kind", Value("ContaPR")), ("@due", due),
                    ("@invoice", Value("nFatura")), ("@value", Value("vFatura")),
                    ("@party", row["idSacado"] == "" ? "0" : row["idSacado"]), ("@name", Value("Nome")),
                    ("@taxId", Value("CNPJ")), ("@centre", row["CentroCusto"] == "" ? "0" : row["CentroCusto"]),
                    ("@type", Value("TpDocumento")), ("@chart", Value("PlanoContas")), ("@notes", Value("Obs")),
                    ("@id", row["Id"]));
                created++;
            }

            return created;
        });
    }
}
