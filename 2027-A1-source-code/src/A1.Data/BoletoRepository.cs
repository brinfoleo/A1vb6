using System.Globalization;
using A1.Core.Common;
using A1.Core.Finance;
using A1.Core.Invoicing;

namespace A1.Data;

public sealed class BoletoRepository(Database database, Session session) : IBoletoRepository
{
    public BoletoData Load(int titleId)
    {
        var title = One("SELECT * FROM financeirocontasprcadastro WHERE Id_Empresa = @company AND Id = @id", titleId)
            ?? throw new IssueException("Erro ao localizar o boleto.");
        var account = One(
            "SELECT * FROM financeiroconta WHERE Id_Empresa = @company AND Id = @id", Integer(title["Conta"]))
            ?? throw new IssueException("O título não tem conta bancária.");
        var bankId = Integer(title["IdBanco"]) is > 0 and var chosen ? chosen : Integer(account["Banco"]);
        var bank = One("SELECT * FROM financeirobancocadastro WHERE Id_Empresa = @company AND Id = @id", bankId)
            ?? throw new IssueException("O título não tem banco.");
        var company = database.Query(
            "SELECT * FROM empresas WHERE Id = @company", NfeRepository.ReadRow, ("@company", session.CompanyId))
            .First();
        var client = title["Tabela"].Equals("clientes", StringComparison.OrdinalIgnoreCase)
            ? One("SELECT * FROM clientes WHERE Id_Empresa = @company AND Id = @id", Integer(title["idSacado"]))
            : null;
        var payer = client is null
            ? new BoletoPayer(title["Nome"], title["CNPJ"], "", "", "", "", "", "")
            : new BoletoPayer(
                client["xNome"], client["Doc"], $"{client["xLgr"]} {client["Nro"]}".Trim(), client["xBairro"],
                client["xMun"], client["UF"], client["CEP"], client["Fone"]);
        var due = Day(title["Vencimento"]) ?? throw new IssueException("Título sem vencimento.");

        return new BoletoData(
            titleId, bank["Numero"].Trim(), bank["Nome"],
            new BoletoAccount(
                account["Agencia"], account["AgenciaDV"], account["Conta"], account["ContaDV"], account["Carteira"],
                account["Variacao"], account["Convenio"], account["Tipo"]),
            company["Nome"], company["CNPJ"], Day(title["Emissao"]) ?? due, due, Money(title["VlDuplicata"]),
            Money(title["VlCobrado"]), Money(title["Abatimento"]), Money(title["Deducoes"]),
            Money(title["MultaMora"]), Money(title["Acrescimo"]), title["NumDuplicata"], title["NumFatura"],
            title["Multa"], title["Juros"], Integer(title["DiasProtesto"]), title["ObsBol1"], title["ObsBol2"],
            title["ObsBol3"], payer);
    }

    public void SaveCodes(int titleId, BoletoCodes codes) => database.Execute(
        "UPDATE financeirocontasprcadastro SET NossoNumero = @number, LinhaDigitavel = @line, CodigoBarras = @bars " +
        "WHERE Id_Empresa = @company AND Id = @id",
        ("@company", session.CompanyId), ("@id", titleId), ("@number", codes.BankNumber),
        ("@line", codes.DigitableLine), ("@bars", codes.Barcode));

    // VB6 marks a slip registered at the bank with "R" in FixoVariavel.
    public void MarkRegistered(int titleId) => database.Execute(
        "UPDATE financeirocontasprcadastro SET FixoVariavel = 'R' WHERE Id_Empresa = @company AND Id = @id",
        ("@company", session.CompanyId), ("@id", titleId));

    private NfeRow? One(string sql, int id) => database.Query(
        sql, NfeRepository.ReadRow, ("@company", session.CompanyId), ("@id", id)).FirstOrDefault();

    private static int Integer(string value) => int.TryParse(value, out var number) ? number : 0;

    private static decimal Money(string value) => decimal.TryParse(
        value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
        ? Math.Round(number, 2, MidpointRounding.AwayFromZero) : 0;

    private static DateOnly? Day(string value) =>
        DateOnly.TryParse(value, CultureInfo.InvariantCulture, out var day) ? day : null;
}
