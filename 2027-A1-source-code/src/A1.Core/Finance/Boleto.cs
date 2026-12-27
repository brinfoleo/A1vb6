using System.Globalization;
using System.Text;
using System.Text.Json;
using A1.Core.Invoicing;

namespace A1.Core.Finance;

/// <summary>The codes of a bank slip.</summary>
public sealed record BoletoCodes(string BankNumber, string Barcode, string DigitableLine);

/// <summary>The bank account a slip is paid into (table financeiroconta).</summary>
public sealed record BoletoAccount(
    string Agency, string AgencyDigit, string Account, string AccountDigit, string Wallet, string Variation,
    string Agreement, string Type);

public sealed record BoletoPayer(
    string Name, string TaxId, string Street, string District, string City, string State, string PostCode,
    string Phone);

/// <summary>Everything a slip shows.</summary>
public sealed record BoletoData(
    int TitleId, string BankCode, string BankName, BoletoAccount Account, string CompanyName, string CompanyTaxId,
    DateOnly Issued, DateOnly Due, decimal Value, decimal Charged, decimal Rebate, decimal Deduction,
    decimal LateCharges, decimal Addition, string Number, string InvoiceNumber, string Fine, string Interest,
    int ProtestDays, string Note1, string Note2, string Note3, BoletoPayer Payer)
{
    /// <summary>The amount in the barcode: the charged amount, or the value when nothing is charged.</summary>
    public decimal Amount => Charged == 0 ? Value : Charged;
}

public interface IBoletoRepository
{
    BoletoData Load(int titleId);

    void SaveCodes(int titleId, BoletoCodes codes);

    void MarkRegistered(int titleId);
}

/// <summary>Bank slips of Banco do Brasil (001) and Bradesco (237).</summary>
public static class BoletoRules
{
    private static readonly DateOnly FactorBase = new(1997, 10, 7);

    public static BoletoCodes Codes(BoletoData data) => data.BankCode switch
    {
        "001" => BancoDoBrasil(data),
        "237" => Bradesco(data),
        _ => throw new IssueException($"Codificação para o banco {data.BankCode} não encontrada."),
    };

    /// <summary>Days since 07/10/1997; after 9999 the count starts again at 1000 (FEBRABAN, 2025).</summary>
    public static int DueFactor(DateOnly due)
    {
        var days = due.DayNumber - FactorBase.DayNumber;
        while (days > 9999)
        {
            days -= 9000;
        }

        return days;
    }

    private static BoletoCodes BancoDoBrasil(BoletoData data)
    {
        var agreement = Digits(data.Account.Agreement);
        if (agreement.Length != 7)
        {
            throw new IssueException("Somente convênio do Banco do Brasil com 7 dígitos é suportado.");
        }

        var number = "000" + agreement + data.TitleId.ToString("0000000000", CultureInfo.InvariantCulture);
        var free = "000" + number + Fixed(data.Account.Wallet, 2, "Carteira");
        return Assemble("001", number, free, data);
    }

    // FEBRABAN layout of Bradesco: agency, wallet, "nosso número" (11), account and a zero.
    private static BoletoCodes Bradesco(BoletoData data)
    {
        var wallet = Fixed(data.Account.Wallet, 2, "Carteira");
        var number = data.TitleId.ToString("00000000000", CultureInfo.InvariantCulture);
        var check = (Weighted(wallet + number, 7) % 11) switch { 0 => "0", 1 => "P", var rest => Text(11 - rest) };
        var free = Fixed(data.Account.Agency, 4, "Agência") + wallet + number +
            Fixed(data.Account.Account, 7, "Conta") + "0";
        return Assemble("237", number + check, free, data);
    }

    private static BoletoCodes Assemble(string bank, string bankNumber, string free, BoletoData data)
    {
        if (data.Amount <= 0 || data.Amount >= 100_000_000)
        {
            throw new IssueException("Valor inválido para boleto.");
        }

        var factor = DueFactor(data.Due).ToString("0000", CultureInfo.InvariantCulture);
        var value = ((long)Math.Round(data.Amount * 100, MidpointRounding.AwayFromZero))
            .ToString("0000000000", CultureInfo.InvariantCulture);
        var body = bank + "9" + factor + value + free;
        var remainder = 11 - (Weighted(body, 9) % 11);
        var digit = Text(remainder is 0 or 10 or 11 ? 1 : remainder);
        var barcode = body[..4] + digit + body[4..];

        var first = bank + "9" + free[..5];
        var second = free[5..15];
        var third = free[15..];
        var line = first + Mod10(first) + second + Mod10(second) + third + Mod10(third) + digit + factor + value;
        return new BoletoCodes(bankNumber, barcode, line);
    }

    /// <summary>The digitable line with the usual dots and spaces.</summary>
    public static string FormatLine(string line) => line.Length < 47
        ? line
        : $"{line[..5]}.{line[5..10]} {line[10..15]}.{line[15..21]} {line[21..26]}.{line[26..32]} {line[32]} {line[33..]}";

    /// <summary>The bank code with its check digit, as printed at the top of a slip.</summary>
    public static string BankHeading(string bankCode) => bankCode switch
    {
        "001" => "001-9",
        "237" => "237-2",
        _ => bankCode,
    };

    /// <summary>
    /// The bar widths (1 narrow, 3 wide) of an Interleaved 2 of 5 code, starting with a bar and alternating
    /// with spaces.
    /// </summary>
    public static IReadOnlyList<int> Bars(string digits)
    {
        string[] patterns = ["00110", "10001", "01001", "11000", "00101", "10100", "01100", "00011", "10010", "01010"];
        var widths = new List<int> { 1, 1, 1, 1 };
        for (var i = 0; i + 1 < digits.Length; i += 2)
        {
            var bars = patterns[digits[i] - '0'];
            var spaces = patterns[digits[i + 1] - '0'];
            for (var k = 0; k < 5; k++)
            {
                widths.Add(bars[k] == '1' ? 3 : 1);
                widths.Add(spaces[k] == '1' ? 3 : 1);
            }
        }

        widths.AddRange([3, 1, 1]);
        return widths;
    }

    /// <summary>The registration request sent to Banco do Brasil, with the fields VB6 sends.</summary>
    public static string RegistrationJson(BoletoData data, BoletoCodes codes)
    {
        static string Day(DateOnly date) => date.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
        static object Discount(string date, decimal value) => new { dataExpiracao = date, porcentagem = 0, valor = value };
        static int Number(string value) => int.TryParse(value, out var number) ? number : 0;

        var fine = PreRound(PreRound(data.Value * Rate(data.Fine)) / 100);
        var interest = PreRound(data.Value * Rate(data.Interest) / 100);
        var after = Day(data.Due.AddDays(1));
        var reference = data.Number.Replace('/', '-');
        var payer = Digits(data.Payer.TaxId);
        var request = new Dictionary<string, object>
        {
            ["numeroConvenio"] = long.Parse(Digits(data.Account.Agreement), CultureInfo.InvariantCulture),
            ["numeroCarteira"] = Number(data.Account.Wallet),
            ["numeroVariacaoCarteira"] = Number(data.Account.Variation),
            ["codigoModalidade"] = Number(data.Account.Type),
            ["dataEmissao"] = Day(data.Issued),
            ["dataVencimento"] = Day(data.Due),
            ["valorOriginal"] = data.Amount,
            ["valorAbatimento"] = data.Deduction,
            ["quantidadeDiasProtesto"] = 0,
            ["quantidadeDiasNegativacao"] = 0,
            ["orgaoNegativador"] = 10,
            ["indicadorAceiteTituloVencido"] = "S",
            ["numeroDiasLimiteRecebimento"] = 365,
            ["codigoAceite"] = "A",
            ["codigoTipoTitulo"] = 2,
            ["descricaoTipoTitulo"] = "DM",
            ["indicadorPermissaoRecebimentoParcial"] = "N",
            ["numeroTituloBeneficiario"] = reference,
            ["campoUtilizacaoBeneficiario"] = reference,
            ["numeroTituloCliente"] = codes.BankNumber,
            ["mensagemBloquetoOcorrencia"] = "MENSAGEM",
            ["desconto"] = new
            {
                tipo = 0, dataExpiracao = data.Deduction == 0 ? "" : after, porcentagem = 0, valor = data.Deduction,
            },
            ["segundoDesconto"] = Discount("", 0),
            ["terceiroDesconto"] = Discount("", 0),
            ["jurosMora"] = new { tipo = 1, porcentagem = 0, valor = interest },
            ["multa"] = new { tipo = fine == 0 ? 0 : 1, data = fine == 0 ? "" : after, porcentagem = 0, valor = fine },
            ["pagador"] = new
            {
                tipoInscricao = payer.Length == 11 ? 1 : 2, numeroInscricao = payer, nome = data.Payer.Name,
                endereco = data.Payer.Street, cep = Digits(data.Payer.PostCode), cidade = data.Payer.City,
                bairro = data.Payer.District, uf = data.Payer.State, telefone = Digits(data.Payer.Phone), email = "",
            },
            ["beneficiarioFinal"] = new
            {
                tipoInscricao = 2, numeroInscricao = long.Parse(Digits(data.CompanyTaxId), CultureInfo.InvariantCulture),
                nome = data.CompanyName,
            },
            ["indicadorPix"] = "N",
        };
        return JsonSerializer.Serialize(request, new JsonSerializerOptions { WriteIndented = true });
    }

    public static decimal Rate(string text) => decimal.TryParse(
        text.Replace(",", ".").Replace("%", "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var rate)
        ? rate : 0;

    private static decimal PreRound(decimal value) => Math.Round(value, 2, MidpointRounding.AwayFromZero);

    // Sum of each digit times a weight running 2, 3 ... highest, from the right.
    private static int Weighted(string digits, int highest)
    {
        var (sum, weight) = (0, 2);
        for (var i = digits.Length - 1; i >= 0; i--)
        {
            sum += (digits[i] - '0') * weight;
            weight = weight == highest ? 2 : weight + 1;
        }

        return sum;
    }

    private static string Mod10(string digits)
    {
        var (sum, weight) = (0, 2);
        for (var i = digits.Length - 1; i >= 0; i--)
        {
            var product = (digits[i] - '0') * weight;
            sum += product > 9 ? product - 9 : product;
            weight = 3 - weight;
        }

        return Text((10 - (sum % 10)) % 10);
    }

    private static string Text(int number) => number.ToString(CultureInfo.InvariantCulture);

    private static string Digits(string value) => new([.. value.Where(char.IsAsciiDigit)]);

    private static string Fixed(string value, int length, string name)
    {
        var digits = Digits(value);
        return digits.Length == 0 || digits.Length > length
            ? throw new IssueException($"{name} da conta inválida para boleto.")
            : new StringBuilder(digits).Insert(0, "0", length - digits.Length).ToString();
    }
}
