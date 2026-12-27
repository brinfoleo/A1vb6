namespace A1.Core.Common;

/// <summary>An amount written out in Portuguese, as printed on a duplicata.</summary>
public static class AmountInWords
{
    private static readonly string[] Units =
    [
        "", "um", "dois", "três", "quatro", "cinco", "seis", "sete", "oito", "nove", "dez", "onze", "doze", "treze",
        "quatorze", "quinze", "dezesseis", "dezessete", "dezoito", "dezenove",
    ];

    private static readonly string[] Tens =
        ["", "", "vinte", "trinta", "quarenta", "cinquenta", "sessenta", "setenta", "oitenta", "noventa"];

    private static readonly string[] Hundreds =
    [
        "", "cento", "duzentos", "trezentos", "quatrocentos", "quinhentos", "seiscentos", "setecentos",
        "oitocentos", "novecentos",
    ];

    /// <summary>Up to 999,999,999.99 reais; negative amounts are written without the sign.</summary>
    public static string Reais(decimal amount)
    {
        amount = Math.Abs(Math.Round(amount, 2, MidpointRounding.AwayFromZero));
        var whole = (long)decimal.Truncate(amount);
        var cents = (int)((amount - whole) * 100);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(whole, 999_999_999);

        var parts = new List<string>();
        if (whole > 0)
        {
            var round = whole >= 1_000_000 && whole % 1_000_000 == 0;
            parts.Add(Whole(whole) + (round ? " de reais" : whole == 1 ? " real" : " reais"));
        }

        if (cents > 0)
        {
            parts.Add(Group(cents) + (cents == 1 ? " centavo" : " centavos"));
        }

        return parts.Count == 0 ? "zero reais" : string.Join(" e ", parts);
    }

    private static string Whole(long value)
    {
        var (millions, thousands, rest) = ((int)(value / 1_000_000), (int)(value / 1000 % 1000), (int)(value % 1000));
        var text = millions == 0 ? "" : Group(millions) + (millions == 1 ? " milhão" : " milhões");

        // "e" joins a last group below one hundred or an exact hundred; otherwise the groups just follow.
        void Add(string words, int group) =>
            text = text == "" ? words : text + (group < 100 || group % 100 == 0 ? " e " : " ") + words;

        if (thousands > 0)
        {
            Add(thousands == 1 ? "mil" : Group(thousands) + " mil", rest == 0 ? thousands : 100 + 1);
        }

        if (rest > 0)
        {
            Add(Group(rest), rest);
        }

        return text;
    }

    // 1 to 999.
    private static string Group(int value)
    {
        if (value == 100)
        {
            return "cem";
        }

        var (hundred, rest) = (value / 100, value % 100);
        var below = rest < 20 ? Units[rest] : Tens[rest / 10] + (rest % 10 == 0 ? "" : " e " + Units[rest % 10]);
        return hundred == 0 ? below : below == "" ? Hundreds[hundred] : $"{Hundreds[hundred]} e {below}";
    }
}
