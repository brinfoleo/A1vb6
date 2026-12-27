using System.Globalization;

namespace A1.Core.Invoicing;

/// <summary>A text file for UniNFe.</summary>
public sealed record EventFile(string Name, IReadOnlyList<string> Lines);

/// <summary>What has to be read from the database for the events of one invoice.</summary>
public sealed record EventContext(NfeRow Invoice, NfeRow Config, NfeRow Company);

public interface INfeEventRepository
{
    EventContext? Load(string accessKey);

    /// <summary>Records the reason, returns the stock and removes the receivables.</summary>
    void Cancel(EventContext context, string reason);

    /// <summary>Removes an invoice that SEFAZ never authorised, returning the stock.</summary>
    void Delete(EventContext context);

    /// <summary>Stores a correction letter and returns its number.</summary>
    int SaveCorrection(EventContext context, string text);

    string LastCorrection(string accessKey);

    /// <summary>Reserves the numbers as unused and returns the file to be sent.</summary>
    EventFile Disable(int typeId, int first, int last, DateOnly date, string reason);

    void Update(string accessKey, IReadOnlyDictionary<string, string> values);

    NfeRow Config();
}

/// <summary>The invoice events of the VB6 application: cancellation, correction letter and UniNFe returns.</summary>
public static class NfeEvents
{
    /// <summary>Null when the invoice may be cancelled, or else the reason why not.</summary>
    public static string? WhyNotCancel(EventContext context, string reason, DateTime now)
    {
        var (invoice, config) = (context.Invoice, context.Config);
        if (invoice["canc_nProt"].Trim().Length > 5 || invoice["canc_xJust"].Trim() != "")
        {
            return "NF-e já cancelada ou com cancelamento pedido.";
        }

        if (reason.Trim().Length < 15)
        {
            return "A justificativa deve conter no mínimo 15 caracteres.";
        }

        if (invoice["nProt"].Trim() == "")
        {
            return "Não é possível cancelar NF-e que não tenha sido autorizada.";
        }

        var hours = int.TryParse(config["NFePrazoCancelamento"], out var limit) ? limit : 24;
        return Authorised(invoice) is { } when && (now - when).TotalHours > hours
            ? "Prazo limite para cancelamento de Nota Fiscal ultrapassado!"
            : null;
    }

    public static EventFile Cancellation(EventContext context, string reason)
    {
        var (invoice, config) = (context.Invoice, context.Config);
        var key = invoice["IdNFe"];
        return new EventFile($"{key}-env-canc.txt",
        [
            "versao|1.00",
            "idLote|0000000001",
            "evento|1",
            "versao|1.00",
            $"Id|ID110111{key}01",
            $"cOrgao|{config["EstadoUF"]}",
            $"tpAmb|{config["Ambiente"]}",
            "xServ|CANCELAR",
            $"CNPJ|{Digits(context.Company["CNPJ"])}",
            $"chNFe|{key}",
            $"dhEvento|{EventMoment(invoice)}",
            "tpEvento|110111",
            "nSeqEvento|1",
            "verEvento|1.00",
            "detEvento|CANCELAMENTO",
            "descEvento|Cancelamento",
            $"nProt|{invoice["nProt"]}",
            $"xJust|{Single(reason)}",
        ]);
    }

    /// <summary>Asks SEFAZ what it holds about the invoice (VB6 Consultar_NFe).</summary>
    public static EventFile Situation(EventContext context)
    {
        var key = context.Invoice["IdNFe"];
        return new EventFile($"{key}-ped-sit.txt",
        [
            "versao|4.00",
            $"tpAmb|{context.Config["Ambiente"]}",
            "xServ|CONSULTAR",
            $"chNFe|{key}",
        ]);
    }

    public static EventFile Correction(EventContext context, int letter, string text)
    {
        var (invoice, config) = (context.Invoice, context.Config);
        var key = invoice["IdNFe"];
        return new EventFile($"{key}-00-env-cce.txt",
        [
            $"idLote|{letter.ToString("000000000000000", CultureInfo.InvariantCulture)}",
            "evento|1",
            $"cOrgao|{config["EstadoUF"]}",
            $"tpAmb|{config["Ambiente"]}",
            $"CNPJ|{Digits(context.Company["CNPJ"])}",
            $"chNFe|{key}",
            $"dhEvento|{EventMoment(invoice)}",
            "tpEvento|110110",
            "nSeqEvento|1",
            "verEvento|1.00",
            $"xCorrecao|{Single(text)}",
        ]);
    }

    /// <summary>
    /// Reads what UniNFe left in its return folder about an invoice and gives the columns to update.
    /// <paramref name="read"/> returns the content of a file in that folder, or null when there is none.
    /// </summary>
    public static Dictionary<string, string> Returns(NfeRow invoice, Func<string, string?> read)
    {
        var key = invoice["IdNFe"];
        var values = new Dictionary<string, string>();
        var status = "";

        void Failure(string file)
        {
            if (read(file) is { } text && text.Trim() != "")
            {
                status = ErrorMessage(text);
            }
        }

        string? Xml(string file) => read(file) is { } text && text.Trim() != "" ? text : null;
        void Set(string column, string value)
        {
            if (value.Trim() != "")
            {
                values[column] = value.Trim();
            }
        }

        var issued = DateTime.TryParse(invoice["ide_dEmi"], CultureInfo.InvariantCulture, out var date) ? date : default;
        if (key.Length == 44 && issued != default)
        {
            Failure($"{key[25..34]}_{key[6..20]}_{issued:dd_MM_yyyy}-nfe.err");
        }

        var lot = "";
        if (Xml($"{key}-num-lot.xml") is { } numbered)
        {
            lot = Tag(numbered, "NumeroLoteGerado");
        }
        else
        {
            Failure($"{key}-nfe.err");
        }

        lot = lot.PadLeft(15, '0');
        var receipt = "";
        if (Xml($"{lot}-pro-rec.xml") is { } sent)
        {
            receipt = Tag(sent, "nRec");
            if (receipt == "")
            {
                receipt = lot;
            }
        }
        else
        {
            Failure($"{lot}-pro-rec.err");
        }

        if (receipt != "" && Xml($"{receipt}-pro-rec.xml") is { } result)
        {
            var protocol = Tag(result, "infProt");
            Set("cStat", Tag(protocol, "cStat"));
            Set("xMotivo", Tag(protocol, "xMotivo"));
            Set("nProt", Tag(protocol, "nProt"));
            Set("dhProt", Moment(Tag(protocol, "dhRecbto")));
        }

        if (Xml($"{key}-sit.xml") is { } situation)
        {
            Set("cStat", Tag(situation, "cStat"));
            Set("xMotivo", Tag(situation, "xMotivo"));
            Set("nProt", Tag(situation, "nProt"));
            Set("dhProt", Moment(Tag(situation, "dhRecbto")));
            status = Tag(situation, "xMotivo");
        }
        else
        {
            Failure($"{key}-sit.err");
        }

        if (Xml($"{key}-ret-env-canc.xml") is { } cancelled)
        {
            Set("canc_nProt", Tag(cancelled, "nProt"));
            Set("canc_Status", "Cancelada - " + Tag(cancelled, "xMotivo"));
            Set("canc_dhRecbto", Moment(Tag(cancelled, "dhRegEvento")));
        }
        else
        {
            Failure($"{key}-can.err");
        }

        if (Xml($"{key}-procInutNFe.xml") is { } disabled)
        {
            Set("inut_Status", Tag(disabled, "xMotivo"));
            Set("inut_nProt", Tag(disabled, "nProt"));
            Set("inut_dhRecbto", Tag(disabled, "dhRecbto"));
        }
        else
        {
            Failure($"{key}-procInutNFe.err");
        }

        Set("StatusNFe", status != "" ? status : values.GetValueOrDefault("xMotivo", ""));
        return values;
    }

    /// <summary>The first element of that name, as text; empty when there is none.</summary>
    public static string Tag(string xml, string name)
    {
        var open = xml.IndexOf('<' + name + '>', StringComparison.Ordinal);
        if (open < 0)
        {
            open = xml.IndexOf('<' + name + ' ', StringComparison.Ordinal);
        }

        if (open < 0)
        {
            return "";
        }

        var start = xml.IndexOf('>', open) + 1;
        var end = xml.IndexOf("</" + name + '>', start, StringComparison.Ordinal);
        return end < 0 ? "" : xml[start..end];
    }

    private static string ErrorMessage(string text)
    {
        var message = text.Split('\n').Select(l => l.Trim())
            .FirstOrDefault(l => l.StartsWith("Message|", StringComparison.OrdinalIgnoreCase));
        var result = message is null ? text.Trim() : message["Message|".Length..];
        return result.Length > 200 ? result[..200] : result;
    }

    // 2026-12-22T10:15:00-03:00 becomes 22/12/2026 10:15:00-03:00, as VB6 stores it.
    private static string Moment(string value)
    {
        var at = value.IndexOf('T');
        return at > 0 && DateOnly.TryParse(value[..at], CultureInfo.InvariantCulture, out var date)
            ? $"{date:dd/MM/yyyy} {value[(at + 1)..]}"
            : "";
    }

    private static DateTime? Authorised(NfeRow invoice)
    {
        var stored = invoice["dhProt"].Trim();
        return stored.Length >= 19 && DateTime.TryParseExact(
            stored[..19], "dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out var when)
            ? when
            : null;
    }

    // As in VB6, the event carries the authorisation moment of the invoice.
    private static string EventMoment(NfeRow invoice)
    {
        var stored = invoice["dhProt"].Trim();
        var space = stored.IndexOf(' ');
        return space > 0 && Authorised(invoice) is { } when
            ? $"{when:yyyy-MM-dd}T{stored[(space + 1)..]}"
            : "";
    }

    private static string Digits(string value) => new([.. value.Where(char.IsAsciiDigit)]);

    private static string Single(string value) => value.ReplaceLineEndings(" ").Replace('|', '-').Trim();
}
