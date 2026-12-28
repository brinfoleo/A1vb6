using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using A1.Core.Common;

namespace A1.Core.Invoicing;

/// <summary>A box of the DANFE. The value is already written the Brazilian way, or empty.</summary>
public sealed record DanfeBox(string Caption, string Value);

public sealed record DanfeParty(
    string Name, string TaxId, string StateRegistration, string Street, string District, string City, string State,
    string PostCode, string Phone);

public sealed record DanfeInstalment(string Number, string Due, string Value);

public sealed record DanfeTransport(
    string Freight, string Name, string TaxId, string StateRegistration, string Address, string City, string State,
    string Plate, string PlateState, string Rntc, string Quantity, string Kind, string Brand, string Numbering,
    string GrossWeight, string NetWeight)
{
    /// <summary>Whether there is a carrier or volumes to show (NT 2026.010, 4.6).</summary>
    public bool HasDetail =>
        new[] { Name, TaxId, Plate, Quantity, Kind, Brand, Numbering, GrossWeight, NetWeight }.Any(v => v != "");
}

/// <summary>
/// The tax columns of one item: each line is "tax, figure". A tax that is not in the invoice has no line.
/// </summary>
public sealed record DanfeItem(
    string Code, string Description, string Extra, string Ncm, string TaxClass, string Cst, string Cfop, string Unit,
    string Quantity, string UnitPrice, string Total, string Discount,
    IReadOnlyList<(string Tax, string Figure)> Bases,
    IReadOnlyList<(string Tax, string Figure)> Rates,
    IReadOnlyList<(string Tax, string Figure)> Amounts);

/// <summary>
/// Everything printed on the DANFE (NT 2026.010). It is read from the authorised XML; the stored invoice is used
/// only for a preview without fiscal value. Nothing absent from the source is made up.
/// </summary>
public sealed record Danfe
{
    public required string AccessKey { get; init; }
    public required string Number { get; init; }
    public required string Series { get; init; }
    public required string Direction { get; init; }
    public required string Nature { get; init; }
    public required string IssueDate { get; init; }
    public required string ExitDate { get; init; }
    public required string ExitTime { get; init; }
    public required string Protocol { get; init; }

    /// <summary>Why the print has no fiscal value, or empty.</summary>
    public required string Warning { get; init; }

    public required DanfeParty Issuer { get; init; }
    public required string SubstituteRegistration { get; init; }

    /// <summary>The tax regime code (CRT) with its name.</summary>
    public required string Regime { get; init; }

    public required DanfeParty Recipient { get; init; }
    public required IReadOnlyList<DanfeInstalment> Instalments { get; init; }

    /// <summary>"Total dos produtos e total da nota": the last box is the value of the invoice.</summary>
    public required IReadOnlyList<DanfeBox> NoteTotals { get; init; }

    public required IReadOnlyList<DanfeBox> IcmsTotals { get; init; }

    /// <summary>The optional boxes of a block; empty when none of them applies.</summary>
    public required IReadOnlyList<DanfeBox> IcmsOptional { get; init; }

    public required IReadOnlyList<DanfeBox> ReformTotals { get; init; }
    public required IReadOnlyList<DanfeBox> ReformOptional { get; init; }

    /// <summary>Empty when the invoice has no services.</summary>
    public required IReadOnlyList<DanfeBox> Services { get; init; }

    public required DanfeTransport Transport { get; init; }
    public required IReadOnlyList<DanfeItem> Items { get; init; }
    public required string Notes { get; init; }
    public required string FiscalNotes { get; init; }

    private static readonly CultureInfo Brazil = CultureInfo.GetCultureInfo("pt-BR");

    /// <summary>Reads an authorised XML (nfeProc), or an NFe that has no protocol yet.</summary>
    /// <exception cref="FormatException">The text is not the XML of an NF-e.</exception>
    public static Danfe FromXml(string xml, bool cancelled = false)
    {
        XElement root;
        try
        {
            root = XDocument.Parse(xml).Root!;
        }
        catch (XmlException e)
        {
            throw new FormatException("O arquivo não é um XML válido.", e);
        }

        var info = root.DescendantsAndSelf().FirstOrDefault(e => e.Name.LocalName == "infNFe")
            ?? throw new FormatException("O arquivo não é o XML de uma NF-e.");
        var protocol = Child(root, "protNFe/infProt");
        var (ide, emit, dest, total) = (Child(info, "ide"), Child(info, "emit"), Child(info, "dest"), Child(info, "total"));
        var icms = Child(total, "ICMSTot");
        var reform = Child(total, "IBSCBSTot");
        var issqn = Child(total, "ISSQNtot");
        var (exitDate, exitTime) = Moment(Text(ide, "dhSaiEnt"));
        // 100 and 150 are "authorised"; anything else, such as a denial, has no fiscal value.
        var authorised = Text(protocol, "cStat") is "100" or "150" && Text(ide, "tpAmb") == "1";

        return new Danfe
        {
            AccessKey = ((string?)info.Attribute("Id") ?? "").Replace("NFe", ""),
            Number = Text(ide, "nNF"),
            Series = Text(ide, "serie"),
            Direction = Text(ide, "tpNF"),
            Nature = Text(ide, "natOp"),
            IssueDate = Moment(Text(ide, "dhEmi")).Date,
            ExitDate = exitDate,
            ExitTime = exitTime,
            Protocol = protocol is null ? "" : $"{Text(protocol, "nProt")}  {Written(Text(protocol, "dhRecbto"))}".Trim(),
            Warning = cancelled ? "CANCELADA" : authorised ? "" : "SEM VALOR FISCAL",
            Issuer = Party(emit, "enderEmit"),
            SubstituteRegistration = Text(emit, "IEST"),
            Regime = RegimeName(Text(emit, "CRT")),
            Recipient = Party(dest, "enderDest"),
            Instalments =
            [
                .. Children(Child(info, "cobr"), "dup").Select(d => new DanfeInstalment(
                    Text(d, "nDup"), Day(Text(d, "dVenc")), Money(Text(d, "vDup")))),
            ],
            NoteTotals =
            [
                new("VALOR TOTAL DOS PRODUTOS", Money(Text(icms, "vProd"))),
                new("VALOR DO FRETE", Money(Text(icms, "vFrete"))),
                new("VALOR DO SEGURO", Money(Text(icms, "vSeg"))),
                new("DESCONTO", Money(Text(icms, "vDesc"))),
                new("OUTRAS DESPESAS", Money(Text(icms, "vOutro"))),
                // NT 4.11: when vNFTot is informed, the printed total is that one.
                new("VALOR TOTAL DA NOTA", Money(Text(total, "vNFTot") is { Length: > 0 } final ? final : Text(icms, "vNF"))),
            ],
            IcmsTotals =
            [
                new("BASE DE CÁLCULO DO ICMS", Money(Text(icms, "vBC"))),
                new("VALOR DO ICMS", Money(Text(icms, "vICMS"))),
                new("BASE DE CÁLCULO DO ICMS ST", Money(Text(icms, "vBCST"))),
                new("VALOR DO ICMS ST", Money(Text(icms, "vST"))),
                new("VALOR DO IPI", Money(Text(icms, "vIPI"))),
            ],
            IcmsOptional = Optional(
                ("VALOR DO FCP", Text(icms, "vFCP")), ("VALOR DO FCP RETIDO POR ST", Text(icms, "vFCPST")),
                ("VALOR DO DIFAL NA UF DE DESTINO", Text(icms, "vICMSUFDest")),
                ("VALOR DO FCP NA UF DE DESTINO", Text(icms, "vFCPUFDest")),
                ("BC (QTD.) DO ICMS MONOFÁSICO", Text(icms, "qBCMono")),
                ("VALOR DO ICMS MONOFÁSICO", Text(icms, "vICMSMono")),
                ("BC (QTD.) ICMS MONO. RETENÇÃO", Text(icms, "qBCMonoReten")),
                ("VALOR ICMS MONO. RETENÇÃO", Text(icms, "vICMSMonoReten"))),
            ReformTotals =
            [
                new("VALOR DA CBS", Money(Text(reform, "gCBS/vCBS"))),
                new("VALOR DO IBS UF", Money(Text(reform, "gIBS/gIBSUF/vIBSUF"))),
                new("VALOR DO IBS MUNICÍPIO", Money(Text(reform, "gIBS/gIBSMun/vIBSMun"))),
                new("VALOR DO IMPOSTO SELETIVO", Money(Text(total, "ISTot/vIS"))),
            ],
            ReformOptional = Optional(
                ("VALOR DO IBS MONOFÁSICO", Text(reform, "gMono/vIBSMono")),
                ("VALOR DA CBS MONOFÁSICA", Text(reform, "gMono/vCBSMono")),
                ("VALOR DO IBS MONO. POR RETENÇÃO", Text(reform, "gMono/vIBSMonoReten")),
                ("VALOR DA CBS MONO. POR RETENÇÃO", Text(reform, "gMono/vCBSMonoReten"))),
            Services = issqn is null ? [] :
            [
                new("INSCRIÇÃO MUNICIPAL", Text(emit, "IM")),
                new("VALOR TOTAL DOS SERVIÇOS", Money(Text(issqn, "vServ"))),
                new("BASE DE CÁLCULO DO ISSQN", Money(Text(issqn, "vBC"))),
                new("VALOR DO ISSQN", Money(Text(issqn, "vISS"))),
            ],
            Transport = XmlTransport(Child(info, "transp")),
            Items = [.. Children(info, "det").Select(XmlItem)],
            Notes = Text(info, "infAdic/infCpl"),
            FiscalNotes = Text(info, "infAdic/infAdFisco"),
        };
    }

    /// <summary>The stored invoice, for a preview. It never has fiscal value.</summary>
    public static Danfe FromStored(NfeDocument document)
    {
        var h = document.Header;
        var charged = h["impfatura"] == "1";

        DanfeParty StoredParty(string prefix) => new(
            h[prefix + "_xNome"], TaxIdText(h[prefix + "_CNPJ"]), h[prefix + "_IE"],
            Join(" ", h[prefix + "_xLgr"], h[prefix + "_nro"], h[prefix + "_xCpl"]), h[prefix + "_Bairro"],
            h[prefix + "_xMun"], h[prefix + "_UF"], PostCodeText(h[prefix + "_CEP"]), h[prefix + "_fone"]);

        string Total(string column) => Money(Stored(h[column]));

        return new Danfe
        {
            AccessKey = h["idNFe"],
            Number = h["ide_nNF"],
            Series = h["ide_serie"],
            Direction = h["ide_tpNF"],
            Nature = h["ide_natOp"],
            IssueDate = Day(h["ide_dEmi"]),
            ExitDate = Day(h["ide_dSaiEnt"]),
            ExitTime = h["ide_hSaiEnt"],
            Protocol = "",
            Warning = h["canc_nProt"].Trim() != "" ? "CANCELADA" : "SEM VALOR FISCAL",
            Issuer = StoredParty("emit"),
            SubstituteRegistration = h["emit_IEST"],
            Regime = RegimeName(h["emit_CRT"]),
            Recipient = StoredParty("dest"),
            Instalments =
            [
                .. document.Charges.Where(c => charged && c["cobr_nDup"] != "").Select(c => new DanfeInstalment(
                    c["cobr_nDup"], Day(c["cobr_dVenc"]), Money(Stored(c["cobr_vDup"])))),
            ],
            NoteTotals =
            [
                new("VALOR TOTAL DOS PRODUTOS", Total("total_vProd")),
                new("VALOR DO FRETE", Total("total_vFrete")),
                new("VALOR DO SEGURO", Total("total_vSeg")),
                new("DESCONTO", Total("total_vDesc")),
                new("OUTRAS DESPESAS", Total("total_vOutro")),
                new("VALOR TOTAL DA NOTA", Total("total_vNF")),
            ],
            IcmsTotals =
            [
                new("BASE DE CÁLCULO DO ICMS", Total("total_vBC")),
                new("VALOR DO ICMS", Total("total_vICMS")),
                new("BASE DE CÁLCULO DO ICMS ST", Total("total_vBCST")),
                new("VALOR DO ICMS ST", Total("total_vICMSST")),
                new("VALOR DO IPI", Total("total_vIPI")),
            ],
            IcmsOptional = Optional(
                ("VALOR DO FCP", Stored(h["total_vFCP"])), ("VALOR DO FCP RETIDO POR ST", ""),
                ("VALOR DO DIFAL NA UF DE DESTINO", Stored(h["total_vICMSUFDest"])),
                ("VALOR DO FCP NA UF DE DESTINO", Stored(h["total_vFCPUFDest"]))),
            ReformTotals =
            [
                new("VALOR DA CBS", Total("total_CBSvCBS")),
                new("VALOR DO IBS UF", Total("total_IBSUFvIBSUF")),
                new("VALOR DO IBS MUNICÍPIO", Total("total_IBSMunvIBSMun")),
                new("VALOR DO IMPOSTO SELETIVO", ""),
            ],
            ReformOptional = [],
            Services = [],
            Transport = new DanfeTransport(
                FreightName(h["transp_modFrete"]), h["transp_xNome"], TaxIdText(h["transp_CNPJ"]), h["transp_IE"],
                h["transp_xEnder"], h["transp_xMun"], h["transp_UF"], h["transp_VeicPlaca"], h["transp_VeicUF"], "",
                h["transp_qVol"], h["transp_esp"], h["transp_marca"], h["transp_nVol"], h["transp_PesoB"],
                h["transp_PesoL"]),
            Items = [.. document.Items.Select(StoredItem)],
            Notes = h["infAdic_InfCpl"],
            FiscalNotes = "",
        };
    }

    private static DanfeItem XmlItem(XElement det)
    {
        var product = Child(det, "prod");
        var tax = Child(det, "imposto");
        // The group inside ICMS and IPI is named after the tax situation, such as ICMS00 or IPITrib.
        var icms = Child(tax, "ICMS")?.Elements().FirstOrDefault();
        var ipi = Child(tax, "IPI/IPITrib");
        var reform = Child(tax, "IBSCBS");
        var common = Child(reform, "gIBSCBS");
        var selective = Child(tax, "IS");
        var bases = new List<(string, string)>();
        var rates = new List<(string, string)>();
        var amounts = new List<(string, string)>();

        void Line(List<(string, string)> list, string name, string figure)
        {
            if (figure != "")
            {
                list.Add((name, figure));
            }
        }

        Line(bases, "ICMS", Money(Text(icms, "vBC")));
        Line(rates, "ICMS", Percent(Text(icms, "pICMS")));
        Line(amounts, "ICMS", Money(Text(icms, "vICMS")));
        Line(bases, "ICMS ST", Money(Text(icms, "vBCST")));
        Line(rates, "ICMS ST", Percent(Text(icms, "pICMSST")));
        Line(amounts, "ICMS ST", Money(Text(icms, "vICMSST")));
        // Single-phase ICMS: the base is a quantity and the rate a value for each unit.
        Line(bases, "ICMS MONO", Quantities(Text(icms, "qBCMono")));
        Line(rates, "ICMS MONO", PerUnit(Text(icms, "adRemICMS"), Text(product, "uTrib")));
        Line(amounts, "ICMS MONO", Money(Text(icms, "vICMSMono")));
        Line(bases, "IPI", Money(Text(ipi, "vBC")));
        Line(rates, "IPI", Percent(Text(ipi, "pIPI")));
        Line(amounts, "IPI", Money(Text(ipi, "vIPI")));

        Line(bases, "IBS/CBS", Money(Text(common, "vBC")));
        // NT 4.3: with a reduction (gRed) the effective rate is shown instead of the general one.
        foreach (var (name, group, rate, value) in new[]
        {
            ("IBS UF", "gIBSUF", "pIBSUF", "vIBSUF"),
            ("IBS MUN", "gIBSMun", "pIBSMun", "vIBSMun"),
            ("CBS", "gCBS", "pCBS", "vCBS"),
        })
        {
            var share = Child(common, group);
            Line(rates, name, Percent(Child(share, "gRed") is { } reduced ? Text(reduced, "pAliqEfet") : Text(share, rate)));
            Line(amounts, name, Money(Text(share, value)));
        }

        // NT 4.4: the single-phase groups carry their own bases and rates.
        var mono = Child(reform, "gIBSCBSMono");
        foreach (var (group, suffix, label) in new[] { ("gMonoPadrao", "", "MONO"), ("gMonoReten", "Reten", "RETEN") })
        {
            var part = Child(mono, group);
            Line(bases, label, Quantities(Text(part, "qBCMono" + suffix)));
            Line(rates, "IBS " + label, PerUnit(Text(part, "adRemIBS" + suffix), Text(product, "uTrib")));
            Line(rates, "CBS " + label, PerUnit(Text(part, "adRemCBS" + suffix), Text(product, "uTrib")));
            Line(amounts, "IBS " + label, Money(Text(part, "vIBSMono" + suffix)));
            Line(amounts, "CBS " + label, Money(Text(part, "vCBSMono" + suffix)));
        }

        // NT 4.5: the percentage and the rate for each unit can both apply to one item.
        Line(bases, "IS", Money(Text(selective, "vBCIS")));
        Line(rates, "IS", Percent(Text(selective, "pIS")));
        var specific = Text(selective, "pISEspec") is { Length: > 0 } found ? found : Text(selective, "adRemIS");
        if (specific != "" && Stored(specific) != "0")
        {
            Line(bases, "IS QTD", Join(" ", Quantities(Text(selective, "qTrib")), Text(selective, "uTrib")));
            Line(rates, "IS ESP", PerUnit(specific, Text(selective, "uTrib")));
        }

        Line(amounts, "IS", Money(Text(selective, "vIS")));

        var cst = Text(icms, "orig") + (Text(icms, "CST") is { Length: > 0 } code ? code : Text(icms, "CSOSN"));
        return new DanfeItem(
            Text(product, "cProd"), Text(product, "xProd"), Text(det, "infAdProd"), Text(product, "NCM"),
            Text(reform, "cClassTrib"), cst, Text(product, "CFOP"), Text(product, "uCom"),
            Quantities(Text(product, "qCom")), Price(Text(product, "vUnCom")), Money(Text(product, "vProd")),
            Stored(Text(product, "vDesc")) == "0" ? "" : Money(Text(product, "vDesc")), bases, rates, amounts);
    }

    private static DanfeItem StoredItem(NfeRow item)
    {
        var bases = new List<(string, string)>();
        var rates = new List<(string, string)>();
        var amounts = new List<(string, string)>();

        // The stored columns always exist: a tax without a value is left out.
        void Tax(string name, string basis, string rate, string amount)
        {
            if (Stored(basis) is not ("" or "0"))
            {
                bases.Add((name, Money(Stored(basis))));
            }

            if (Stored(amount) is not ("" or "0") || Stored(rate) is not ("" or "0"))
            {
                rates.Add((name, Percent(Stored(rate))));
                amounts.Add((name, Money(Stored(amount))));
            }
        }

        Tax("ICMS", item["ICMS_vBC"], item["ICMS_pICMS"], item["ICMS_vICMS"]);
        Tax("ICMS ST", item["ICMS_vBCST"], item["ICMS_pICMSST"], item["ICMS_vICMSST"]);
        Tax("IPI", item["IPI_vBC"], item["IPI_pIPI"], item["IPI_vIPI"]);
        Tax("IBS/CBS", item["IBSCBS_vBC"], "", "");
        Tax("IBS UF", "", item["IBSCBS_pIBSUF"], item["IBSCBS_vIBSUF"]);
        Tax("IBS MUN", "", item["IBSCBS_pIBSMun"], item["IBSCBS_vIBSMun"]);
        Tax("CBS", "", item["IBSCBS_pCBS"], item["IBSCBS_vCBS"]);

        return new DanfeItem(
            item["det_cProd"], item["det_xProd"], item["det_InfAdProd"], item["det_NCM"], item["IBSCBS_cClassTrib"],
            item["ICMS_origem"] + item["ICMS_CST"], item["det_CFOP"], item["det_uCom"],
            Quantities(Stored(item["det_qCom"])), Price(Stored(item["det_vUnCom"])), Money(Stored(item["det_vProd"])),
            Stored(item["det_vDesc"]) is "" or "0" ? "" : Money(Stored(item["det_vDesc"])), bases, rates, amounts);
    }

    private static DanfeTransport XmlTransport(XElement? transport)
    {
        var carrier = Child(transport, "transporta");
        var vehicle = Child(transport, "veicTransp");
        var volumes = Children(transport, "vol").ToList();
        var first = volumes.FirstOrDefault();

        // Several volume groups: quantities and weights are added, the descriptions are those of the first.
        string Sum(string name, Func<string, string> write)
        {
            var values = volumes.Select(v => Text(v, name)).Where(v => v != "").ToList();
            return values.Count == 0 ? ""
                : write(values.Sum(v => decimal.Parse(v, CultureInfo.InvariantCulture))
                    .ToString(CultureInfo.InvariantCulture));
        }

        var taxId = Text(carrier, "CNPJ") is { Length: > 0 } company ? company : Text(carrier, "CPF");
        return new DanfeTransport(
            FreightName(Text(transport, "modFrete")), Text(carrier, "xNome"), TaxIdText(taxId), Text(carrier, "IE"),
            Text(carrier, "xEnder"), Text(carrier, "xMun"), Text(carrier, "UF"), Text(vehicle, "placa"),
            Text(vehicle, "UF"), Text(vehicle, "RNTC"), Sum("qVol", Quantities), Text(first, "esp"),
            Text(first, "marca"), Text(first, "nVol"), Sum("pesoB", Quantities), Sum("pesoL", Quantities));
    }

    private static DanfeParty Party(XElement? element, string addressName)
    {
        var address = Child(element, addressName);
        var taxId = Text(element, "CNPJ") is { Length: > 0 } company ? company
            : Text(element, "CPF") is { Length: > 0 } person ? person : Text(element, "idEstrangeiro");
        return new DanfeParty(
            Text(element, "xNome"), TaxIdText(taxId), Text(element, "IE"),
            Join(" ", Text(address, "xLgr") is { Length: > 0 } street ? street + "," : "", Text(address, "nro"), Text(address, "xCpl")),
            Text(address, "xBairro"), Text(address, "xMun"), Text(address, "UF"), PostCodeText(Text(address, "CEP")),
            Text(address, "fone"));
    }

    private static XElement? Child(XElement? element, string path)
    {
        foreach (var name in path.Split('/'))
        {
            element = element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        }

        return element;
    }

    private static IEnumerable<XElement> Children(XElement? element, string name) =>
        element?.Elements().Where(e => e.Name.LocalName == name) ?? [];

    private static string Text(XElement? element, string path) => Child(element, path)?.Value.Trim() ?? "";

    // A stored number in the form the XML uses; empty when there is none.
    private static string Stored(string stored) =>
        stored.Trim() != "" && MoneyText.TryParse(stored, out var value)
            ? value == 0 ? "0" : value.ToString(CultureInfo.InvariantCulture)
            : "";

    private static string Formatted(string number, string format) =>
        decimal.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString(format, Brazil) : "";

    private static string Money(string number) => Formatted(number, "#,##0.00");

    private static string Price(string number) => Formatted(number, "#,##0.00########");

    private static string Quantities(string number) => Formatted(number, "#,##0.####");

    private static string Percent(string number) =>
        Formatted(number, "#,##0.00##") is { Length: > 0 } text ? text + "%" : "";

    // Never written with "%": it is a value for each unit.
    private static string PerUnit(string number, string unit) =>
        Formatted(number, "#,##0.00##") is { Length: > 0 } text ? $"R$ {text}/{unit}" : "";

    // Boxes that are printed only if at least one of them has a value.
    private static IReadOnlyList<DanfeBox> Optional(params (string Caption, string Number)[] boxes) =>
        boxes.All(b => b.Number is "" || Formatted(b.Number, "0.####") == "0")
            ? []
            : [.. boxes.Select(b => new DanfeBox(b.Caption, Money(b.Number)))];

    private static string Join(string separator, params string[] parts) =>
        string.Join(separator, parts.Where(p => p.Trim() != "").Select(p => p.Trim()));

    private static string Day(string stored) =>
        DateTime.TryParse(stored, CultureInfo.InvariantCulture, out var day)
            ? day.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : stored;

    // "2027-01-05T10:20:30-03:00": the date and time as written, whatever the time zone of the computer.
    private static (string Date, string Time) Moment(string text) =>
        DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment)
            ? (moment.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
                moment.ToString("HH:mm:ss", CultureInfo.InvariantCulture))
            : ("", "");

    private static string Written(string text) => Moment(text) is var (date, time) ? $"{date} {time}" : "";

    private static string TaxIdText(string digits) => digits.Length switch
    {
        14 => $"{digits[..2]}.{digits[2..5]}.{digits[5..8]}/{digits[8..12]}-{digits[12..]}",
        11 => $"{digits[..3]}.{digits[3..6]}.{digits[6..9]}-{digits[9..]}",
        _ => digits,
    };

    private static string PostCodeText(string digits) => digits.Length == 8 ? $"{digits[..5]}-{digits[5..]}" : digits;

    private static string RegimeName(string code) => code.Trim() switch
    {
        "1" => "1 - SIMPLES NACIONAL",
        "2" => "2 - SIMPLES NACIONAL, EXCESSO DE SUBLIMITE",
        "3" => "3 - REGIME NORMAL",
        "4" => "4 - MEI",
        var other => other,
    };

    private static string FreightName(string code) => code.Trim() switch
    {
        "0" => "0 - REMETENTE",
        "1" => "1 - DESTINATÁRIO",
        "2" => "2 - TERCEIROS",
        "3" => "3 - PRÓPRIO REMETENTE",
        "4" => "4 - PRÓPRIO DESTINATÁRIO",
        "9" => "9 - SEM FRETE",
        var other => other,
    };
}
