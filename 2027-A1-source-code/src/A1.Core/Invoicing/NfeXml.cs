using System.Globalization;
using System.Xml.Linq;
using A1.Core.Common;

namespace A1.Core.Invoicing;

/// <summary>
/// The NF-e 4.00 XML of a stored invoice, with the same content as the UniNFe text file of <see cref="NfeText"/>.
/// It has no signature and no protocol: the XML with fiscal value is the one SEFAZ authorises.
/// </summary>
public static class NfeXml
{
    private static readonly XNamespace Ns = "http://www.portalfiscal.inf.br/nfe";

    public static string FileName(NfeRow header) => Path.ChangeExtension(NfeText.FileName(header), ".xml");

    public static XDocument Build(NfeDocument document)
    {
        var h = document.Header;
        var info = E("infNFe",
            new XAttribute("versao", h["Versao"]), new XAttribute("Id", "NFe" + h["idNFe"]),
            Identification(h, document.Settings),
            Issuer(h),
            Recipient(h),
            Delivery(h),
            document.Items.Select((item, i) => Item(h, item, i + 1)),
            Totals(h),
            Transport(h),
            Billing(document),
            Group("infAdic", Field("infCpl", h["infAdic_InfCpl"])));
        return new XDocument(new XDeclaration("1.0", "UTF-8", null), E("NFe", info));
    }

    private static XElement E(string name, params object?[] content) => new(Ns + name, content);

    // An element that is left out when it has no value.
    private static XElement? Field(string name, string value) => value.Trim() == "" ? null : E(name, value.Trim());

    // As above, and also left out when the value is zero, which the schema does not accept there.
    private static XElement? NonZero(string name, string value) =>
        MoneyText.TryParse(value, out var number) && number == 0 ? null : Field(name, value);

    // A group that is left out when nothing in it has a value.
    private static XElement? Group(string name, params object?[] content)
    {
        var group = E(name, content);
        return group.HasElements ? group : null;
    }

    private static XElement Fields(string name, NfeRow row, string prefix, string tags) =>
        E(name, tags.Split(' ').Select(tag => Field(tag, row[prefix + tag])));

    // A number typed with a decimal comma, written the way the XML takes it.
    private static XElement? Decimal(string name, string value, string format) =>
        value.Trim() == "" ? null
            : MoneyText.TryParse(value, out var number) ? E(name, number.ToString(format, CultureInfo.InvariantCulture))
            : Field(name, value);

    private static XElement? TaxId(string value, bool person) => Field(person ? "CPF" : "CNPJ", value);

    private static bool IsPerson(string kind) => kind.Trim().Equals("FISICA", StringComparison.OrdinalIgnoreCase);

    private static XElement Identification(NfeRow h, NfeSettings settings)
    {
        XElement? Moment(string name, string date, string time) =>
            DateTime.TryParse(h[date], CultureInfo.InvariantCulture, out var day)
                ? E(name, $"{day:yyyy-MM-dd}T{Time(h[time])}{settings.TimeZone}")
                : null;

        var number = long.TryParse(h["ide_nNF"].Trim(), out var n) ? n.ToString(CultureInfo.InvariantCulture) : h["ide_nNF"];
        var contingency = DateTime.TryParse(settings.ContingencyDate, CultureInfo.GetCultureInfo("pt-BR"), out var since)
            ? $"{since:yyyy-MM-dd}T{Time(settings.ContingencyTime)}{settings.TimeZone}" : "";

        return E("ide",
            Field("cUF", h["ide_cUF"]), Field("cNF", h["ide_cNF"]), Field("natOp", h["ide_NatOP"]),
            Field("mod", h["ide_Mod"]), Field("serie", h["ide_serie"]), Field("nNF", number),
            Moment("dhEmi", "ide_dEmi", "ide_hEmi"), Moment("dhSaiEnt", "ide_dSaiEnt", "ide_hSaiEnt"),
            Field("tpNF", h["ide_tpNF"]), Field("idDest", h["ide_idDest"]), Field("cMunFG", h["ide_cMunFG"]),
            Field("tpImp", h["ide_tpImp"]), Field("tpEmis", h["ide_tpEmis"]), Field("cDV", h["ide_cDV"]),
            Field("tpAmb", h["ide_tpAmb"]), Field("finNFe", h["ide_finNFe"]), Field("indFinal", h["ide_indFinal"]),
            // Presence indicator and intermediary, fixed as in the text file.
            E("indPres", "3"), E("indIntermed", "0"),
            Field("procEmi", h["ide_procEmi"]), Field("verProc", h["ide_VerProc"]),
            Field("dhCont", contingency), contingency == "" ? null : Field("xJust", settings.ContingencyReason),
            Group("NFref", Field("refNFe", h["ide_refNFe"])));
    }

    private static string Time(string value) =>
        TimeSpan.TryParse(value, CultureInfo.InvariantCulture, out var time) ? time.ToString(@"hh\:mm\:ss") : value;

    private static XElement Address(string name, NfeRow h, string prefix) => E(name,
        Field("xLgr", h[prefix + "xLgr"]), Field("nro", h[prefix + "nro"]), Field("xCpl", h[prefix + "xCpl"]),
        Field("xBairro", h[prefix + "Bairro"]),
        "cMun xMun UF CEP cPais xPais fone".Split(' ').Select(tag => Field(tag, h[prefix + tag])));

    private static XElement Issuer(NfeRow h) => E("emit",
        Field("CNPJ", h["emit_CNPJ"]), Field("xNome", h["emit_xNome"]), Field("xFant", h["emit_xFant"]),
        Address("enderEmit", h, "emit_"),
        Field("IE", h["emit_IE"]), Field("IEST", h["emit_IEST"]), Field("IM", h["emit_IM"]),
        h["emit_IM"].Trim() == "" ? null : Field("CNAE", h["emit_CNAE"]), Field("CRT", h["emit_CRT"]));

    private static XElement Recipient(NfeRow h) => E("dest",
        TaxId(h["dest_CNPJ"], IsPerson(h["dest_Pessoa"])), Field("xNome", h["dest_xNome"]),
        Address("enderDest", h, "dest_"),
        Field("indIEDest", h["dest_indIEDest"]), Field("IE", h["dest_IE"]), Field("ISUF", h["dest_ISUF"]),
        Field("email", h["dest_email"]));

    // Only when it is delivered to someone other than the recipient.
    private static XElement? Delivery(NfeRow h) =>
        h.Raw("dest_CNPJ") is { } recipient && h.Raw("entr_CNPJ") is { } delivery && delivery.Trim() != ""
        && recipient.Trim() != delivery.Trim()
            ? E("entrega",
                Field("CNPJ", delivery),
                "xLgr nro xCpl xBairro cMun xMun UF".Split(' ').Select(tag => Field(tag, h["entr_" + tag])))
            : null;

    private static XElement Item(NfeRow h, NfeRow item, int number) => E("det",
        new XAttribute("nItem", number),
        Fields("prod", item, "det_",
            "cProd cEAN xProd NCM cest EXTIPI CFOP uCom qCom vUnCom vProd cEANTrib uTrib qTrib vUnTrib")
            is var product ? Product(product, item) : null,
        E("imposto",
            Field("vTotTrib", item["vTotTrib"]),
            Group("ICMS", Icms(item)),
            Ipi(item),
            Contribution(item, "PIS"),
            Contribution(item, "COFINS"),
            DestinationIcms(h, item),
            ReformTaxes(item)),
        Field("infAdProd", item["det_InfAdProd"]));

    private static XElement Product(XElement product, NfeRow item)
    {
        // The column is det_cest, the tag CEST.
        if (product.Element(Ns + "cest") is { } cest)
        {
            cest.Name = Ns + "CEST";
        }

        product.Add(
            NonZero("vFrete", item["det_vFrete"]), NonZero("vSeg", item["det_vSeg"]),
            NonZero("vDesc", item["det_vDesc"]), NonZero("vOutro", item["det_vOutro"]),
            Field("indTot", item["det_indTot"]), Field("xPed", item["det_xPed"]),
            Field("nItemPed", item["det_nItemPed"]));
        return product;
    }

    private static XElement? Icms(NfeRow item)
    {
        var code = item["ICMS_CST"].Trim();
        const string substitution = "modBCST pMVAST pRedBCST vBCST pICMSST vICMSST";
        var (name, tags) = code switch
        {
            "00" => ("ICMS00", "modBC vBC pICMS vICMS pFCP vFCP"),
            "10" => ("ICMS10", "modBC vBC pICMS vICMS " + substitution),
            "20" => ("ICMS20", "modBC pRedBC vBC pICMS vICMS pFCP vFCP"),
            "30" => ("ICMS30", substitution),
            "40" or "41" or "50" => ("ICMS40", ""),
            "51" => ("ICMS51", "modBC pRedBC vBC pICMS vICMS"),
            "60" => ("ICMS60", "vBCST vICMSST"),
            "70" => ("ICMS70", "modBC pRedBC vBC pICMS vICMS " + substitution),
            "90" => ("ICMS90", "modBC pRedBC vBC pICMS vICMS " + substitution),
            "101" => ("ICMSSN101", "pCredSN vCredICMSSN"),
            "102" or "103" or "300" or "400" => ("ICMSSN102", ""),
            "500" => ("ICMSSN500", ""),
            "900" => ("ICMSSN900", "modBC vBC pICMS vICMS " + substitution),
            _ => ("", ""),
        };
        if (name == "")
        {
            return null;
        }

        var values = tags.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(tag =>
            // The columns are named modBC in some places and ModBC in others; the lookup ignores case.
            Field(tag, item["ICMS_" + tag]));
        return E(name,
            Field("orig", item["ICMS_Origem"]), E(code.Length == 3 ? "CSOSN" : "CST", code), values);
    }

    private static XElement? Ipi(NfeRow item)
    {
        var code = item["IPI_CST"].Trim();
        if (code == "")
        {
            return null;
        }

        return E("IPI",
            Field("cEnq", item["IPI_cEnq"]),
            code is "00" or "49" or "50" or "99"
                ? E("IPITrib", E("CST", code), Field("vBC", item["IPI_vBC"]), Field("pIPI", item["IPI_pIPI"]),
                    Field("vIPI", item["IPI_vIPI"]))
                : E("IPINT", E("CST", code)));
    }

    // PIS and COFINS have the same shape.
    private static XElement? Contribution(NfeRow item, string tax)
    {
        var code = item[tax + "_CST"].Trim();
        return code == "" ? null : E(tax, code is "01" or "02"
            ? E(tax + "Aliq", E("CST", code), Field("vBC", item[tax + "_vBC"]),
                Field("p" + tax, item[$"{tax}_p{tax}"]), Field("v" + tax, item[$"{tax}_v{tax}"]))
            : E(tax + "NT", E("CST", code)));
    }

    private static XElement? DestinationIcms(NfeRow h, NfeRow item)
    {
        const string tags =
            "vBCUFDest vBCFCPUFDest pFCPUFDest pICMSUFDest pICMSInter pICMSInterPart vFCPUFDest vICMSUFDest vICMSUFRemet";
        var code = item["ICMS_CST"];
        if (code == "00" && MoneyText.TryParse(item["ICMS_vBCUFDest"], out var basis) && basis > 0)
        {
            return E("ICMSUFDest", tags.Split(' ').Select(tag =>
                Field(tag, item["ICMS_" + (tag == "vBCFCPUFDest" ? "vBCUFDest" : tag)])));
        }

        // The fixed figures of the text file for CST 50 sold to a final consumer in another state.
        return code == "50" && h["ide_idDest"] == "2" && h["ide_indFinal"] == "1" && h["dest_indIEDest"] == "9"
            ? E("ICMSUFDest", tags.Split(' ').Zip(
                ["0.00", "0.00", "2.00", "18.00", "12.00", "100.00", "0.00", "0.00", "0.00"],
                (tag, value) => E(tag, value)))
            : null;
    }

    private static XElement? ReformTaxes(NfeRow item)
    {
        if (item["IBSCBS_CST"].Trim() == "")
        {
            return null;
        }

        string Or(string column, string otherwise) => item[column].Trim() == "" ? otherwise : item[column];
        return E("IBSCBS",
            E("CST", item["IBSCBS_CST"]), Field("cClassTrib", item["IBSCBS_cClassTrib"]),
            E("gIBSCBS",
                Field("vBC", item["IBSCBS_vBC"]),
                E("gIBSUF", Field("pIBSUF", item["IBSCBS_pIBSUF"]), Field("vIBSUF", item["IBSCBS_vIBSUF"])),
                E("gIBSMun", E("pIBSMun", Or("IBSCBS_pIBSMun", "0.00")), E("vIBSMun", Or("IBSCBS_vIBSMun", "0.00"))),
                Field("vIBS", Or("IBSCBS_vIBS", item["IBSCBS_vIBSUF"])),
                E("gCBS", Field("pCBS", item["IBSCBS_pCBS"]), Field("vCBS", item["IBSCBS_vCBS"]))));
    }

    private static XElement Totals(NfeRow h)
    {
        XElement Value(string tag, string column) => E(tag, h[column].Trim() == "" ? "0.00" : h[column].Trim());
        XElement Zero(string tag) => E(tag, "0.00");

        return E("total",
            E("ICMSTot",
                Value("vBC", "total_vBC"), Value("vICMS", "total_vICMS"), Zero("vICMSDeson"),
                Value("vFCPUFDest", "total_vFCPUFDest"), Value("vICMSUFDest", "total_vICMSUFDest"),
                Value("vICMSUFRemet", "total_vICMSUFRemet"), Value("vFCP", "total_vFCP"), Value("vBCST", "total_vBCST"),
                Value("vST", "total_vICMSST"), Zero("vFCPST"), Zero("vFCPSTRet"), Value("vProd", "total_vProd"),
                Value("vFrete", "total_vFrete"), Value("vSeg", "total_vSeg"), Value("vDesc", "total_vDesc"),
                Zero("vII"), Value("vIPI", "total_vIPI"), Zero("vIPIDevol"), Value("vPIS", "total_vPIS"),
                Value("vCOFINS", "total_vCOFINS"), Value("vOutro", "total_vOutro"), Value("vNF", "total_vNF"),
                Value("vTotTrib", "total_vTotTrib")),
            E("IBSCBSTot",
                Value("vBCIBSCBS", "total_vBCIBSCBS"),
                E("gIBS",
                    E("gIBSUF", Value("vDif", "total_IBSUFvDif"), Value("vDevTrib", "total_IBSUFvDevTrib"),
                        Value("vIBSUF", "total_IBSUFvIBSUF")),
                    E("gIBSMun", Value("vDif", "total_IBSMunvDif"), Value("vDevTrib", "total_IBSMunvDevTrib"),
                        Value("vIBSMun", "total_IBSMunvIBSMun")),
                    Value("vIBS", "total_IBSvIBS"), Value("vCredPres", "total_IBSvCredPres"),
                    Value("vCredPresCondSus", "total_IBSvCredPresCondSus")),
                E("gCBS",
                    Value("vDif", "total_CBSvDif"), Value("vDevTrib", "total_CBSvDevTrib"),
                    Value("vCBS", "total_CBSvCBS"), Value("vCredPres", "total_CBSvCredPres"),
                    Value("vCredPresCondSus", "total_CBSvCredPresCondSus"))),
            Value("vNFTot", "total_vNF"));
    }

    private static XElement Transport(NfeRow h) => E("transp",
        E("modFrete", h["transp_ModFrete"].Trim()),
        Group("transporta",
            TaxId(h["transp_CNPJ"], IsPerson(h["transp_Pessoa"])), Field("xNome", h["transp_xNome"]),
            Field("IE", h["transp_IE"]), Field("xEnder", h["transp_xEnder"]), Field("xMun", h["transp_xMun"]),
            Field("UF", h["transp_UF"])),
        h["transp_VeicPlaca"].Trim() == "" ? null
            : E("veicTransp", Field("placa", h["transp_VeicPlaca"]), Field("UF", h["transp_VeicUF"])),
        Group("vol",
            Decimal("qVol", h["transp_qVol"], "0"), Field("esp", h["transp_esp"]), Field("marca", h["transp_marca"]),
            Field("nVol", h["transp_nVol"]), Decimal("pesoL", h["transp_PesoL"], "0.000"),
            Decimal("pesoB", h["transp_PesoB"], "0.000")));

    // The billing and payment groups, with the choices the text file makes by the first charge.
    private static IEnumerable<XElement> Billing(NfeDocument document)
    {
        var h = document.Header;
        if (h["impfatura"] != "1" || document.Charges.Count == 0)
        {
            yield break;
        }

        string Means(NfeRow charge)
        {
            var text = document.PaymentMeans.GetValueOrDefault(charge["cobr_TpDoc"], "").Trim();
            return text[..Math.Min(3, text.Length)].Trim();
        }

        XElement Payment(string indicator, string means, string value) =>
            E("detPag", Field("indPag", indicator), Field("tPag", means), E("vPag", value == "" ? "0.00" : value));

        var first = document.Charges[0];
        var indicator = h["ide_indPag"].Trim();
        if (Means(first) == "01")
        {
            yield return E("pag", Payment(indicator, "01", first["cobr_vDup"]));
        }
        else if (Means(first) == "90")
        {
            yield return E("pag", Payment("1", "90", ""));
        }
        else
        {
            var charges = document.Charges.Where(c => c["cobr_nDup"] != "").ToList();
            yield return E("cobr",
                first["cobr_nFat"] == "" ? null : E("fat",
                    Field("nFat", first["cobr_nFat"]), Field("vOrig", first["cobr_vOrig"]),
                    E("vDesc", first["cobr_vDesc"] == "" ? "0.00" : first["cobr_vDesc"]),
                    Field("vLiq", first["cobr_vLiq"])),
                document.Charges.Select((charge, i) => charge["cobr_nDup"] == "" ? null : E("dup",
                    E("nDup", (i + 1).ToString("000", CultureInfo.InvariantCulture)),
                    DateTime.TryParse(charge["cobr_dVenc"], CultureInfo.InvariantCulture, out var due)
                        ? E("dVenc", due.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)) : null,
                    Field("vDup", charge["cobr_vDup"]))));
            yield return E("pag", charges.Select(c =>
                Payment(indicator, Means(c), Means(c) == "90" ? "" : c["cobr_vDup"])));
        }
    }
}
