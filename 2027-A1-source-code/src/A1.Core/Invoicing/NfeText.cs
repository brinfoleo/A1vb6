using System.Globalization;

namespace A1.Core.Invoicing;

/// <summary>
/// The UniNFe text file for layout 4.00 with the tax reform, as written by the VB6
/// Exportar_NFe_v400_RT_TXT. Values are copied as stored, including the quirks of that routine,
/// because the file it produces is what UniNFe accepts today.
/// </summary>
public static class NfeText
{
    public static string FileName(NfeRow header)
    {
        var issued = DateTime.Parse(header["ide_dEmi"], CultureInfo.InvariantCulture);
        return $"{header["ide_nNF"]}_{header["emit_CNPJ"]}_{issued:dd_MM_yyyy}-nfe.txt";
    }

    public static IReadOnlyList<string> Lines(NfeDocument document)
    {
        var lines = new List<string>();
        var h = document.Header;

        // Each value followed by a bar, after the segment name.
        void Segment(string name, params string[] values) => lines.Add(name + "|" + string.Concat(values.Select(v => v + "|")));
        string[] Columns(NfeRow row, params string[] columns) => [.. columns.Select(c => row[c])];

        lines.Add("NOTAFISCAL|1");
        Segment("A", h["Versao"], "NFe" + h["idNFe"]);
        Header(lines, h, document.Settings);
        if (h.Raw("ide_refNFe") is { } referenced)
        {
            Segment("B13", referenced);
        }

        Segment("C",
        [
            .. Columns(h, "emit_xNome", "emit_xFant", "emit_IE", "emit_IEST", "emit_IM"),
            h["emit_IM"].Trim() == "" ? "" : h["emit_CNAE"],
            h["emit_CRT"],
        ]);
        Segment("C02", h["emit_CNPJ"]);
        Segment("C05", Columns(h, "emit_xLgr", "emit_nro", "emit_xcpl", "emit_Bairro", "emit_cMun", "emit_xMun",
            "emit_UF", "emit_CEP", "emit_cPais", "emit_xPais", "emit_fone"));
        Segment("E", [.. Columns(h, "dest_xNome", "dest_indIEDest", "dest_IE", "dest_ISUF"), "", h["dest_email"]]);
        Segment(IsPerson(h["dest_Pessoa"]) ? "E03" : "E02", h["dest_CNPJ"]);
        Segment("E05", Columns(h, "dest_xLgr", "dest_nro", "dest_xCpl", "dest_Bairro", "dest_cMun", "dest_xMun",
            "dest_UF", "dest_CEP", "dest_cPais", "dest_xPais", "dest_fone"));
        if (h.Raw("dest_CNPJ") is { } recipient && h.Raw("entr_CNPJ") is { } delivery && recipient.Trim() != delivery.Trim())
        {
            Segment("G", Columns(h, "entr_xLgr", "entr_nro", "entr_xCpl", "entr_xBairro", "entr_cMun", "entr_xMun",
                "entr_UF"));
            Segment("G02", delivery);
        }

        for (var i = 0; i < document.Items.Count; i++)
        {
            Item(lines, h, document.Items[i], i + 1);
        }

        Totals(lines, h);
        Transport(lines, h);
        Payments(lines, document);
        lines.Add($"Z||{h["InfAdic_InfCpl"]}|");
        return lines;
    }

    private static void Header(List<string> lines, NfeRow h, NfeSettings settings)
    {
        string Moment(string date, string time) =>
            $"{DateTime.Parse(h[date], CultureInfo.InvariantCulture):yyyy-MM-dd}T{Time(h[time])}{settings.TimeZone}";

        var contingency = settings.ContingencyDate == ""
            ? ""
            : $"{DateTime.Parse(settings.ContingencyDate, CultureInfo.GetCultureInfo("pt-BR")):yyyy-MM-dd}T{settings.ContingencyTime}";

        lines.Add("B|" + string.Concat(new[]
        {
            h["ide_cUF"], h["ide_cNF"], h["ide_NatOP"], h["ide_Mod"], h["ide_serie"],
            long.Parse(h["ide_nNF"].Trim(), CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture),
            Moment("ide_dEmi", "ide_hEmi"),
            h.Raw("ide_dSaiEnt") is null ? "" : Moment("ide_dSaiEnt", "ide_hSaiEnt"),
            h["ide_tpNF"], h["ide_idDest"], h["ide_cMunFG"], h["ide_tpImp"], h["ide_tpEmis"], h["ide_cDV"],
            h["ide_tpAmb"], h["ide_finNFe"], h["ide_indFinal"],
            // Presence indicator and intermediary, fixed by the VB6 routine.
            "3", "0",
            h["ide_procEmi"], h["ide_VerProc"], contingency, settings.ContingencyReason,
        }.Select(v => v + "|")));
    }

    private static void Item(List<string> lines, NfeRow h, NfeRow item, int number)
    {
        void Segment(string name, params string[] values) => lines.Add(name + "|" + string.Concat(values.Select(v => v + "|")));
        string[] Columns(params string[] columns) => [.. columns.Select(c => item[c])];

        // NULL and empty extra information give different lines in VB6.
        var extra = item.Raw("det_InfAdProd");
        lines.Add($"H|{number}|" + (extra is null ? "|" : extra.Trim() == "" ? "" : extra + "|"));
        Segment("I",
        [
            .. Columns("det_cProd", "det_cEAN", "det_xProd", "det_NCM"), "",
            item["det_cest"], "", "", "",
            .. Columns("det_EXTIPI", "det_CFOP", "det_uCom", "det_qCom", "det_vUnCom", "det_vProd", "det_cEANTrib",
                "det_uTrib", "det_qTrib", "det_vUnTrib", "det_vFrete", "det_vSeg", "det_vDesc", "det_vOutro",
                "det_indTot", "det_xPed", "det_nItemPed"),
            "",
        ]);
        lines.Add("M|" + item["vTotTrib"]);
        lines.Add("N|");
        Icms(lines, h, item);

        lines.Add($"O||||{item["IPI_cEnq"]}|");
        Segment("O07", Columns("IPI_CST", "IPI_vIPI"));
        Segment("O10", Columns("IPI_vBC", "IPI_pIPI"));

        lines.Add("Q|");
        if (item["PIS_CST"] is "01" or "02")
        {
            Segment("Q02", Columns("PIS_CST", "PIS_vBC", "PIS_pPIS", "PIS_vPIS"));
        }
        else
        {
            Segment("Q04", Columns("PIS_CST"));
        }

        lines.Add("S|");
        if (item["COFINS_CST"] is "01" or "02")
        {
            Segment("S02", Columns("COFINS_CST", "COFINS_vBC", "COFINS_pCOFINS", "COFINS_vCOFINS"));
        }
        else
        {
            Segment("S04", Columns("COFINS_CST"));
        }

        Segment("UB12", Columns("IBSCBS_CST", "IBSCBS_cClassTrib"));
        string Or(string column, string otherwise) => item[column].Trim() == "" ? otherwise : item[column];
        Segment("UB15", item["IBSCBS_vBC"], Or("IBSCBS_vIBS", item["IBSCBS_vIBSUF"]));
        lines.Add($"UB17|{item["IBSCBS_pIBSUF"]}||||||{item["IBSCBS_vIBSUF"]}|");
        lines.Add($"UB36|{Or("IBSCBS_pIBSMun", "0.00")}||||||{Or("IBSCBS_vIBSMun", "0.00")}|");
        lines.Add($"UB55|{item["IBSCBS_pCBS"]}||||||{item["IBSCBS_vCBS"]}|");
    }

    private static void Icms(List<string> lines, NfeRow h, NfeRow item)
    {
        void Segment(string name, params string[] columns) =>
            lines.Add(name + "|" + string.Concat(columns.Select(c => item[c] + "|")));
        string[] origin = ["ICMS_Origem", "ICMS_CST"];
        string[] substitution = ["ICMS_ModBCST", "ICMS_pMVAST", "ICMS_pRedBCST", "ICMS_vBCST", "ICMS_pICMSST", "ICMS_vICMSST"];
        var code = item["ICMS_CST"];
        string Prefix() => $"{item["ICMS_Origem"]}|{code}|";

        switch (code)
        {
            case "00":
                Segment("N02", [.. origin, "ICMS_ModBC", "ICMS_vBC", "ICMS_pICMS", "ICMS_vICMS", "ICMS_pFCP", "ICMS_vFCP"]);
                if (decimal.TryParse(item["ICMS_vBCUFDest"], NumberStyles.Number, CultureInfo.InvariantCulture, out var basis)
                    && basis > 0)
                {
                    Segment("NA", "ICMS_vBCUFDest", "ICMS_vBCUFDest", "ICMS_pFCPUFDest", "ICMS_pICMSUFDest",
                        "ICMS_pICMSInter", "ICMS_pICMSInterPart", "ICMS_vFCPUFDest", "ICMS_vICMSUFDest",
                        "ICMS_vICMSUFRemet");
                }

                break;
            case "10":
                Segment("N03", [.. origin, "ICMS_ModBC", "ICMS_vBC", "ICMS_pICMS", "ICMS_vICMS", .. substitution]);
                break;
            case "20":
                lines.Add("N04|" + string.Concat(new[]
                {
                    "ICMS_Origem", "ICMS_CST", "ICMS_ModBC", "ICMS_pRedBC", "ICMS_vBC", "ICMS_pICMS", "ICMS_vICMS",
                    "ICMS_vBC", "ICMS_pFCP", "ICMS_vFCP",
                }.Select(c => item[c] + "|")) + "||");
                break;
            case "30":
                Segment("N05", [.. origin, .. substitution]);
                break;
            case "40" or "41":
                Segment("N06", [.. origin, "ICMS_vICMS", "ICMS_MotDesICMS"]);
                break;
            case "50":
                Segment("N06", origin);
                if (h["ide_idDest"] == "2" && h["ide_indFinal"] == "1" && h["dest_indIEDest"] == "9")
                {
                    lines.Add("NA|0.00|0.00|2.00|18.00|12.00|100.00|0.00|0.00|0.00|");
                }

                break;
            case "51":
                Segment("N07", [.. origin, "ICMS_ModBC", "ICMS_pRedBC", "ICMS_vBC", "ICMS_pICMS", "ICMS_vICMS"]);
                break;
            case "60":
                lines.Add($"N08|{Prefix()}{item["ICMS_vBCST"]}|{item["ICMS_vICMSST"]}|0.00|0.00|0.00|0.00|0.00|0.00|0.00|0.00|");
                break;
            case "70" or "90":
                Segment(code == "70" ? "N09" : "N10",
                    [.. origin, "ICMS_ModBC", "ICMS_pRedBC", "ICMS_vBC", "ICMS_pICMS", "ICMS_vICMS", .. substitution]);
                break;
            case "101":
                Segment("N10c", [.. origin, "ICMS_pCredSN", "ICMS_vCredICMSSN"]);
                break;
            case "102" or "103" or "300" or "400":
                lines.Add($"N10d|{Prefix()}0.00|0.00|0.00|");
                break;
            case "500":
                lines.Add($"N10g|{Prefix()}{item["ICMS_ModBC"]}|0.00|0.00|0|0.00|0.00|0.00|");
                break;
            case "900":
                lines.Add($"N10h|{Prefix()}{item["ICMS_ModBC"]}|{item["ICMS_vBC"]}||{item["ICMS_pICMS"]}|{item["ICMS_vICMS"]}|0|0|0|"
                    + $"{item["ICMS_vBCST"]}|{item["ICMS_pICMSST"]}|{item["ICMS_vICMSST"]}|");
                break;
        }
    }

    private static void Totals(List<string> lines, NfeRow h)
    {
        // A NULL value loses its bar in VB6; kept so that both files are the same.
        string Optional(string column) => h.Raw(column) is { } value ? value + "|" : "0.00";
        string Bar(string value) => value + "|";

        lines.Add("W|");
        lines.Add("W02|" + Bar(h["total_vBC"]) + Bar(h["total_vICMS"]) + Bar("0.00") + Bar(h["total_vFCP"])
            + Optional("total_vFCPUFDest") + Optional("total_vICMSUFDest") + Optional("total_vICMSUFRemet")
            + Bar(h["total_vBCST"]) + Bar(h["total_vICMSST"]) + Bar("0.00") + Bar("0.00") + Bar(h["total_vProd"])
            + Bar(h["total_vFrete"]) + Bar(h["total_vSeg"]) + Bar(h["total_vDesc"]) + Bar("0.00") + Bar(h["total_vIPI"])
            + Bar("0.00") + Bar(h["total_vPIS"]) + Bar(h["total_vCOFINS"]) + Bar(h["total_vOutro"]) + Bar(h["total_vNF"])
            + Bar(h["total_vTotTrib"]));
        lines.Add("W34|" + h["total_vBCIBSCBS"]);
        lines.Add($"W36|{h["total_IBSvIBS"]}|{h["total_IBSvCredPres"]}|{h["total_IBSvCredPresCondSus"]}|");
        lines.Add($"W37|{h["total_IBSUFvDif"]}|{h["total_IBSUFvDevTrib"]}|{h["total_IBSUFvIBSUF"]}|");
        lines.Add($"W42|{h["total_IBSMunvDif"]}|{h["total_IBSMunvDevTrib"]}|{h["total_IBSMunvIBSMun"]}|");
        lines.Add($"W50|{h["total_CBSvDif"]}|{h["total_CBSvDevTrib"]}|{h["total_CBSvCBS"]}|{h["total_CBSvCredPres"]}|"
            + $"{h["total_CBSvCredPresCondSus"]}|");
        lines.Add($"W60|{h["total_vNF"]}|");
    }

    private static void Transport(List<string> lines, NfeRow h)
    {
        lines.Add($"X|{h["transp_ModFrete"]}|");
        lines.Add($"X03|{h["transp_xNome"]}|{h["transp_IE"]}|{h["transp_xEnder"]}|{h["transp_xMun"]}|{h["transp_UF"]}|");
        lines.Add($"{(IsPerson(h["transp_Pessoa"]) ? "X05" : "X04")}|{h["transp_CNPJ"]}|");
        if (h["transp_VeicPlaca"] != "")
        {
            lines.Add($"X18|{h["transp_VeicPlaca"]}|{h["transp_VeicUF"]}||");
        }

        lines.Add($"X26|{h["transp_qVol"]}|{h["transp_esp"]}|{h["transp_marca"]}|{h["transp_nVol"]}|"
            + $"{h["transp_PesoL"]}|{h["transp_PesoB"]}|");
    }

    private static void Payments(List<string> lines, NfeDocument document)
    {
        var h = document.Header;
        if (h["impfatura"] != "1")
        {
            return;
        }

        string Means(NfeRow charge) => document.PaymentMeans.GetValueOrDefault(charge["cobr_TpDoc"], "").Trim() is var m
            ? m[..Math.Min(3, m.Length)].Trim()
            : "";

        var first = document.Charges[0];
        var means = Means(first);
        var indicator = h["ide_indPag"].Trim();
        lines.Add("Y|");
        if (means == "01")
        {
            lines.Add($"YA|{indicator}|{means}||{first["cobr_vDup"]}|||||");
        }
        else if (means == "90")
        {
            lines.Add($"YA|1|{means}|||||||");
        }
        else
        {
            if (first["cobr_nFat"] != "")
            {
                var discount = first["cobr_vDesc"] == "" ? "0.00" : first["cobr_vDesc"];
                lines.Add($"Y02|{first["cobr_nFat"]}|{first["cobr_vOrig"]}|{discount}|{first["cobr_vLiq"]}|");
            }

            for (var i = 0; i < document.Charges.Count; i++)
            {
                var charge = document.Charges[i];
                if (charge["cobr_nDup"] == "")
                {
                    continue;
                }

                var each = Means(charge);
                var due = DateTime.Parse(charge["cobr_dVenc"], CultureInfo.InvariantCulture);
                lines.Add($"Y07|{i + 1:000}|{due:yyyy-MM-dd}|{charge["cobr_vDup"]}|");
                lines.Add($"YA|{indicator}|{each}||{(each == "90" ? "0.00" : charge["cobr_vDup"])}|||||");
            }
        }
    }

    private static bool IsPerson(string kind) => kind.Trim().Equals("FISICA", StringComparison.OrdinalIgnoreCase);

    private static string Time(string value) =>
        TimeSpan.TryParse(value, CultureInfo.InvariantCulture, out var time) ? time.ToString(@"hh\:mm\:ss") : value;
}
