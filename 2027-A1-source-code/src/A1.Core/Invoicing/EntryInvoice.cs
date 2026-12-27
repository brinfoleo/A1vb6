using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using A1.Core.Customers;

namespace A1.Core.Invoicing;

/// <summary>A purchase invoice line: the columns read from the XML and how it enters the stock.</summary>
public sealed class EntryItem
{
    public required IReadOnlyDictionary<string, string> Columns { get; init; }
    public int ProductId { get; set; }
    public decimal StockQuantity { get; set; }
    public decimal StockUnitValue { get; set; }
}

public sealed record EntryCharge(
    string Number, DateOnly Due, decimal Value, int CostCentreId, int DocumentTypeId, int ChartId);

/// <summary>A supplier's NF-e (table faturamentonfeentrada).</summary>
public sealed class EntryInvoice
{
    public required string AccessKey { get; init; }
    public required Dictionary<string, string> Header { get; init; }
    public required IReadOnlyList<EntryItem> Items { get; init; }
    public required List<EntryCharge> Charges { get; init; }
    public required string Xml { get; init; }

    public string this[string column] => Header.GetValueOrDefault(column) ?? "";

    public DateOnly Issued => DateOnly.Parse(this["ide_dEmi"], CultureInfo.InvariantCulture);

    public static EntryInvoice Parse(string xml)
    {
        XDocument document;
        try
        {
            using var reader = XmlReader.Create(
                new StringReader(xml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            document = XDocument.Load(reader);
        }
        catch (XmlException)
        {
            throw new IssueException("Arquivo XML inválido.");
        }

        var info = document.Descendants().FirstOrDefault(e => e.Name.LocalName == "infNFe")
            ?? throw new IssueException("O arquivo não é uma NF-e.");
        static XElement? Child(XElement? parent, string name) =>
            parent?.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        static string Value(XElement? parent, string name) => Child(parent, name)?.Value.Trim() ?? "";
        static decimal Number(string value) =>
            decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
        static string Day(string value) => value.Length >= 10 ? value[..10] : "";

        var ide = Child(info, "ide");
        var emit = Child(info, "emit");
        var dest = Child(info, "dest");
        var transport = Child(info, "transp");
        var carrier = Child(transport, "transporta");
        var volume = Child(transport, "vol");
        var totals = Child(Child(info, "total"), "ICMSTot");
        var key = new string([.. (info.Attribute("Id")?.Value ?? "").Where(char.IsAsciiDigit)]);
        if (key.Length != 44)
        {
            throw new IssueException("Chave de acesso da NF-e não encontrada.");
        }

        var header = new Dictionary<string, string>
        {
            ["Versao"] = info.Attribute("versao")?.Value ?? "",
            ["nProt"] = document.Descendants().FirstOrDefault(e => e.Name.LocalName == "nProt")?.Value ?? "",
        };
        foreach (var name in new[]
        {
            "cUF", "cNF", "natOp", "indPag", "mod", "serie", "nNF", "tpNF", "cMunFG", "tpImp", "tpEmis", "cDV", "tpAmb",
            "finNFe", "procEmi", "verProc",
        })
        {
            header["ide_" + name] = Value(ide, name);
        }

        header["ide_dEmi"] = Day(Value(ide, "dhEmi") is { Length: > 0 } issued ? issued : Value(ide, "dEmi"));
        header["ide_dSaiEnt"] = Day(Value(ide, "dhSaiEnt") is { Length: > 0 } left ? left : Value(ide, "dSaiEnt"));
        if (header["ide_dEmi"] == "" || header["ide_nNF"] == "")
        {
            throw new IssueException("NF-e sem número ou data de emissão.");
        }

        void Party(string prefix, XElement? party, string addressName, IEnumerable<string> extra)
        {
            var address = Child(party, addressName);
            header[prefix + "CNPJ"] = Value(party, "CNPJ") is { Length: > 0 } company ? company : Value(party, "CPF");
            header[prefix + "xNome"] = Value(party, "xNome");
            header[prefix + "xFant"] = Value(party, "xFant");
            foreach (var name in new[] { "xLgr", "nro", "xCpl", "cMun", "xMun", "UF", "CEP", "cPais", "xPais", "fone" })
            {
                header[prefix + name] = Value(address, name);
            }

            header[prefix + "Bairro"] = Value(address, "xBairro");
            foreach (var name in extra)
            {
                header[prefix + name] = Value(party, name);
            }
        }

        Party("emit_", emit, "enderEmit", ["IE", "IEST", "IM", "CNAE", "CRT"]);
        Party("dest_", dest, "enderDest", ["IE"]);
        header["transp_modFrete"] = Value(transport, "modFrete");
        header["transp_CNPJ"] = Value(carrier, "CNPJ");
        foreach (var name in new[] { "xNome", "IE", "xEnder", "xMun", "UF" })
        {
            header["transp_" + name] = Value(carrier, name);
        }

        foreach (var name in new[] { "qVol", "esp", "marca", "nVol", "pesoL", "pesoB" })
        {
            header["transp_" + name] = Value(volume, name);
        }

        foreach (var (column, tag) in new[]
        {
            ("vBC", "vBC"), ("vICMS", "vICMS"), ("vBCST", "vBCST"), ("vICMSST", "vST"), ("vProd", "vProd"),
            ("vFrete", "vFrete"), ("vSeg", "vSeg"), ("vDesc", "vDesc"), ("vOutro", "vOutro"), ("vIPI", "vIPI"),
            ("vPIS", "vPIS"), ("vCOFINS", "vCOFINS"), ("vNF", "vNF"),
        })
        {
            header["total_" + column] = Value(totals, tag) is { Length: > 0 } total ? total : "0.00";
        }

        header["infAdic_infCpl"] = Value(Child(info, "infAdic"), "infCpl");

        var items = info.Elements().Where(e => e.Name.LocalName == "det").Select(detail =>
        {
            var product = Child(detail, "prod");
            var tax = Child(detail, "imposto");
            var columns = new Dictionary<string, string>();
            foreach (var name in new[]
            {
                "cProd", "cEAN", "xProd", "EXTIPI", "NCM", "CFOP", "uCom", "qCom", "vUnCom", "vProd", "cEANTrib",
                "uTrib", "qTrib", "vUnTrib", "vFrete", "vSeg", "vDesc", "vOutro", "indTot", "xPed", "nItemPed",
            })
            {
                columns["det_" + name] = Value(product, name);
            }

            void Tax(string prefix, XElement? group, params (string Column, string Tag)[] tags)
            {
                foreach (var (column, tag) in tags)
                {
                    columns[prefix + column] = Value(group, tag);
                }
            }

            // ICMS holds one element named after the tax situation (ICMS00, ICMSSN101 and so on).
            var icms = Child(tax, "ICMS")?.Elements().FirstOrDefault();
            Tax("ICMS_", icms, ("origem", "orig"), ("CST", "CST"), ("modBC", "modBC"), ("pRedBC", "pRedBC"),
                ("vBC", "vBC"), ("pICMS", "pICMS"), ("vICMS", "vICMS"), ("modBCST", "modBCST"), ("pMVAST", "pMVAST"),
                ("pRedBCST", "pRedBCST"), ("vBCST", "vBCST"), ("pICMSST", "pICMSST"), ("vICMSST", "vICMSST"),
                ("CSOSN", "CSOSN"), ("pCredSN", "pCredSN"), ("vCredICMSSN", "vCredICMSSN"));
            var ipi = Child(tax, "IPI");
            columns["IPI_cEnq"] = Value(ipi, "cEnq");
            var ipiValues = Child(ipi, "IPITrib") ?? Child(ipi, "IPINT");
            Tax("IPI_", ipiValues, ("CST", "CST"), ("vBC", "vBC"), ("pIPI", "pIPI"), ("vIPI", "vIPI"));
            foreach (var name in new[] { "PIS", "COFINS" })
            {
                Tax(name + "_", Child(tax, name)?.Elements().FirstOrDefault(),
                    ("CST", "CST"), ("vBC", "vBC"), ("p" + name, "p" + name), ("v" + name, "v" + name));
            }

            return new EntryItem
            {
                Columns = columns,
                StockQuantity = Number(columns["det_qCom"]),
                StockUnitValue = Number(columns["det_vUnCom"]),
            };
        }).ToList();
        if (items.Count == 0)
        {
            throw new IssueException("NF-e sem itens.");
        }

        var billing = Child(info, "cobr");
        var invoice = Child(billing, "fat");
        foreach (var name in new[] { "nFat", "vOrig", "vDesc", "vLiq" })
        {
            header["cobr_" + name] = Value(invoice, name);
        }

        var charges = billing?.Elements().Where(e => e.Name.LocalName == "dup")
            .Select(d => new EntryCharge(
                Value(d, "nDup"),
                DateOnly.TryParse(Value(d, "dVenc"), CultureInfo.InvariantCulture, out var due)
                    ? due : DateOnly.Parse(header["ide_dEmi"], CultureInfo.InvariantCulture),
                Number(Value(d, "vDup")), 0, 0, 0))
            .ToList() ?? [];

        return new EntryInvoice { AccessKey = key, Header = header, Items = items, Charges = charges, Xml = xml };
    }
}

public sealed record EntrySummary(int Id, string Number, string Issued, string Supplier, string Total);

public sealed record EntryOptions(bool Stock, bool Financial, bool Fiscal, bool Return);

public sealed record EntryDefaults(int CostCentreId, int DocumentTypeId, int ChartId);

public interface IEntryRepository
{
    IReadOnlyList<EntrySummary> Latest(int limit);

    /// <summary>The supplier registered with that tax number; 0 when there is none.</summary>
    int SupplierId(string taxId);

    /// <summary>The product last linked to that supplier code; 0 when there is none.</summary>
    int ProductFor(string supplierTaxId, string supplierCode);

    string CompanyTaxId();

    EntryDefaults Defaults();

    IReadOnlyList<LookupItem> CostCentres();

    int Save(EntryInvoice invoice, int supplierId, EntryOptions options);

    void Delete(int id);
}
