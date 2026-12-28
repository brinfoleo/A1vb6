using System.Globalization;
using A1.Core.Sales;
using A1.Core.Stock;

namespace A1.Core.Invoicing;

/// <summary>Builds an invoice from a pre-sale, as the VB6 formFaturamentoNFe does.</summary>
public static class NfeIssueRules
{
    public const string ProgramVersion = "NET 1.0.0";

    private sealed class Line
    {
        public required NfeRow Source;
        public required NfeRow Product;
        public int ProductId;
        public string Code = "", Description = "", Ncm = "", Cfop = "", Unit = "", Cest = "", Info = "";
        public string Quantity = "", UnitPrice = "", Value = "", Freight = "0.00", Discount = "", CountsInTotal = "1";
        public string Origin = "", Cst = "", BaseMode = "", Base = "0.00", Rate = "", Icms = "0.00";
        public string StModeBase = "0", Mva = "0", StReduction = "0.00", StBase = "", StRate = "0.00", StValue = "";
        public string CreditRate = "0.00", Credit = "0.00", FcpRate = "", Fcp = "";
        public string[] Difal = ["0", "0", "0", "0", "0", "0", "0", "0"];
        public string IpiClass = "", IpiCst = "", IpiBase = "", IpiRate = "", Ipi = "";
        public string PisCst = "", PisBase = "", PisRate = "", Pis = "";
        public string CofinsCst = "", CofinsBase = "", CofinsRate = "", Cofins = "";
        public string IbsBase = "", IbsStateRate = "", IbsState = "", IbsCityRate = "", IbsCity = "", Ibs = "";
        public string Cbs = "", CbsRate = "";
        public string Taxes = "0.00", CommissionRate = "0.000", Commission = "0.00";
        public string StockUnit = "", StockQuantity = "", StockUnitPrice = "";
    }

    private sealed class Context
    {
        public required IssueSource Source;
        public required IssueRequest Request;
        public required IIssueQuestions Questions;
        public readonly List<string> Log = [];
        public string Notes = "";
        public string CompanyUf = "", RecipientUf = "", RecipientIe = "", FinalConsumer = "0", RecipientIeKind = "";
        public string ReductionMessage = "";
        public bool Consumption;
        public decimal CreditRate;
    }

    public static IssueDraft Build(IssueSource source, IssueRequest request, IIssueQuestions questions)
    {
        var (sale, customer, company, type, config) =
            (source.PreSale, source.Customer, source.Company, source.InvoiceType, source.Config);

        var context = new Context
        {
            Source = source,
            Request = request,
            Questions = questions,
            Notes = request.Notes,
            CompanyUf = company["UF"],
            RecipientUf = customer["UF"],
            RecipientIe = Strip(customer["IE"]),
            Consumption = sale["bcICMS"] == "1",
        };

        if (customer["emailnfe"].Trim() == "" &&
            !questions.Confirm("E-mail para envio do XML não encontrado. Deseja continuar assim mesmo?"))
        {
            throw new IssueException("Emissão cancelada: cliente sem e-mail para o XML.");
        }

        context.FinalConsumer = context.Consumption ? "1" : "0";
        context.RecipientIeKind = context.RecipientIe.Trim() == ""
            ? context.Consumption ? "9" : "2"
            : "1";

        var lines = source.PreSaleItems.Select((row, i) => ReadLine(context, row, i)).ToList();
        if (lines.Count == 0)
        {
            throw new IssueException("A pré-venda não tem itens.");
        }

        var seller = source.SalesRep;
        foreach (var line in lines)
        {
            Commission(context, line, seller);
        }

        for (var i = 0; i < lines.Count; i++)
        {
            Icms(context, lines[i], i);
        }

        foreach (var line in lines)
        {
            PisAndCofins(line);
        }

        var ibs = IbsAndCbs(lines, IbsCbsRates.From(context.Source.Company));
        foreach (var line in lines)
        {
            line.Taxes = F(N(line.Icms) + N(line.Ipi) + N(line.Pis) + N(line.Cofins), 2);
        }

        lines[0].Freight = F(N(sale["Frete"]), 2);

        var number = request.Number.ToString("000000000", CultureInfo.InvariantCulture);
        var charges = Charges(context, number);
        var transport = Transport(context);

        // Totals as first worked out; the invoice type may then hide some of them.
        var goods = F(N(sale["VlMercadoria"]), 2);
        var freight = F(N(sale["Frete"]), 2);
        var insurance = F(N(sale["Seguro"]), 2);
        var discount = F(N(sale["Desconto"]), 2);
        var other = F(N(sale["Outros"]), 2);
        var counted = lines.Where(l => l.CountsInTotal == "1").ToList();
        var icmsBefore = Sum(lines, l => l.Icms);
        var ipiBefore = Sum(counted, l => l.Ipi);
        var stBefore = Sum(lines, l => l.StValue);
        var pis = Sum(lines, l => l.Pis);
        var cofins = Sum(lines, l => l.Cofins);
        var total = N(goods) + N(freight) + ipiBefore + N(insurance) + N(other) + stBefore - N(discount);
        var taxes = icmsBefore + ipiBefore + pis + cofins;
        var credit = Sum(lines, l => l.Credit);
        var fcp = Sum(lines, l => l.Fcp);

        if (credit != 0)
        {
            context.Notes +=
                " [PERMITE O APROVEITAMENTO DO CRÉDITO DE ICMS NO VALOR DE R$" + F(credit, 2) +
                " CORRESPONDENTE À ALÍQUOTA DE " + F(context.CreditRate, 2) + " %, NOS TERMOS DO ARTIGO 23 DA LC 123.]";
        }

        if (fcp != 0)
        {
            context.Notes += " [Total do vFCP: " + Currency(fcp) + "]";
        }

        var reference = Reference(context);
        var notes = context.Notes.Trim();
        if (config["InserirNomeVendXML"] == "1")
        {
            var name = seller?["xNome"].Split(' ')[0] ?? "";
            notes = $"{notes}[Vend.:{name}] {context.ReductionMessage}".Trim();
        }

        foreach (var line in lines)
        {
            ApplyType(context, line);
        }

        SettleCharges(charges, type["ImpvTotalNota"] == "0" ? 0 : total);
        VolumeRules(context, transport);

        decimal Shown(string flag, decimal value) => type[flag] == "0" ? 0 : value;
        var accessKey = AccessKey(context, number, out var code);
        var header = new List<Field>();
        void Text(string column, string value) => header.Add(new Field(column, value));
        void Numeric(string column, string value) => header.Add(new Field(column, value, FieldKind.Number));
        void Date(string column, string value) => header.Add(new Field(column, value, FieldKind.Date));
        var exit = type["ImprDataSaida"] != "0";

        Numeric("MovFisco", type["MovFisco"]);
        Numeric("movfinanceiro", type["MovContasPR"]);
        Numeric("enviorf", type["EnvioRF"]);
        Numeric("impfatura", type["ImprCampoFatura"]);
        Text("IdNFe", accessKey);
        Text("Versao", "4.00");
        Text("ide_cUF", source.CompanyState["codUF"]);
        Text("ide_cNF", code);
        Text("ide_natOp", type["Naturezaoperacao"]);
        Text("ide_indPag", "1");
        Text("ide_mod", type["Modelo"]);
        Text("ide_Serie", type["Serie"]);
        Text("ide_nNF", number);
        Date("ide_dEmi", Iso(request.IssueDate));
        Text("ide_hEmi", request.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture));
        Date("ide_dSaiEnt", exit ? Iso(request.ExitDate) : "");
        Text("ide_hSaiEnt", exit ? request.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) : "");
        Text("ide_tpNf", type["TipoNota"]);
        Numeric("ide_idDest", context.CompanyUf == context.RecipientUf ? "1" : "2");
        Text("ide_cMunFG", source.CompanyCityCode);
        Text("ide_refNFe", reference);
        Text("ide_tpImp", "1");
        Text("ide_tpEmis", config["TipoEmissao"]);
        Text("ide_cDV", accessKey[^1..]);
        Text("ide_tpAmb", config["Ambiente"]);
        Text("ide_finNFe", type["Finalidade"]);
        Numeric("ide_indFinal", context.FinalConsumer);
        Numeric("ide_indPres", "1");
        Text("ide_procEmi", "0");
        Text("ide_verProc", ProgramVersion);

        Numeric("emit_id", company["Id"]);
        Text("emit_CNPJ", Strip(company["CNPJ"]));
        Text("emit_xNome", company["Nome"]);
        Text("emit_xFant", company["Fant"]);
        Text("emit_xlgr", company["lgr"]);
        Text("emit_nro", company["nro"]);
        Text("emit_xCpl", company["cpl"]);
        Text("emit_Bairro", company["bairro"]);
        Text("emit_cMun", source.CompanyCityCode);
        Text("emit_xMun", company["mun"]);
        Text("emit_UF", context.CompanyUf);
        Text("emit_CEP", company["cep"]);
        Text("emit_cPais", source.CountryCode);
        Text("emit_xPais", company["pais"]);
        Text("emit_fone", Strip(company["fone"]));
        Text("emit_IE", Strip(company["ie"]));
        Text("emit_IEST", Strip(company["iest"]));
        Text("emit_IM", Strip(company["im"]));
        Text("emit_CNAE", Strip(company["cnae"]));
        Text("emit_CRT", company["RegimeTrib"]);

        Numeric("dest_idDest", customer["Id"]);
        Text("dest_pessoa", customer["pessoa"]);
        Text("dest_CNPJ", Strip(customer["doc"]));
        Text("dest_xNome", RecipientName(context));
        Text("dest_xFant", customer["fant"]);
        Text("dest_xlgr", customer["xlgr"]);
        Text("dest_nro", customer["nro"]);
        Text("dest_xCpl", customer["xcpl"]);
        Text("dest_Bairro", customer["xbairro"]);
        Text("dest_cMun", source.RecipientCityCode);
        Text("dest_xMun", customer["xmun"]);
        Text("dest_UF", context.RecipientUf);
        Text("dest_CEP", Strip(customer["cep"]));
        Text("dest_cPais", source.CountryCode);
        Text("dest_xPais", company["pais"]);
        Text("dest_fone", Strip(customer["fone"]));
        Text("dest_IE", context.RecipientIe);
        Numeric("dest_indIEDest", context.RecipientIeKind);

        var delivery = customer["entrega"].Trim() == "1";
        string Entry(string column) => delivery ? customer[column] : "";
        Text("entr_CNPJ", Entry("entregaDoc"));
        Text("entr_xLgr", Entry("entregalgr"));
        Text("entr_nro", Entry("entreganro"));
        Text("entr_xCpl", Entry("entregacpl"));
        Text("entr_xBairro", Entry("entregabairro"));
        Text("entr_cMun", delivery ? source.DeliveryCityCode : "");
        Text("entr_xMun", Entry("entregamun"));
        Text("entr_UF", Entry("entregauf"));

        Text("infAdic_infCpl", notes);
        foreach (var (column, value) in transport)
        {
            Text(column, value);
        }

        Text("total_vBC", F(Shown("ImpBCICMS", Sum(lines, l => l.Base)), 2));
        Text("total_vICMS", F(Shown("ImpvICMS", Sum(lines, l => l.Icms)), 2));
        Text("total_vFCP", F(fcp, 2));
        Text("total_vBCST", F(Shown("ImpBCICMSST", Sum(lines, l => l.StBase)), 2));
        Text("total_vFCPUFDest", F(Sum(lines, l => l.Difal[5]), 2));
        Text("total_vICMSUFDest", F(Sum(lines, l => l.Difal[6]), 2));
        Text("total_vICMSUFRemet", F(Sum(lines, l => l.Difal[7]), 2));
        Text("total_vICMSST", F(Shown("ImpvICMSST", Sum(lines, l => l.StValue)), 2));
        Text("total_vCredICMSSN", F(credit, 2));
        Text("total_vProd", F(Shown("ImpvTotalProduto", N(goods)), 2));
        Text("total_vFrete", F(Shown("ImpvFrete", N(freight)), 2));
        Text("total_vSeg", F(Shown("ImpvSeguro", N(insurance)), 2));
        Text("total_vDesc", F(Shown("ImpvDesconto", N(discount)), 2));
        Text("total_vOutro", F(Shown("ImpvOutrasDesp", N(other)), 2));
        Text("total_vIPI", F(Shown("ImpvIPI", Sum(counted, l => l.Ipi)), 2));
        Text("total_vPIS", F(pis, 2));
        Text("total_vCOFINS", F(cofins, 2));
        Text("total_vNF", F(Shown("ImpvTotalNota", total), 2));
        Text("total_vTotTrib", F(taxes, 2));
        Text("total_vBCIBSCBS", F(ibs.Base, 2));
        Text("total_IBSUFvDif", "0.00");
        Text("total_IBSUFvDevTrib", "0.00");
        Text("total_IBSUFvIBSUF", F(ibs.State, 2));
        Text("total_IBSMunvDif", "0.00");
        Text("total_IBSMunvDevTrib", "0.00");
        Text("total_IBSMunvIBSMun", F(ibs.City, 2));
        Text("total_IBSvIBS", F(ibs.State + ibs.City, 2));
        Text("total_IBSvCredPres", "0.00");
        Text("total_IBSvCredPresCondSus", "0.00");
        Text("total_CBSvDif", "0.00");
        Text("total_CBSvDevTrib", "0.00");
        Text("total_CBSvCBS", F(ibs.Cbs, 2));
        Text("total_CBSvCredPres", "0.00");
        Text("total_CBSvCredPresCondSus", "0.00");
        Numeric("ger_Vendedor", SalesRepId(customer, sale));
        Numeric("ger_idPV", sale["Id"]);

        return new IssueDraft(
            accessKey, number, header,
            [.. lines.Select(l => Item(accessKey, l))],
            [.. charges.Select(c => Charge(context, accessKey, c))],
            context.Log);
    }

    /// <summary>The seller: the customer's own, or else the one on the pre-sale.</summary>
    public static string SalesRepId(NfeRow customer, NfeRow preSale)
    {
        var own = customer["Vendedor"].Trim();
        return own is "" or "0" || Strip(customer["doc"]) == new string('9', 14) ? preSale["Vendedor"] : own;
    }

    /// <summary>The check digit of the access key (modulus 11).</summary>
    public static int CheckDigit(string digits)
    {
        var sum = 0;
        var weight = 2;
        for (var i = digits.Length - 1; i >= 0; i--)
        {
            sum += (digits[i] - '0') * weight;
            weight = weight == 9 ? 2 : weight + 1;
        }

        var digit = 11 - (sum % 11);
        return digit >= 10 ? 0 : digit;
    }

    /// <summary>The observation text proposed when the pre-sale is chosen.</summary>
    public static string ProposedNotes(NfeRow preSale, NfeRow invoiceType, NfeRow customer) =>
        $"[N/Ref.: {preSale["Id"]}] / " +
        (preSale.Raw("RefCliente") is null ? "" : $"[S/Ref.: {preSale["RefCliente"].Trim()}] / ") +
        (invoiceType["ImprCampoObs"] == "0" ? "" : $"{invoiceType["Obs"].Trim()} / ") +
        (customer["ObsNFe"].Trim() == "" ? "" : $"{customer["ObsNFe"].Trim()} / ") +
        preSale["Obs"].Trim();

    private static Line ReadLine(Context context, NfeRow row, int index)
    {
        var (source, questions) = (context.Source, context.Questions);
        var productId = (int)N(row["idProduto"]);
        if (productId == 0 || !source.Products.TryGetValue(productId, out var product))
        {
            throw new IssueException($"Item {index + 1} da pré-venda sem cadastro no estoque.");
        }

        var line = new Line { Source = row, Product = product, ProductId = productId };
        if (N(source.Config["CodProdImpresso"]) == 1)
        {
            line.Code = productId.ToString(CultureInfo.InvariantCulture);
        }
        else
        {
            line.Code = row["Referencia"].Trim();
            if (line.Code == "")
            {
                throw new IssueException($"Item {index + 1}: produto sem referência.");
            }
        }

        if (N(product["Deposito"]) != N(source.Config["EstoqueDepositoPadrao"]))
        {
            throw new IssueException($"Item {index + 1}: erro no depósito do produto {productId}.");
        }

        line.Description = row["Descricao"];
        line.Ncm = (row.Raw("NCM") ?? product["NCM"]).Trim();
        line.Unit = row["Unidade"];
        line.Quantity = F(N(row["Quantidade"]), 4);
        line.UnitPrice = F(N(row["ValorUnitario"]), 10);
        line.Value = F(N(row["vlItem"]), 2);
        line.Discount = N(row["DescItem"]) == 0 ? "" : F(N(row["DescItem"]), 2);
        line.CountsInTotal = row.Raw("indTot") ?? "1";
        line.Info = row["ComplDescricaoNFe"];

        var cst = row["CST"] != "" ? row["CST"] : product["ICMSCST"];
        var situation = context.RecipientUf == context.CompanyUf ? 0 : 1;
        line.Cfop = Cfop(source, cst, situation)?["CFOP"].Trim() ?? "";
        if (line.Cfop == "")
        {
            throw new IssueException($"Item {index + 1}: CFOP não encontrado para o CST {cst}.");
        }

        line.StockUnit = product["Unidade"];
        line.StockQuantity = line.Quantity;
        line.StockUnitPrice = line.UnitPrice;
        if (!line.Unit.Equals(line.StockUnit, StringComparison.OrdinalIgnoreCase))
        {
            var typed = questions.Ask(
                $"A UNIDADE vendida ({line.Unit.ToUpperInvariant()}) diverge da unidade de armazenamento.\n\n" +
                $"Informe a quantidade TOTAL em {line.StockUnit} do item {index + 1} - {line.Description}",
                N(line.Quantity).ToString("0.####", CultureInfo.GetCultureInfo("pt-BR")))
                ?? throw new IssueException("Emissão cancelada.");
            var quantity = typed.Trim() == "" ? N(line.Quantity) : N(typed);
            if (quantity == 0)
            {
                throw new IssueException("A quantidade para baixa de estoque não pode ser zero.");
            }

            line.StockQuantity = F(quantity, (int)N(source.Config["cDecQtd"]));
            line.StockUnitPrice = F(N(line.Value) / quantity, 10);
        }

        line.Origin = product["ICMSOrigem"];
        line.Cst = row["CST"];
        line.BaseMode = source.InvoiceType["ModBC"];
        line.Rate = row["pICMS"];
        line.StBase = row["vBCICMSST"];
        line.StValue = row["vICMSST"];
        line.FcpRate = row["pICMSFCP"];
        if (line.Cst != product["ICMSCST"] && questions.Confirm(
                $"O CST do item {index + 1} na pré-venda ({line.Cst}) diverge do cadastro do produto " +
                $"({product["ICMSCST"]}).\n\nDeseja usar o CST do cadastro?"))
        {
            context.Log.Add($"Item {index + 1}: CST alterado de {line.Cst} para {product["ICMSCST"]}");
            line.Cst = product["ICMSCST"];
        }

        var ncm = product["NCM"];
        if (line.Ncm != ncm && questions.Confirm(
                $"Item {index + 1}: NCM na pré-venda ({line.Ncm}) diferente do cadastro ({ncm}).\n\nDeseja substituir?"))
        {
            context.Log.Add($"Item {index + 1}: NCM {line.Ncm} substituído por {ncm}");
            line.Ncm = ncm;
        }

        var ipiRate = N(row["IPI"]);
        line.IpiClass = product["IPICodEnquadramento"];
        line.IpiBase = F(N(row["SubTotal"]), 2);
        line.IpiRate = F(ipiRate, 2);
        line.Ipi = F(N(row["VlIPI"]), 2);
        line.IpiCst = source.InvoiceType["TipoNota"] == "0" ? ipiRate == 0 ? "49" : "00" : ipiRate == 0 ? "99" : "50";

        var company = source.Company;
        line.PisCst = source.InvoiceType["CSTPIS"];
        line.CofinsCst = source.InvoiceType["CSTCOFINS"];
        line.PisBase = line.CofinsBase = F(N(row["SubTotal"]), 2);
        line.PisRate = F(N(company["PISAliquota"]), 2);
        line.CofinsRate = F(N(company["COFINSAliquota"]), 2);
        return line;
    }

    private static NfeRow? Cfop(IssueSource source, string cst, int situation) =>
        source.CfopTable.FirstOrDefault(r => N(r["CST"]) == N(cst) && N(r["situacao"]) == situation);

    // When the NCM bears IPI but the line shows none, the IPI is taken to be inside the price and the
    // commission rate is reduced to match (truncated to three places, as the stored invoices show).
    private static void Commission(Context context, Line line, NfeRow? seller)
    {
        var source = context.Source;
        var rate = source.InvoiceType["MovComissao"] == "1" && line.CountsInTotal == "1"
            ? Round(N(seller?["Comissao"] ?? ""), 3)
            : 0;
        var ncmIpi = source.Ncms.TryGetValue(line.Ncm, out var ncm) ? N(ncm["IPI"]) : 0;
        if (ncmIpi != 0 && line.Ipi == "0.00")
        {
            rate = Math.Floor(rate / (1 + (ncmIpi / 100)) * 1000) / 1000;
        }

        line.CommissionRate = F(rate, 3);
        line.Commission = F(rate * N(line.Value) / 100, 2);
    }

    private static void Icms(Context context, Line line, int index)
    {
        var source = context.Source;

        decimal BaseValue(bool lessDiscount) => !context.Consumption
            ? Round(N(line.Value) - (lessDiscount ? N(line.Discount) : 0), 2)
            : N(line.Value) + N(line.Ipi);

        void Taxed(bool lessDiscount)
        {
            line.Base = F(BaseValue(lessDiscount), 2);
            line.Rate = SystemRate(context, line, index);
            line.Icms = F(N(line.Rate) * N(line.Base) / 100, 2);
        }

        void NotTaxed()
        {
            line.BaseMode = line.Base = line.Rate = line.Icms = "0";
            line.StModeBase = line.Mva = line.StReduction = line.StBase = line.StRate = line.StValue = "0";
        }

        void Substitution()
        {
            line.Mva = line.Product["MVA"];
            if (line.Mva.Trim() == "")
            {
                throw new IssueException($"Item {index + 1}: erro ao localizar o MVA.");
            }

            line.StRate = source.RecipientState["ICMS"];
            var (basis, value) = SubstitutionTax(context, line);
            line.StBase = basis;
            line.StValue = value;
        }

        switch (line.Cst)
        {
            case "00" or "900":
                Taxed(true);
                Fcp(line);
                Difal(context, line);
                break;
            case "10":
                Taxed(false);
                Substitution();
                break;
            case "20":
                Taxed(false);
                Fcp(line);
                break;
            case "40" or "41" or "50":
                NotTaxed();
                break;
            case "51":
                if (N(Cfop(source, line.Cst, context.RecipientUf == context.CompanyUf ? 0 : 1)?["ICMS"] ?? "") == 0)
                {
                    NotTaxed();
                }
                else
                {
                    Taxed(false);
                }

                break;
            case "60":
                var situation = context.RecipientUf == context.CompanyUf ? 0 : 1;
                if (N(Cfop(source, "60", situation)?["ICMSST"] ?? "") == 0)
                {
                    line.Rate = "0";
                    line.StModeBase = line.Mva = line.StReduction = line.StBase = line.StRate = line.StValue = "0";
                }
                else
                {
                    Substitution();
                }

                line.Cest = source.Ncms.TryGetValue(line.Ncm, out var ncm) ? ncm["cest"] : "";
                break;
            case "101":
                line.Base = F(BaseValue(true), 2);
                line.CreditRate = line.Rate;
                line.Credit = F(N(line.Rate) * N(line.Base) / 100, 2);
                context.CreditRate = N(line.Rate);
                line.Base = line.Rate = line.Icms = "0.00";
                break;
            default:
                throw new IssueException(
                    $"Item {index + 1}: o CST '{line.Cst}' não tem cálculo de ICMS. Emita esta nota pelo VB6.");
        }
    }

    // The rate the system expects, which the operator may refuse in favour of the pre-sale's.
    private static string SystemRate(Context context, Line line, int index)
    {
        var state = context.Source.RecipientState;
        var saleRate = line.Rate.Replace("%", "");
        var rate = context.RecipientUf.Trim() != context.CompanyUf.Trim() ? state["ICMS"] : state["ICMSInt"];

        // Decree 28.494/2001: for an NCM with its own rate, the base is reduced instead of the rate.
        if (context.Source.NcmRates.TryGetValue(line.Ncm, out var special) && special != "")
        {
            var full = N(state["ICMS"]) + N(state["ICMSFECP"]);
            if (full != 0)
            {
                line.Base = F(Round(N(line.Base) * N(special) / 100, 2) / full * 100, 2);
            }

            rate = state["ICMS"];
            var reduction =
                $"A Base de calculo do ICMS informado no ITEM {index + 1:000} sofrerá redução conforme DECRETO N.º 28.494 DE 31 DE MAIO DE 2001.";
            context.Log.Add(reduction);
            context.Notes += " // " + reduction;
        }

        if (saleRate != rate)
        {
            if (context.Questions.Confirm(
                    $"O ICMS do item {index + 1} na pré-venda ({saleRate}) diverge do calculado pelo sistema ({rate}).\n\n" +
                    "Deseja usar a alíquota calculada pelo sistema?"))
            {
                context.Log.Add($"Item {index + 1}: ICMS alterado de {saleRate} para {rate}");
            }
            else
            {
                rate = saleRate;
            }
        }

        if (rate == "13" && context.Questions.Confirm(
                "Deseja incluir na NF-e a mensagem de redução da base do ICMS com alíquota 13% (Decreto 28.494)?"))
        {
            context.ReductionMessage =
                "REDUCAO NA BC DO ICMS COM ALIQUOTA 13% CONFORME DECRETO 28.494 DE 31/05/2001.";
        }

        return rate;
    }

    private static void Fcp(Line line)
    {
        if (line.FcpRate.Trim() == "")
        {
            return;
        }

        line.FcpRate = F(N(line.FcpRate), 2);
        line.Fcp = F(N(line.FcpRate) * N(line.Base) / 100, 2);
        line.Info = $"{line.Info.Trim()} [pFCP: {line.FcpRate}% vFCP: {line.Fcp}]";
    }

    // Difference of rates owed to the recipient's state: interstate sale to an unregistered consumer.
    private static void Difal(Context context, Line line)
    {
        if (!context.Consumption || context.CompanyUf == context.RecipientUf || context.RecipientIe.Trim() != "")
        {
            return;
        }

        const decimal fundRate = 2, internalRate = 18, destinationShare = 100;
        var basis = N(line.Base);
        var interstate = N(line.Rate);
        var difference = basis * (internalRate - interstate) / 100;
        context.FinalConsumer = "1";
        context.RecipientIeKind = "9";
        line.Difal =
        [
            F(basis, 2), F(fundRate, 2), F(internalRate, 2), F(interstate, 2), F(destinationShare, 2),
            F(basis * fundRate / 100, 2), F(Round(difference, 2) * destinationShare / 100, 2), "0.00",
        ];
    }

    private static (string Base, string Value) SubstitutionTax(Context context, Line line)
    {
        var mva = N(line.Mva);
        if (mva == 0)
        {
            return ("0.00", "0.00");
        }

        var goods = N(line.Value) + N(line.Freight) + N(line.Ipi);
        var basis = Round(Round(mva * goods, 2) / 100, 2) + goods;
        var due = Round(Round(N(context.Source.RecipientState["ICMSInt"]) * Round(basis, 2), 2) / 100, 2);
        return (F(basis, 2), F(due - N(line.Icms), 2));
    }

    private static void PisAndCofins(Line line)
    {
        line.Pis = line.PisCst is "04" or "06" or "07" or "08" or "09"
            ? "0.00"
            : F(N(line.PisBase) * N(line.PisRate) / 100, 2);
        line.Cofins = line.CofinsCst is "01" or "02"
            ? F(N(line.CofinsBase) * N(line.CofinsRate) / 100, 2)
            : "0.00";
    }

    private static IbsCbsAmounts IbsAndCbs(List<Line> lines, IbsCbsRates rates)
    {
        // Two decimals, or up to four when the rate needs them.
        static string Percentage(decimal rate) => rate.ToString("0.00##", CultureInfo.InvariantCulture);

        IbsCbsAmounts total = default;
        foreach (var line in lines)
        {
            var amounts = IbsCbs.Calculate(N(line.Value), N(line.Icms), N(line.Pis), N(line.Cofins), rates);
            line.IbsBase = F(amounts.Base, 2);
            line.IbsStateRate = Percentage(rates.State);
            line.IbsState = F(amounts.State, 2);
            line.IbsCityRate = Percentage(rates.City);
            line.IbsCity = F(amounts.City, 2);
            line.Ibs = F(amounts.State + amounts.City, 2);
            line.CbsRate = Percentage(rates.Cbs);
            line.Cbs = F(amounts.Cbs, 2);
            total = new(total.Base + amounts.Base, total.State + amounts.State, total.City + amounts.City,
                total.Cbs + amounts.Cbs);
        }

        return total;
    }

    // The invoice type decides which values are printed; the others are written as zero.
    private static void ApplyType(Context context, Line line)
    {
        var type = context.Source.InvoiceType;
        string Shown(string flag, string value, int decimals = 2) => F(type[flag] == "0" ? 0 : N(value), decimals);

        line.Quantity = Shown("ImpvTotalProduto", line.Quantity, 4);
        line.UnitPrice = Shown("ImpvTotalProduto", line.UnitPrice, 10);
        line.Value = Shown("ImpvTotalProduto", line.Value);
        line.Base = Shown("ImpBCICMS", line.Base);
        line.Rate = Shown("ImpBCICMS", line.Rate);
        line.Icms = Shown("ImpvICMS", line.Icms);
        line.StBase = F(N(line.StBase), 2);
        line.StRate = F(N(line.StRate), 2);
        line.StValue = F(N(line.StValue), 2);
        line.IpiBase = Shown("ImpvIPI", line.IpiBase);
        line.IpiRate = Shown("ImpvIPI", line.IpiRate);
        line.Ipi = Shown("ImpvIPI", line.Ipi);
    }

    private sealed class Instalment
    {
        public required DateOnly Due;
        public required string Original;
        public required string Label;
        public required decimal Value;
    }

    private static List<Instalment> Charges(Context context, string number)
    {
        var source = context.Source;
        if (source.Terms.Count == 0)
        {
            throw new IssueException("Erro ao encontrar as parcelas da condição de pagamento.");
        }

        var total = F(N(source.PreSale["VlTotalPV"]), 2);
        return [.. source.Terms.Select((term, i) =>
        {
            var stored = source.PreSaleCharges.FirstOrDefault(c => (int)N(c["Parcela"]) == i);
            var value = stored is null ? Round(Round(N(term["Percentual"]), 3) * N(total) / 100, 2) : Round(N(stored["Valor"]), 2);
            return new Instalment
            {
                Due = context.Request.IssueDate.AddDays((int)N(term["DiasCorridos"])),
                Original = total,
                Label = $"{number}-{i + 1}/{source.Terms.Count}",
                Value = value,
            };
        })];
    }

    // Makes the instalments add up to the invoice total.
    private static void SettleCharges(List<Instalment> charges, decimal total)
    {
        var sum = charges.Sum(c => c.Value);
        var target = sum > total ? charges[^1] : charges[0];
        target.Value = Round(target.Value + total - sum, 2);
    }

    private static DraftCharge Charge(Context context, string accessKey, Instalment charge)
    {
        var (source, request) = (context.Source, context.Request);
        var number = charge.Label.Split('-')[0];
        var account = source.Account;
        var value = F(charge.Value, 2);
        List<Field> fields =
        [
            new("IdNFe", accessKey),
            new("cobr_nFat", number),
            new("cobr_vOrig", charge.Original),
            new("cobr_vDesc", ""),
            new("cobr_vLiq", charge.Original),
            new("cobr_nDup", charge.Label),
            new("cobr_dVenc", Iso(charge.Due), FieldKind.Date),
            new("cobr_vDup", value),
            new("cobr_TpDoc", source.PreSale["FormaPagamento"]),
            new("cobr_idCliente", source.Customer["Id"]),
            new("cobr_Emissao", Iso(request.IssueDate), FieldKind.Date),
            new("cobr_Mora", account?["Juros"] ?? ""),
            new("cobr_Protesto", account?["DiasProtesto"] ?? ""),
            new("cobr_Multa", account?["Multa"] ?? ""),
        ];
        return new DraftCharge(fields, charge.Due, charge.Label, charge.Original, value);
    }

    private static List<(string Column, string Value)> Transport(Context context)
    {
        var (source, sale, company, customer) =
            (context.Source, context.Source.PreSale, context.Source.Company, context.Source.Customer);
        string person, taxId, name, ie, address, city, state, plate = "", plateState = "";
        var carrier = source.Carrier;

        if (N(sale["transp_RetEnt"]) == 0)
        {
            (person, taxId, name, ie) = (customer["pessoa"], Strip(customer["doc"]), RecipientName(context), context.RecipientIe);
            address = $"{customer["xlgr"]} {customer["nro"]} {customer["xcpl"]}";
            (city, state) = (customer["xmun"], context.RecipientUf);
        }
        else if (carrier is null || Strip(carrier["CNPJ"]) == Strip(company["CNPJ"]))
        {
            (person, taxId, name, ie) = ("JURIDICA", Strip(company["CNPJ"]), company["Nome"], Strip(company["ie"]));
            address = $"{company["lgr"]} {company["nro"]}";
            (city, state) = (company["mun"], context.CompanyUf);
            plate = (context.Questions.Ask("Informe a placa do veículo (deixe em branco se não houver):", "") ?? "")
                .Trim().ToUpperInvariant();
            if (plate != "")
            {
                plateState = (context.Questions.Ask("Informe a UF do veículo:", context.CompanyUf) ?? "")
                    .Trim().ToUpperInvariant();
            }
        }
        else
        {
            (person, taxId, name, ie) = (carrier["Pessoa"], Strip(carrier["CNPJ"]), carrier["xNome"], Strip(carrier["IE"]));
            address = carrier["xEnder"];
            (city, state) = (carrier["Mun"], carrier["UF"]);
        }

        string Or(string column, string fallback) => sale[column].Trim() == "" ? fallback : sale[column];

        return
        [
            ("transp_modFrete", sale["FreteConta"]),
            ("transp_Pessoa", person.ToUpperInvariant()),
            ("transp_CNPJ", taxId),
            ("transp_xNome", name),
            ("transp_IE", ie),
            ("transp_xEnder", address.Length > 60 ? address[..60] : address),
            ("transp_xMun", city),
            ("transp_UF", state),
            ("transp_qVol", Or("transp_qVol", "0").Trim()),
            ("transp_esp", sale["transp_Esp"]),
            ("transp_marca", Or("transp_Marca", "S/M")),
            ("transp_nVol", Or("transp_nVol", "S/N")),
            ("transp_pesoL", F(N(sale["transp_PesoL"]), 3)),
            ("transp_pesoB", F(N(sale["transp_PesoB"]), 3)),
            ("transp_VeicPlaca", plate),
            ("transp_VeicUF", plateState),
        ];
    }

    // With a third party carrier, VB6 may require the volumes and weights to be filled in.
    private static void VolumeRules(Context context, List<(string Column, string Value)> transport)
    {
        if (context.Source.Config["TranspVolumes"] != "1")
        {
            return;
        }

        string Value(string column) => transport.First(t => t.Column == column).Value;
        var carrier = Value("transp_CNPJ");
        if (carrier == Strip(context.Source.Company["CNPJ"]) || carrier == Strip(context.Source.Customer["doc"]))
        {
            return;
        }

        var missing =
            Value("transp_qVol").Trim() == "" ? "QUANTIDADE"
            : Value("transp_esp").Trim() == "" ? "ESPECIE"
            : N(Value("transp_pesoL")) == 0 ? "PESO LIQUIDO"
            : N(Value("transp_pesoB")) == 0 ? "PESO BRUTO"
            : null;
        if (missing is not null)
        {
            throw new IssueException($"Campo TRANSPORTADOR/{missing} é obrigatório. Corrija a pré-venda.");
        }
    }

    private static string Reference(Context context)
    {
        if (context.Source.InvoiceType["ChaveAcessoRef"] != "1")
        {
            return "";
        }

        var key = context.Request.ReferenceKey.Trim();
        if (key == "")
        {
            throw new IssueException("A chave da NF-e de referência não pode ficar em branco.");
        }

        context.Notes += "; Chave Ref.: " + key;
        return key;
    }

    private static string RecipientName(Context context) => context.Source.Config["Ambiente"] == "2"
        ? "NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL"
        : context.Source.Customer["xNome"];

    private static string AccessKey(Context context, string number, out string code)
    {
        var (source, request) = (context.Source, context.Request);
        code = request.Now.ToString("ddHHmmss", CultureInfo.InvariantCulture);
        var digits =
            source.CompanyState["codUF"] +
            request.IssueDate.ToString("yyMM", CultureInfo.InvariantCulture) +
            Strip(source.Company["CNPJ"]).PadLeft(14, '0') +
            source.InvoiceType["Modelo"].Trim().PadLeft(2, '0') +
            source.InvoiceType["Serie"].Trim().PadLeft(3, '0') +
            number +
            source.Config["TipoEmissao"] +
            code;
        if (digits.Length != 43 || !digits.All(char.IsAsciiDigit))
        {
            throw new IssueException("Não foi possível montar a chave de acesso. Verifique empresa, tipo de nota e configuração.");
        }

        return digits + CheckDigit(digits);
    }

    private static DraftItem Item(string accessKey, Line l)
    {
        var fields = new List<Field>();
        void Add(string column, string value) => fields.Add(new Field(column, value));
        Add("IdNFe", accessKey);
        Add("det_IdProduto", l.ProductId.ToString(CultureInfo.InvariantCulture));
        Add("det_cProd", l.Code);
        Add("det_cEAN", "SEM GTIN");
        Add("det_xProd", l.Description);
        Add("det_EXTIPI", "");
        Add("det_NCM", l.Ncm);
        Add("det_CFOP", l.Cfop);
        Add("det_uCom", l.Unit);
        Add("det_qCom", l.Quantity);
        Add("det_vUnCom", l.UnitPrice);
        Add("det_vProd", l.Value);
        Add("det_cEANTrib", "SEM GTIN");
        Add("det_uTrib", l.Unit);
        Add("det_qTrib", l.Quantity);
        Add("det_vUnTrib", l.UnitPrice);
        Add("det_vFrete", l.Freight);
        Add("det_vSeg", "");
        Add("det_vDesc", l.Discount);
        Add("det_vOutro", "");
        Add("det_indTot", l.CountsInTotal);
        Add("det_xPed", l.Source["nPedido"]);
        Add("det_nItemPed", l.Source["iPedido"]);
        Add("det_InfAdProd", l.Info);
        Add("det_CEST", l.Cest);
        Add("vTotTrib", l.Taxes);
        Add("estoque_Unid", l.StockUnit);
        Add("estoque_Qtd", F(N(l.StockQuantity), 3));
        Add("estoque_vUnit", F(N(l.StockUnitPrice), 2));
        Add("ICMS_origem", l.Origin);
        Add("ICMS_CST", l.Cst);
        Add("ICMS_modBC", l.BaseMode);
        Add("ICMS_pRedBC", "0.00");
        Add("ICMS_vBC", l.Base);
        Add("ICMS_pICMS", l.Rate);
        Add("ICMS_vICMS", l.Icms);
        Add("ICMS_modBCST", l.StModeBase);
        Add("ICMS_pMVAST", l.Mva);
        Add("ICMS_pRedBCST", l.StReduction);
        Add("ICMS_vBCST", l.StBase);
        Add("ICMS_pICMSST", l.StRate);
        Add("ICMS_vICMSST", l.StValue);
        Add("ICMS_pCredSN", l.CreditRate);
        Add("ICMS_vCredICMSSN", l.Credit);
        Add("ICMS_pFCP", l.FcpRate);
        Add("ICMS_vFCP", l.Fcp);
        string[] difal =
        [
            "vBCUFDest", "pFCPUFDest", "pICMSUFDest", "pICMSInter", "pICMSInterPart", "vFCPUFDest", "vICMSUFDest",
            "vICMSUFRemet",
        ];
        for (var i = 0; i < difal.Length; i++)
        {
            Add("ICMS_" + difal[i], l.Difal[i]);
        }

        Add("IPI_cEnq", l.IpiClass);
        Add("IPI_CST", l.IpiCst);
        Add("IPI_vBC", l.IpiBase);
        Add("IPI_pIPI", l.IpiRate);
        Add("IPI_vIPI", l.Ipi);
        Add("PIS_CST", l.PisCst);
        Add("PIS_vBC", l.PisBase);
        Add("PIS_pPIS", l.PisRate);
        Add("PIS_vPIS", l.Pis);
        Add("COFINS_CST", l.CofinsCst);
        Add("COFINS_vBC", l.CofinsBase);
        Add("COFINS_pCOFINS", l.CofinsRate);
        Add("COFINS_vCOFINS", l.Cofins);
        Add("IBSCBS_CST", "000");
        Add("IBSCBS_cClassTrib", "000001");
        Add("IBSCBS_vBC", l.IbsBase);
        Add("IBSCBS_pIBSUF", l.IbsStateRate);
        Add("IBSCBS_vIBSUF", l.IbsState);
        Add("IBSCBS_pIBSMun", l.IbsCityRate);
        Add("IBSCBS_vIBSMun", l.IbsCity);
        Add("IBSCBS_vIBS", l.Ibs);
        Add("IBSCBS_pCBS", l.CbsRate);
        Add("IBSCBS_vCBS", l.Cbs);
        Add("comissao_pComissao", l.CommissionRate);
        Add("comissao_vComissao", l.Commission);

        var note = $"Unid.: {l.Unit}  Qtd.: {l.Quantity} Vl.Unit.: {Currency(N(l.UnitPrice))}";
        return new DraftItem(fields, l.ProductId, l.StockQuantity, F(N(l.StockUnitPrice), 2), l.Value, note);
    }

    private static string Currency(decimal value) =>
        "R$ " + Round(value, 2).ToString("#,##0.00", CultureInfo.GetCultureInfo("pt-BR"));

    private static decimal Sum(IEnumerable<Line> lines, Func<Line, string> column) =>
        lines.Sum(l => Round(N(column(l)), 2));

    /// <summary>A stored number: like VB6, commas are dropped and anything unreadable is zero.</summary>
    private static decimal N(string value) => ProductRules.Number(value);

    private static decimal Round(decimal value, int decimals) => PreSaleRules.Round(value, decimals);

    private static string F(decimal value, int decimals) => PreSaleRules.Stored(value, decimals);

    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    /// <summary>Removes punctuation and spaces from documents, telephones and postcodes (VB6 RS).</summary>
    private static string Strip(string value) => new([.. value.Where(c => !":;,./- \\".Contains(c))]);
}
