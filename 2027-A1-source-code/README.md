# A1.Net: a VB6 ERP rewritten on .NET 10

A1 is a Brazilian ERP, developed in VB6 since 2005, focused on issuing NF-e (electronic invoices). This folder
is its migration to C# and Windows Forms on .NET 10. It keeps the same MySQL database, so both applications can
run side by side while users move over one screen at a time.

## Highlights

- **Incremental migration of a legacy system**: same database and data formats, familiar screen layouts.
- **Layered design**: business rules (`A1.Core`) are independent of MySQL (`A1.Data`) and of Windows Forms
  (`A1.Desktop`), so they are tested without a database or a screen.
- **Brazilian tax and banking**: NF-e 4.00 with the tax reform fields (IBS and CBS), ICMS, PIS and COFINS,
  boletos for Banco do Brasil and Bradesco.
- **Verified against the original**: invoice text files and boleto codes compared with those produced by VB6.
- **Tooling**: Python generators turn VB6 `.frm` files into Windows Forms designer code.

The original VB6 source is in the other folders of this repository.

## Read first

1. **Tax rules change on 1 January 2027.** Under the tax reform (LC 214/2025) PIS and COFINS end and CBS is
   charged at its full rate. The IBS (state and municipal) and CBS percentages are now typed in the company
   register, tab "Documentos"; until then the program uses those of 2026 (0.10%, 0% and 0.90%). It still
   calculates PIS and COFINS. Confirm the rates and rules with the accountant before issuing in 2027.
2. **IBS/CBS base differs from VB6, on purpose.** Each line deducts its own ICMS, PIS and COFINS and keeps
   the centavos (never below zero). VB6 deducts the taxes of the last line from every line and keeps whole
   reais, so the two programs give different IBS/CBS for the same pre-sale. The rule lives in one place:
   [`IbsCbs.cs`](src/A1.Core/Invoicing/IbsCbs.cs).

## Status

"Tested" means it ran against the test database. Only the items marked so were exercised beyond opening the
screen: **nobody has yet used these screens by hand**, apart from the first registers, products and pre-sale.

| Area | What it does | Tested |
| --- | --- | --- |
| Login, users, groups, permissions | Sign-in, password change, users and groups screen | Screens driven with in-memory data; not against MySQL |
| Company, settings | Same layout as the VB6 screens; only changed fields are written | Screens driven with in-memory data; not against MySQL |
| Customers, suppliers, carriers | Full registers | Save and delete |
| Products and simple registers | Stock, finance, tax and payroll tables | Save and delete |
| Pre-sale | Issue, taxes, instalments, printing | Figures compared on 150 records; save and delete |
| Pre-sale manager | VB6 "Gerenciador de Clientes": the customers of a seller with pre-sales, overdue titles, contacts, invoices and invoiced products | Screen driven with in-memory data; queries not run against MySQL |
| Invoicing and stock analyses | The 13 reports of VB6 "Faturamento - Analise" and the 6 of "Estoque - Analise", on screen with printing and CSV export | Sums covered by tests; queries not run against MySQL |
| Start-up | Splash, maintenance lock, computer date and certificate warnings, toolbars per user, connected stations; "Usuários Conectados" screen | Screens driven with in-memory data; queries not run against MySQL |
| Backup | Dump, restore and repair; `A1.exe backup` and `A1.exe reparar` | **Never run against MySQL**: restore a backup into a test database before relying on it |
| NF-e issue | Laid out as in VB6; from a pre-sale: stock, receivables, UniNFe text | Text file identical to VB6 on 8 invoices; save. The new screen only with in-memory data |
| NF-e manager | Same layout as VB6: filters, automatic update, details, e-mail history, XML export, DANFE, cancellation protocol, status query, invoice printing, XML by e-mail | Screen driven with in-memory data; printouts drawn to images; e-mail only to a test server on the same machine; queries not run against MySQL |
| NF-e events | Read returns, cancel, correction letter, void numbers, delete | Database effects; nothing sent to SEFAZ |
| Correction letter and cancellation | The two VB6 screens, opened from the menu and the toolbar; the printed letter | Screens opened and printout drawn to an image; saving, searching and the UniNFe files from these screens not run against MySQL |
| Purchase invoices | Import the supplier XML: stock and payables; delete | Save and delete with a made-up XML |
| Invoice types | Same layout as VB6, with the CFOP table and cloning | Screen driven with in-memory data; not against MySQL |
| Payables and receivables | Financial manager, filter and title screen laid out as in VB6; batch settlement, cash book | Save, settle, reopen, post; the new screens only with in-memory data, their queries not against MySQL |
| Recurring titles | Editor; this month's titles created at sign-in | Generation |
| Boletos (Banco do Brasil, Bradesco) | Codes and A4 printing | 668 of 1,000 stored slips identical (see below) |
| Stock | Manager, manual movements, Kardex | Movement and Kardex; no kits exist to test |
| Payroll | Employees, pay lines, commission, time sheet | Pay lines saved and removed; commission calculated |
| Reports | Customers, pre-sales, invoices, income statement (DRE), CSV export | Queries run |

Not tested at all: **printing** (boletos, pre-sale, reports, time sheet), sending a text file to UniNFe,
bank registration, the DANFE on paper and from a real authorised XML, a real e-mail server, and Bradesco slips with the bank.

## Layout compared with VB6

Laid out from the VB6 forms: company, settings, users and groups, registers, products, customers, suppliers,
carriers, pre-sale and its manager, invoice types, recurring titles, NF-e issue, NF-e manager, sales commission, and the financial manager with
its filter and title screen. The main window has the VB6 menu and icon toolbar.

Still laid out by hand: cash book, batch settlement, pre-sale instalments, voiding NF-e numbers, purchase
invoices, stock, payroll, time sheet, reports, sign-in and password change.

## Missing

- Purchase invoices typed by hand (only XML import), registering a product or supplier from the XML, and
  keeping a copy of the XML file in the archive folder (it is stored in the database).
- Writing the UniNFe configuration file when the settings are saved; testing the e-mail server and reading the
  digital certificate from that screen.
- Sending anything by email other than the invoice XML (the pre-sale, for instance).
- E-mail through port 465 (implicit TLS). Port 587 is encrypted when the server offers it; otherwise, and on other ports, the message and password go unencrypted, as in VB6.
- Tax manager, data import and export, company data export.
- Pre-sale batch generation; purchase orders (the VB6 table is empty).
- The "Consultar NFe" screen.
- The "Kardex" button on the product screen (the Kardex is opened from the Estoque menu).
- Opening the invoice by double-clicking the history of a customer or supplier.
- Print buttons of the customer list, the fixed accounts ("Listagem Geral") and the chart of accounts.
- Product file attachments, the "Financeiro" button on the customer screen.
- The VB6 report layouts, except the pre-sale quotation/order: other reports and printouts are new and simpler.

Licensing, contracts, chat, SPED and Sintegra were left out on
request.

## Before using it in production

- Issue the first NF-e of each kind in homologation and compare the text file with VB6. Compared so far: ICMS
  codes 00 and 60, companies and individuals, instalments. Not compared: other codes, interstate sales to
  final consumers, referenced invoices, a different delivery address, a vehicle plate.
- The UniNFe text files are written to the storage folder of the settings ("Armazenamento de Arquivos").
  An invoice whose type is sent to SEFAZ is then copied to the UniNFe send folder, which **transmits it**,
  both on issue and on "Solicitar Autorização". Cancellation, correction letter and status query are always
  copied there, as in VB6. The file for voided numbers has to be copied by hand.
- Signing in creates this month's recurring titles, as VB6 does.
- "Registrar BB" talks to the Banco do Brasil API directly, with the `BB_` keys of `A1.cfg`; it says whether it
  is pointing at homologation or production before sending. It has been tested only against a fake bank: try
  one boleto in homologation first.
- Test one Bradesco slip with the bank. The VB6 Bradesco code was broken, so it was written from the
  FEBRABAN layout.

```powershell
fc.exe vb6.txt net.txt
```

## Installing on a station

1. Install the [.NET 10 Desktop Runtime](https://dotnet.microsoft.com/download/dotnet/10.0) (Windows 10 or later).
2. Copy the `publish` folder to the station.
3. Copy the `A1.cfg` used by the VB6 application next to `A1.exe` (or start from
   [`A1.cfg.example`](A1.cfg.example)); add the `BB_` keys to register boletos.
4. Run `A1.exe` and sign in with the same login as in the VB6 application.

Another configuration file can be given with `A1.exe --cfg=C:\path\to\A1.cfg`.

To publish again after a change, run `publish.cmd` (or `.\publish.ps1`). It raises the last number of the
version in `Directory.Build.props` by one (2027.0.1, 2027.0.2, …) and leaves in `publish` only the files to copy
to the server. The sign-in screen shows the version. A plain `dotnet build` does not change it.

To run the published program on the development machine, keep the settings outside `publish`:
`publish\A1.exe --cfg=<full path to local\A1.cfg>`.

## Error log

The program writes `logs\a1-yyyy-MM-dd.log` next to `A1.exe` (or in `%LOCALAPPDATA%\A1\logs` when that folder
is read-only) and keeps 30 days. It records starts and sign-ins, every error message shown, unexpected
errors with their details, and database commands that fail or take more than 2 seconds, with the company,
user, station and screen. Passwords and the values sent to the database are not written, although an error
message from MySQL may quote one. Send the file of the day when reporting a problem.

## Layout

| Folder | Contents |
| --- | --- |
| `src/A1.Core` | Entities, business rules and repository interfaces |
| `src/A1.Data` | MySQL access (MySqlConnector), values always passed as parameters |
| `src/A1.Desktop` | Windows Forms screens |
| `tests` | Unit tests, and integration tests that need a disposable database |
| `tools` | Generators of `*.Designer.cs` files from VB6 `.frm` files |

## Tests

```powershell
dotnet test
```

The integration tests insert and delete rows, so they run only when `A1_TEST_CFG` points to the `A1.cfg`
of a **test** database. They expect company 1.

## Adding a simple register

A control named `txtX`, `cboX` or `chkX` edits column `X`. Add the form to `tools/registers.json`, run
`python tools/generate_registers.py <folder with the .frm files>`, and write a subclass of `TableForm`
in `src/A1.Desktop/Registers` naming the table, its columns and any validation.
The generator overwrites the listed Designer files, so do not edit those by hand.

Larger screens use `python tools/frm2designer.py <form.frm> <names.json> <Screen>.Designer.cs`.

## Differences from VB6

Registers and products:

- A screen reloads the record after saving, so it shows the text as stored.
- Drop-down lists keep the current choice when reopened.
- Enter on CNPJ/CPF looks the record up only while browsing, not while adding one.
- Editing a bank account no longer resets its balance to zero.
- A product balance changes only when the balance field is changed. VB6 also adjusts the stock when a product
  whose balance differs from its last Kardex entry is saved without touching it.
- A cloned product starts without stock; VB6 copies the balance into the copy.
- Stored prices are recalculated only when a price field is edited, not when a product is opened.
- The invoice history of a product is read when the price tab is opened.
- Deleting an NCM or a payment term also deletes its lines.
- Delivery and billing state and city lists on the supplier screen work; in VB6 they query columns that do
  not exist.

Pre-sale:

- Deleting a pre-sale deletes its own lines and instalments. VB6 deletes the line whose own identifier equals
  the pre-sale number, which usually belongs to another pre-sale.
- A pre-sale is saved as a whole: header, lines and instalments are all stored, or none are.
- The "Itens" column holds the number of lines; VB6 always writes "0000".
- The instalments are recalculated when the issue date changes.
- The ICMS rate for a product uses the state on the pre-sale, also for the NCM exception.

NF-e:

- IBS and CBS are calculated line by line, as described under "Read first".
- On the issue screen, Enter on the pre-sale already shown only checks it again, so typed notes are kept; VB6
  puts the proposed notes back. Any change after the check means pressing Enter there again before sending.
- The notes box keeps what was typed; the text VB6 appends on checking (seller, ICMS notices) is added to the
  invoice only.
- With automatic numbering, the issue screen shows the next number, locked; VB6 leaves it blank until saving.
- "Manutenção da Tabela" on the issue screen is not available yet.

Finance, stock and payroll:

- A settled title cannot be deleted; reopen it first.
- Cloning a settled title leaves the original settled and opens the copy unsettled. VB6 offers to reverse the
  original's entry on the account.
- "Manutenção da Tabela" is not available yet.
- The financial manager also exports CSV. Its printed lists are new, and its chart is drawn without a scale.
- A manual stock movement of type "NENHUM" is refused; VB6 subtracts the quantity.
- A recurring title is not created twice when its weekend date falls in the month before, or when the one
  already there was registered at the bank.
- The bank registration sends the payer as a person (CPF) or a company (CNPJ); VB6 always sent company.
- A purchase invoice is saved or deleted as a whole. Deleting it returns the stock from the Kardex and is
  refused while one of its titles is settled.
- Deleting a user group is refused while it has users.
- The company and the user signed in cannot be deleted, and a new user needs the default password ticked.
- Recurring titles have a "Gerar mês atual" button, and ask for at least one month.
- The files of "Consultar Situação", cancellation, correction letter and voided numbers are written to the
  storage folder but not copied to the send folder, as VB6 does. The program asks where to save only when the
  storage folder cannot be used.
- "DANFe" no longer calls UniDANFE: the program draws its own, after the portrait model of NT 2026.010 (tax
  reform), from the authorised XML that UniNFe files. The "Visualizar DANFe" setting chooses between preview and
  printing. Without that XML it previews the XML saved in the storage folder, or else the stored invoice, marked
  "SEM VALOR FISCAL" (or "CANCELADA") and "XML SEM AUTORIZAÇÃO DA SEFAZ" in place of the protocol.
  The prices printed are those of the XML, which assumes that the agreed price already includes IBS and CBS.
  No landscape model, QR code or PDF of its own (use "Microsoft Print to PDF").
- In stock maintenance the quantity, unit value and total can all be typed, and the missing figure is calculated; VB6
  only multiplies. The typed total is stored as it is.
- Issuing an invoice saves, beside the UniNFe text file, its XML without signature or protocol. Only the text file
  is sent. The DANFE preview before authorisation reads an XML built the same way. It was not checked against the
  SEFAZ schema.
- The company register has three fields VB6 does not have. Opening it adds the columns `IBSUFAliquota`,
  `IBSMunAliquota` and `CBSAliquota` to the table `empresas`, which needs a database user allowed to alter tables.
- The pre-sale shows the IBS and CBS foreseen, per line and in total, on screen and on the printed quotation or
  order (not on the packing list). PIS, COFINS and ICMS are estimated to reach the base, because the invoice type
  is only chosen on issue: the NF-e amounts are the final ones.
- The tax manager adds the IBS/CBS base, state and city IBS, CBS and IS, on screen and on both printed registers.
  For purchases they come from the stored XML, so a note without one shows zero. The ICMS of a purchase counts the
  Simples Nacional credit once; VB6 shows it twice on the line.
- "Recalcular Saldo" of the account statement adds up the chosen account only and asks before saving; VB6 mixes all
  accounts. "Consultar NFe" shows the newest invoice with the number typed.
- The duplicata, the cancellation protocol and the correction letter are new, simpler layouts.
- The correction letter and cancellation screens ask for confirmation before cancelling.
- An invoice type needs a model and a series.
- The income statement, the pre-sale report and manual account entries have no access right of their own in
  VB6; they use those of the finance manager, the pre-sale and the account statement.

- Analysis reports differ from VB6 where it was wrong: purchases by group and subgroup lists the groups (VB6
  listed the invoices), the balance on the final date of a period comes from the last Kardex movement up to that
  date (VB6 took the first one from that date on), and the reports only read the current company.

- The VB6 version number kept in `updatesistema` is only read (for the maintenance lock), never written, so that
  the VB6 stations do not report themselves as outdated. The licence check, disabled in the VB6 code, and the
  `versao.txt` file are not reproduced.
- A backup replaces table by table (`DROP TABLE`), not the whole database, and always holds every company.

## Kept as in VB6, because both applications share the data

- New records are stored in upper case without accents; edited records keep the typed case.
- Apostrophes become `´` on edit.
- Money and dates are stored as text in the Brazilian format.
- The password format is the one VB6 reads. Replace it with salted hashes once the VB6 application is retired.
- Account, payment terms and document type on the supplier screen show the stored value but offer no list.
- The state registration of a supplier is not validated, and its "Imprimir" button does nothing.

## Boleto comparison

Of 1,000 slips stored by VB6, 668 are identical in barcode, digitable line and "nosso número". Of the other
332, 262 have the same value and factor and differ only in the bank's free field (older format), 69 had their
value or due date changed after printing, and one was stored with a wrong value.
