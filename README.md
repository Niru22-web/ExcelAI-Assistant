# Excel AI Assistant

An offline Excel add-in (VSTO, C#, .NET Framework 4.8, WPF) that behaves like a data analyst inside Excel:
it profiles the selected dataset, flags data-quality problems, recommends and builds native PivotTables and
PivotCharts, and writes, explains and checks Excel formulas. No workbook data leaves the computer.

## Download

**[Download for Windows (ZIP, 3.7 MB)](https://github.com/Niru22-web/ExcelAI-Assistant/releases/latest/download/ExcelAI-Assistant-Windows.zip)**
- all versions are under [Releases](https://github.com/Niru22-web/ExcelAI-Assistant/releases).

Needs Windows 10/11 and desktop Excel 2013 or later; no administrator rights or internet. Unzip, close Excel, run
the `.msi`, open Excel and use the new **Excel AI** tab (**Excel AI > SOP** explains every tool). The installer is
self-signed, so Windows may show "Windows protected your PC": click **More info > Run anyway**.
Details: [docs/INSTALL.md](docs/INSTALL.md) - how to use each tool: [docs/SOP.md](docs/SOP.md).

## Status

| Phase | Scope | Status |
|---|---|---|
| 1 | Solution, VSTO add-in, ribbon, WPF task pane | Done |
| 2 | Workbook integration, dataset profiling, insights, rule-based recommendation engine | Done |
| 3 | Formula Assistant (generate from English, explain, validate, optimize, insert, version compatibility) | Done |
| 4 | PivotTable Assistant (recommend, preview/edit, create with PivotCharts, refresh) | Done |
| 5 | Report Assistant: Financial MIS, Monthly MIS, category performance, revenue & expense, billing pending, employee productivity, reconciliation, transaction summary, variance, top/bottom 10 | Done |
| 6 | Dashboard Builder: KPI cards, PivotCharts (trend, category, share, top N), summary table with data bars, slicers and a date timeline that filter everything | Done |
| 7 | Data Cleaning (trim, unify spellings, case, numbers/dates stored as text, date formats, blank rows, duplicates, required fields, blank cells; previewed, confirmed, backed up) and Automation (combine sheets, consolidate files, standard table format, export to PDF/workbook/CSV) | Done |
| 8 | AI chat: built-in rules, Ollama or llama.cpp on localhost, automatic fallback, validated action engine, C#-computed answers, hardware settings | Done |
| 9 | Per-user MSI (WiX 5) with prerequisite checks, Excel registration, VSTO trust entry, database initialisation, optional local-AI shortcut, uninstall; Authenticode signing of assemblies and MSI with VSTO manifest re-signing; setup/diagnostics helper | Done (built and signed with a development certificate; production needs a CA certificate) |
| + | Sheet reconciliation: match two sheets on chosen key columns, compare chosen columns (numbers with tolerance), matched / mismatched / only-in-A / only-in-B records, column-wise and optional group-wise totals, highlighted detail table on a new sheet | Done |

| + | Rule-based records: one sheet's Description/Item matched by saved rules (Starts With, Contains, Exact Match, Ends With, Entry By) appended to a Reco sheet without duplicates, keeping manual changes; Column Split to worksheets or Excel files (+ ZIP); Auto column width / row height / borders with saved defaults | Done |
| + | Aging analysis: days overdue (due date, or invoice date + credit days) in custom buckets, per customer/center, status and zero-balance filters, oldest-first record list | Done |
| + | Text extraction: UTR/RRN, invoice and cheque numbers, GSTIN, PAN, dates, amounts, payment modes, UPI IDs, IFSC, account numbers and custom fields (text after a word, n-th part, pattern) from narrations into new columns or a new sheet | Done |
| + | Bank reconciliation without a common key: reference (also inside narrations), equal amount on the same date or within N days, split payments (1 to 4), sign detection, reconciliation statement | Done |
| + | GST reconciliation: purchase register vs GSTR-2B (portal Excel headers read), GSTIN check digit, invoice-number formats, taxable/IGST/CGST/SGST/cess and date comparison, supplier-wise follow-up | Done |
| + | Budget vs actual: one amount, month columns or month rows; period (year to date), one or two levels, variance %, statuses, chart, month-wise | Done |
| + | Filter records: multi-condition (AND / OR) on text, numbers and dates, to a new sheet or a Yes / No column, saved filters | Done |
| + | Format many sheets: standard font, header, number formats by column type, borders, widths, freeze, filter for many sheets or a folder of files (copies) | Done |
| + | Payroll: earnings for paid days, PF (ceiling, EPS/EPF), ESIC, professional tax by state, TDS (column or new-regime estimate), net pay, employer cost, payments summary | Done |
| + | Email reports: one email per value with its rows (Excel attachment and/or table), recipients from a column or sheet, Outlook drafts / open / send or .eml files | Done |
| + | PDF import: tables of text PDFs (statements, invoices) by header columns, wrapped lines joined, dates and amounts typed (PdfPig, Apache-2.0) | Done |
| + | Multi-condition lookup across sheets or files: several keys, as-of date (rate in force), first / last / sum / count / list, values or XLOOKUP formulas | Done |
| + | Compare three or more sheets or Excel / CSV files on a key (missing where, values agree); Reconcile Sheets reads a file as Sheet A or B | Done |
| + | Stock check: book (closing qty or opening + inward - outward) vs physical count, shortage / excess / not counted / not in books, valued | Done |
| + | SOP page: a standard operating procedure for every module and tool, searchable, open the tool from it, copy or save all as a printable document ([docs/SOP.md](docs/SOP.md)) | Done |
| + | Audit trail: who changed which cell, when, old and new value, kept in a very hidden sheet in the workbook, report and filter | Done |

Only implemented features appear on the ribbon and in the task pane; there are no placeholder buttons.

## Requirements

* Windows 10/11, Microsoft Excel 2013 or later (Microsoft 365 recommended), 32- or 64-bit.
* .NET Framework 4.8 and the VSTO runtime (both ship with current Office).
* To build: Visual Studio 2022 with the **Office/SharePoint development** workload, or VS 2022 Build Tools with
  **Office/SharePoint build tools** and **.NET desktop build tools**. The .NET 8 SDK is needed to run the unit tests.

## Install (users)

Run `ExcelAI-Assistant-<version>.msi` (per user, no administrator rights). See [docs/INSTALL.md](docs/INSTALL.md)
for requirements, silent install, uninstall, the optional local AI model and troubleshooting, and
[docs/USER_GUIDE.md](docs/USER_GUIDE.md) for how to use it.

## Release build and installer (maintainers)

```powershell
.\build\Build-Installer.ps1 -CertificateThumbprint <code-signing cert> -TimestampUrl <timestamp URL>
```

Produces `artifacts\ExcelAI-Assistant-<version>.msi` (signed) plus a SHA-256 file. Details in docs/INSTALL.md.

## Build, register and run (developers)

From a normal PowerShell window in the repository root:

```powershell
.\build\Build-AddIn.ps1
```

This finds MSBuild, creates a per-user development code-signing certificate on first run (`CN=ExcelAI Development`,
needed because VSTO manifests must be signed), builds the solution, runs the unit tests, and registers the add-in for
the current user. Start Excel and open the **Excel AI** ribbon tab.

* Release build: `.\build\Build-AddIn.ps1 -Configuration Release`
* Remove the Excel registration: `.\build\Build-AddIn.ps1 -Unregister`
* In Visual Studio: open `ExcelAI.sln`, set `ExcelAI.AddIn` as the startup project, choose a signing certificate under
  Project Properties > Signing, press F5.
* Optional: set the environment variable `EXCELAI_BUILD_ROOT` to put `bin`/`obj` outside the source tree.

## Tests

```powershell
dotnet test tests\ExcelAI.Tests                    # 125 unit tests: profiling, classification, formulas, pivots, reports, dashboards, cleaning, AI actions, storage
$env:EXCELAI_RUN_1M = "1"; dotnet test tests\ExcelAI.Tests --filter Category=Performance   # includes 1M rows
.\tests\Integration\Run-ExcelIntegrationTests.ps1   # drives real Excel through the add-in (needs the add-in registered)
```

The integration script starts a hidden Excel instance, builds synthetic workbooks in memory (never saved) and checks
range detection, header detection, profiling, PivotTable creation and totals, date grouping, PivotCharts, formula
generation and insertion, dynamic-array spilling, overwrite protection, protected sheets, Excel Tables (structured
references), the task pane, and a large dataset (`-LargeRows 1048575` for 1M rows).

`tools\ExcelAI.UIPreview` renders every task-pane page to PNG with an in-memory fake Excel host, for UI review without Excel.

## Architecture

```
ExcelAI.AddIn      VSTO entry point, Ribbon XML, task panes, all COM interop (ExcelHost, PivotBuilder), automation API
ExcelAI.UI         WPF views and view models (MVVM), composition root (AssistantServices)
ExcelAI.Core       Models and interfaces (IExcelHost, ISettingsStore, IRecommendationRule...), logging, utilities
ExcelAI.Analysis   DatasetProfiler, RoleClassifier, SemanticDictionary, InsightBuilder, RecommendationEngine, AnalysisCache
ExcelAI.Formulas   Formula tokenizer/parser, explainer, validator/optimizer, NL generator, function knowledge base
ExcelAI.Pivot      PivotTable/chart recommendation rules and spec validation
ExcelAI.LocalAI    Action schema + validator, query engine, rule-based / Ollama / llama.cpp intent engines with fallback
ExcelAI.Cleaning   CleaningPlanner (exact change list before anything is written), CombinePlanner (merge by header), Reconciler (two-sheet reconciliation), RuleMatcher (item rules), ColumnSplitter (split planning), AgingAnalyzer (aging buckets), TextExtractor (narration fields), BankMatcher (amount-and-date matching), GstReconciler (books vs GSTR-2B), BudgetAnalyzer (budget vs actual), RowFilter (multi-condition filter), SheetStandardizer (standard format), PayrollCalculator, EmailPlanner / Mailer, PdfTableReader, LookupMerger (multi-condition lookup), MultiCompare / StockReconciler
ExcelAI.Dashboard  Dashboard rule, spec validation and preview numbers (PivotTable semantics)
ExcelAI.Reports    Report rules, ReportBuilder (values + equivalent SUMIFS/COUNTIFS formulas), layout/token resolution
ExcelAI.Storage    SQLite (System.Data.SQLite): settings, history, formula library, saved formulas
```

* Business logic never touches COM: it works on `DatasetSnapshot` (column arrays) and returns specs/results.
  Only `ExcelAI.AddIn` talks to Excel, through `IExcelHost`.
* Reads use bulk `Range.Value2` transfers in ~500k-cell blocks, yielding to Excel between blocks; profiling and
  recommendations run on a background thread with progress and cancellation.
* Writes run inside `ExcelStateScope`, which disables screen updating/events and always restores the user's settings.
  PivotTables are always created on a new sheet; if creation fails the new sheet is removed.
* Formulas are inserted with `Range.Formula2` (dynamic-array aware) and re-validated before insertion. A non-empty
  target cell requires confirmation; protected/locked cells are refused.
* Reports are computed twice from the same request: in C# (preview and "values only" output) and as native
  SUMIFS/COUNTIFS/AVERAGEIFS formulas (live output). Unit tests check the C# numbers against direct calculations
  and validate every generated formula; the integration script checks the live totals in Excel. Reports always go
  to a new sheet, written block by block with calculation suspended; a failed write removes the sheet.
* Dashboards use one PivotCache for every element: helper PivotTables sit in hidden columns of the dashboard sheet
  (no extra sheets), KPI cards read them with GETPIVOTDATA, and slicers/timeline are connected to all PivotTables,
  so one click filters every card, chart and the summary table. Charts plot hidden cells. A failed build removes
  the sheet and its slicer caches.
* All task panes (one per Excel window) share one view model, so view-model state is never written back by
  radio-button groups; `tools\ExcelAI.UIPreview` checks this multi-pane case for the report and dashboard pages.
* Cleaning never writes without a preview and a confirmation. The plan lists every cell change; applying it
  optionally copies the sheet first, skips formula cells (found with SpecialCells), writes only changed cells in
  contiguous runs, deletes blank rows within the data columns only (not whole sheet rows), then uses Excel's own
  Remove Duplicates. Text that Excel would re-interpret ("00123", "12-04-2025", "=x") is written with an
  apostrophe so it stays text. The same rule protects combined data and "formulas to values" on export.
* Consolidating files opens each one read-only and hidden with macros forced off, and closes it afterwards.
* AI chat: a request becomes one JSON instruction from a closed set of actions (Calculate, Summarize, FilterRows,
  FindDuplicates, FindIdsWithValues, GenerateFormula, ExplainFormula, CreatePivot, CreateReport, CreateDashboard,
  CleanData, Analyze, Help). The instruction comes from the built-in rules or from a local model (Ollama `/api/chat`
  with a JSON-schema `format` and `keep_alive`, or llama.cpp `/v1/chat/completions` with a JSON schema).
  `ActionValidator` accepts only those actions, existing columns, known operators and typed values; nothing the
  model returns is executed as code. Numbers come from `QueryEngine` (C#), and anything that changes the workbook
  opens the normal preview page or needs a button press. Only loopback endpoints are accepted. If the model is
  not running, times out, returns invalid JSON or an invalid action, the rules answer instead and say why.
  The prompt includes column names, roles and up to eight example category values, which stay on the computer.
* Analyses are cached per range and invalidated by `SheetChange`.
* Recommendation rules implement `IRecommendationRule`; each can be disabled or weighted in Settings (stored in SQLite).
* Excel feature level is detected by evaluating probe functions (`REGEXTEST`, `VSTACK`, `LET`, `IFS`), so formulas
  match the running Excel; Settings can target an older version for workbooks shared with older Excel.

### Local data

`%LOCALAPPDATA%\ExcelAI\excelai.db` (SQLite; schema in `src\ExcelAI.Storage\Sql`) stores settings, rule weights,
history metadata (titles, counts, sheet names), the formula library and inserted formulas. Cell values are never
stored or logged. Logs: `%LOCALAPPDATA%\ExcelAI\logs` (14 days). If the database cannot be opened the add-in keeps
working with in-memory settings.

## Performance (measured on the development machine: 12 logical cores, 15.7 GB RAM, 64-bit Excel)

| Rows x 7 columns | Profiling + insights (CPU) |
|---|---|
| 10,000 | 0.1 s |
| 100,000 | 0.2 s |
| 1,000,000 | 7.0 s |

Reading from Excel adds time that depends on the machine and Excel build; run the integration script to measure it.
The row limit (default: full sheet on 64-bit Excel, 300,000 rows on 32-bit) is adjustable in Settings, because
1M rows x many columns can use well over 1 GB in 32-bit Excel's limited address space.

## Known limitations

* Distinct Count in PivotTables needs the Data Model and is not offered.
* Date grouping fails (with a warning, individual dates shown) when the date column contains blanks, text or errors.
* Natural-language generation is rule-based: it understands totals, counts, averages, min/max, distinct counts and
  lists, filters, top/bottom N, grouping ("center-wise"), duplicates and lookups, with conditions on categories,
  numbers ("above 5000", "1.5 lakh") and dates ("in March 2025", "between ... and ..."). Phase 8 adds a local model.
* Manifests are signed with a self-signed development certificate; production builds need a real code-signing certificate.

## License

[MIT](LICENSE) - free to use, change and share, including commercially, with the copyright notice kept.
Copyright (c) 2026 Niranjan Mulam. Third-party components: [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
