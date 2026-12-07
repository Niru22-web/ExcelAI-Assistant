using System.Collections.Generic;
using System.Linq;
using System.Text;
using ExcelAI.UI.ViewModels;

namespace ExcelAI.UI.Help
{
    /// <summary>How a SOP's "Open this tool" button starts the tool.</summary>
    public enum SopStart { Page, Analyze, RefreshPivots, None }

    /// <summary>A standard operating procedure for one tool: purpose, prerequisites, steps, output and checks.</summary>
    public sealed class Sop
    {
        public string Id { get; set; }
        public string Module { get; set; }
        public string Title { get; set; }
        public string Ribbon { get; set; }
        public Page Page { get; set; }
        public SopStart Start { get; set; } = SopStart.Page;
        public string Purpose { get; set; }
        public string[] Before { get; set; } = new string[0];
        public string[] Steps { get; set; } = new string[0];
        public string Output { get; set; }
        public string[] Checks { get; set; } = new string[0];

        public string ToText()
        {
            var sb = new StringBuilder();
            sb.AppendLine($"SOP: {Title}  ({Module} module)");
            sb.AppendLine($"Open: {Ribbon}");
            sb.AppendLine();
            sb.AppendLine("Purpose: " + Purpose);
            if (Before.Length > 0) { sb.AppendLine(); sb.AppendLine("Before you start:"); foreach (var b in Before) sb.AppendLine("  - " + b); }
            sb.AppendLine(); sb.AppendLine("Steps:");
            for (int i = 0; i < Steps.Length; i++) sb.AppendLine($"  {i + 1}. {Steps[i]}");
            sb.AppendLine(); sb.AppendLine("Result: " + Output);
            if (Checks.Length > 0) { sb.AppendLine(); sb.AppendLine("Checks and tips:"); foreach (var c in Checks) sb.AppendLine("  - " + c); }
            return sb.ToString();
        }
    }

    /// <summary>The SOPs of every module and tool of the add-in, in ribbon order.</summary>
    public static class SopLibrary
    {
        public static readonly string[] Modules = { "Assistant", "Analyze", "Build", "Data", "Tools", "Options" };

        public static IReadOnlyList<Sop> All { get; } = Build();

        private static string[] L(params string[] s) => s;

        private static List<Sop> Build() => new List<Sop>
        {
            // ---------------------------------------------------------------- Assistant
            new Sop
            {
                Id = "home", Module = "Assistant", Title = "Home and the assistant pane", Ribbon = "Excel AI > Assistant / Home", Page = Page.Home,
                Purpose = "Open the assistant, see which workbook, sheet and cell it is working on, and start common actions.",
                Steps = L("Click Excel AI > Assistant to show or hide the pane on the right.",
                          "Click Home: check the workbook, sheet and cell shown at the top.",
                          "Use a quick action or a top recommendation, or open any tool from its ribbon button.",
                          "Recent activity lists what was done in this workbook (also under Settings > History)."),
                Output = "The pane shows the page of the button you clicked; nothing in the workbook changes.",
                Checks = L("Every tool opens from its own ribbon button; the pane has no tab row.",
                           "If Excel says it is busy, finish editing the cell (Enter or Esc) and try again.")
            },
            new Sop
            {
                Id = "chat", Module = "Analyze", Title = "AI Chat", Ribbon = "Excel AI > AI Chat", Page = Page.Chat,
                Purpose = "Ask questions about the data in plain language: totals, X-wise summaries, which X is highest, monthly trends and growth, this month vs last month, forecasts, duplicates, matching rows, formulas.",
                Before = L("Click a cell inside the data (one header row).", "Optional: a local AI model under Settings > Local AI. Without it, built-in rules answer."),
                Steps = L("Click Excel AI > AI Chat.",
                          "Type the request, e.g. \"Show me center-wise revenue\" or \"Total amount for Pune where status is Paid in March 2025\".",
                          "Or ask about time: \"Monthly trend of revenue\", \"Compare revenue this month vs last month by center\", \"Forecast revenue for the next 6 months\".",
                          "Read how the request was understood (built-in rules or the local model) and check the numbers.",
                          "Follow up in a few words (\"now only for Mumbai\", \"same by month\", \"top 3\", \"forecast it\") or click a question under Ask next.",
                          "Use the buttons on the answer: Preview as PivotTable, Select rows, Insert formula, Create forecast sheet, or open the report / dashboard preview."),
                Output = "An answer with the figures, the rows counted and the Excel formula; the workbook changes only when you press Insert or Create.",
                Checks = L("Numbers are always calculated from your data, not by the model.", "Nothing is sent outside this computer.")
            },
            // ---------------------------------------------------------------- Analyze
            new Sop
            {
                Id = "analyze", Module = "Analyze", Title = "Analyze data", Ribbon = "Excel AI > Analyze Data", Page = Page.Data, Start = SopStart.Analyze,
                Purpose = "Profile a data range and get recommended PivotTables, charts, formulas and data-quality insights. Most other tools start from this.",
                Before = L("The data has one header row (title rows above are fine).", "Select the whole range if it contains blank rows; otherwise one cell is enough."),
                Steps = L("Click any cell inside the data.",
                          "Click Excel AI > Analyze Data. Large sheets show progress; Cancel stops it.",
                          "Read the Dataset profile: range, rows, columns, blanks, duplicate rows.",
                          "Review Insights: duplicates, blanks, numbers or dates stored as text, spelling variants, outliers. Use Go to row / Select rows to see them.",
                          "Check the Columns list: each column's type and role.",
                          "Use a Recommended action (PivotTable, chart, formula, report) with its Preview button."),
                Output = "The Data page with profile, insights and ranked recommendations. The sheet is only read.",
                Checks = L("Re-analyze after changing the data; an unchanged range reuses the earlier result.", "If insights show text numbers or spelling variants, run Data Cleaning first.")
            },
            // ---------------------------------------------------------------- Build
            new Sop
            {
                Id = "formulas", Module = "Build", Title = "Formula Assistant", Ribbon = "Excel AI > Formula Assistant", Page = Page.Formulas,
                Purpose = "Write formulas from plain English, or explain and check an existing formula.",
                Before = L("Analyze the data first so your real column names are used.", "Select the empty cell where the formula should go."),
                Steps = L("Click Excel AI > Formula Assistant.",
                          "Generate: describe the calculation, e.g. \"total amount for Pune where status is Paid\" or \"count of unique customer\".",
                          "Compare the alternatives (SUMIFS, SUMPRODUCT, FILTER...) and the Excel version each needs.",
                          "Click Insert into active cell. If the cell is not empty you are asked first.",
                          "Explain and check: click a cell with a formula and press Read active cell (or paste a formula).",
                          "Read the step-by-step explanation, the problems found and the suggested improvements (e.g. VLOOKUP to XLOOKUP)."),
                Output = "The formula in the active cell, or an explanation with fixes.",
                Checks = L("Dynamic-array formulas need empty cells below / right to spill.", "Set Settings > Target Excel version if others use older Excel.")
            },
            new Sop
            {
                Id = "pivot", Module = "Build", Title = "PivotTable", Ribbon = "Excel AI > PivotTable", Page = Page.PivotTables,
                Purpose = "Create a native Excel PivotTable (and PivotChart) from a recommendation, after previewing and editing it.",
                Before = L("Analyze the data first."),
                Steps = L("Click Excel AI > PivotTable (or Preview and create on a recommendation).",
                          "Choose a suggested PivotTable.",
                          "In Preview and edit: rename it, add or remove fields in Rows / Columns / Values / Filters, change Sum / Count / Average, group dates by month / quarter / year, keep the top N, add a chart.",
                          "Fix any problem shown in red.",
                          "Click Create PivotTable on a new sheet."),
                Output = "A PivotTable (and PivotChart) on a new sheet. The data is not changed.",
                Checks = L("Refresh later with Refresh PivotTables after the data changes.")
            },
            new Sop
            {
                Id = "refresh", Module = "Build", Title = "Refresh PivotTables", Ribbon = "Excel AI > Refresh PivotTables", Page = Page.PivotTables, Start = SopStart.RefreshPivots,
                Purpose = "Refresh every PivotTable and dashboard in the workbook after the data changes.",
                Steps = L("Update the source data.", "Click Excel AI > Refresh PivotTables.", "Check the message: how many PivotTables were refreshed."),
                Output = "All PivotTables, PivotCharts, KPI cards and slicers show the new data.",
                Checks = L("Each data cache is refreshed once, so large workbooks refresh faster than one by one.")
            },
            new Sop
            {
                Id = "reports", Module = "Build", Title = "Reports (MIS)", Ribbon = "Excel AI > Reports", Page = Page.Reports,
                Purpose = "Build MIS and operational reports: Financial / Monthly MIS, category performance, billing pending, productivity, variance, top / bottom 10.",
                Before = L("Analyze the data first. Only reports your columns support are offered (e.g. Monthly MIS needs dates of two months or more)."),
                Steps = L("Click Excel AI > Reports (or Preview report on a recommendation).",
                          "Choose the report.",
                          "Check or change Group by, Measure and Date.",
                          "Choose Live formulas (SUMIFS that update with the data) or Values only (a fixed snapshot).",
                          "Click Create report on a new sheet."),
                Output = "A formatted report on a new sheet. The data is not changed.",
                Checks = L("Top / bottom lists are chosen when created; recreate the report to refresh them.", "On very large data, Values only keeps the workbook fast.")
            },
            new Sop
            {
                Id = "dashboard", Module = "Build", Title = "Dashboard", Ribbon = "Excel AI > Dashboard", Page = Page.Dashboard,
                Purpose = "Build an interactive dashboard: KPI cards, trend / category / share / top charts, a summary table and slicers.",
                Before = L("Analyze the data first.", "The date column should hold real dates (no text or blanks) for the monthly trend and timeline."),
                Steps = L("Click Excel AI > Dashboard.",
                          "Set the Title and Measure (\"(none)\" counts records).",
                          "Choose the Date, Category chart, Share chart and Top performers.",
                          "Tick up to four Slicers, and the Date timeline and Summary table if needed.",
                          "Check the preview, then click Create dashboard on a new sheet."),
                Output = "A dashboard sheet whose cards, charts and table all follow the slicers.",
                Checks = L("Do not edit the hidden PivotTables that feed it.", "Refresh with Refresh PivotTables after the data changes.")
            },
            // ---------------------------------------------------------------- Data
            new Sop
            {
                Id = "clean", Module = "Data", Title = "Data Cleaning", Ribbon = "Excel AI > Data Cleaning", Page = Page.Clean,
                Purpose = "Fix extra spaces, spelling variants, numbers and dates stored as text, blank rows and duplicates - with a preview and a backup.",
                Before = L("Analyze the data (select the whole range if it has blank rows)."),
                Steps = L("Click Excel AI > Data Cleaning. Only the problems found are listed, already ticked.",
                          "Untick what you do not want; optionally standardize case, one date format, remove blank or duplicate rows.",
                          "Click Preview changes and check every before / after value.",
                          "Keep Save a backup copy ticked, click Apply changes and confirm.",
                          "Check the result (the data is analyzed again)."),
                Output = "Cleaned data in place, and a backup copy of the sheet.",
                Checks = L("Excel's Undo cannot reverse add-in changes - keep the backup until you have checked.", "Formula cells are never changed.", "Find blank cells / rows with missing required values without changing anything.")
            },
            new Sop
            {
                Id = "reconcile", Module = "Data", Title = "Reconcile two sheets (or a sheet and a file)", Ribbon = "Excel AI > Reconcile Sheets", Page = Page.Reconcile,
                Purpose = "Match the records of two lists on key columns and compare chosen columns: matched, mismatched, only in A, only in B.",
                Before = L("Both lists have a header row and a key column (e.g. Invoice No).", "The second list can be another sheet or an Excel / CSV file (File... link)."),
                Steps = L("Click Excel AI > Reconcile Sheets and choose Sheet A (or File...).",
                          "Tick Match with a second sheet and choose Sheet B (or File...); Match records on: Key columns.",
                          "Pair the columns: same or similar names are paired; pick a column in either list to pair different names.",
                          "Tick the Key column(s), the columns to Compare, and Show for columns you only want to see (e.g. Narration).",
                          "Set the tolerance and the sign rule (Same / Opposite / Ignore sign).",
                          "Choose what to show on the sheet (summaries, which records).",
                          "Click Reconcile, check the counts, then Create reconciliation sheet."),
                Output = "A new sheet with the record summary, column-wise reconciliation, group-wise totals (if chosen) and every record with its status.",
                Checks = L("Neither sheet nor file is changed.", "If most differences are the same amount with opposite signs, use Opposite signs.", "Duplicate keys are paired in order - add another key column if warned.")
            },
            new Sop
            {
                Id = "bank", Module = "Data", Title = "Bank reconciliation (amount and date)", Ribbon = "Excel AI > Reconcile Sheets > Amount and date", Page = Page.Reconcile,
                Purpose = "Match a bank statement with the ledger when there is no common ID: by reference, amount and date, and split payments.",
                Before = L("Statement and ledger in this workbook (or one as a file); use PDF Import first for a PDF statement."),
                Steps = L("Open Reconcile Sheets; Sheet A = bank statement, tick Match with a second sheet, Sheet B = ledger.",
                          "Match records on: Amount and date.",
                          "Check the columns: date, Amount or Debit / Credit, Reference (UTR, cheque) and Narration of each sheet.",
                          "Check the sign (a bank credit is usually a ledger debit: Opposite signs), days apart (default 3), tolerance and split payments.",
                          "Click Reconcile and review matched, unmatched and the difference explained.",
                          "Click Create bank reconciliation sheet."),
                Output = "Matching summary, reconciliation statement and every entry (unmatched first) with Match ID and how it matched.",
                Checks = L("Investigate unmatched entries first; they explain the balance difference.", "Same reference with a different amount shows as Amount differs.")
            },
            new Sop
            {
                Id = "gst", Module = "Data", Title = "GST reconciliation (books vs GSTR-2B)", Ribbon = "Excel AI > Reconcile Sheets > GST invoices", Page = Page.Reconcile,
                Purpose = "Match the purchase register with GSTR-2B: GSTIN + invoice no., taxable value and each tax head; find ITC at risk.",
                Before = L("Copy the B2B sheet of the GSTR-2B Excel from the GST portal into the workbook (the portal headers are read as they are)."),
                Steps = L("Open Reconcile Sheets; Sheet A = purchase register, tick Match with a second sheet, Sheet B = GSTR-2B.",
                          "Match records on: GST invoices.",
                          "Check the columns: GSTIN, invoice no., taxable value, date, IGST, CGST, SGST, cess, supplier name.",
                          "Choose the matching rules (ignore prefix / year in invoice numbers, match on GSTIN + date + value) and tolerance (default Rs 1).",
                          "Click Reconcile; review only in register (ITC at risk), only in GSTR-2B (not booked) and mismatches with reasons.",
                          "Click Create GST reconciliation sheet."),
                Output = "Summary per status, supplier-wise follow-up table and every invoice with both sides' values.",
                Checks = L("Follow up suppliers with invoices only in the register.", "Invalid GSTINs (format or check digit) are reported.")
            },
            new Sop
            {
                Id = "itemrules", Module = "Data", Title = "Item rules (Reco sheet)", Ribbon = "Excel AI > Reconcile Sheets > Item rules", Page = Page.Reconcile,
                Purpose = "Pick the records whose Description / Item matches saved rules (Starts With, Contains, Exact, Ends With) into the Reco sheet each month.",
                Before = L("The records sheet (e.g. FIN 14) has an item / description column and a Transaction ID."),
                Steps = L("Open Reconcile Sheets, choose Sheet A and tick Item rules.",
                          "Choose the Item column and optionally the Entry By column.",
                          "Add rules (+ Add rule, Add next to a found item, or Import from a sheet: Item Pattern | Match | Entry By).",
                          "Choose the Reco sheet and the Transaction ID column.",
                          "Click Reconcile, check counts per rule and the new records.",
                          "Click Add ... new record(s)."),
                Output = "New matching records appended to the Reco sheet with Matched Rule, Source and Added On.",
                Checks = L("Existing Reco rows and your remarks are never changed or added again.", "Rules are saved: next month only choose the new sheet.")
            },
            new Sop
            {
                Id = "lookup", Module = "Data", Title = "Lookup (multi-condition)", Ribbon = "Excel AI > Lookup", Page = Page.Lookup,
                Purpose = "Bring columns from a master, rate list or mapping where several columns match, optionally the value in force on a date.",
                Before = L("Your sheet and the master both have header rows and the matching columns (e.g. Center and Item)."),
                Steps = L("Click Excel AI > Lookup.",
                          "Add columns to: your sheet. Look up in: the master sheet, or File... for another Excel / CSV file.",
                          "Check Match when: each pair of columns that must be equal; + Add a condition for more.",
                          "Optional: tick As of a date and choose your date and the effective-from date.",
                          "Tick the columns to bring; choose what to do with several matches and what a no-match shows.",
                          "Optional: Write live XLOOKUP formulas (Excel 2021 / 365, same workbook, no as-of date).",
                          "Click Preview, check the samples, then Add the columns."),
                Output = "New columns after your data with the looked-up values or formulas.",
                Checks = L("Check the no-match count: usually a spelling or code difference in the master.", "A column with the same name is replaced only after you confirm.")
            },
            new Sop
            {
                Id = "compare", Module = "Data", Title = "Compare several sheets or files", Ribbon = "Excel AI > Compare Sources", Page = Page.Compare,
                Purpose = "Compare three or more lists on a key (books, bank, portal; or three months): which keys are missing where and whether amounts agree.",
                Before = L("Each list has a key column; for amounts, a value column in every list."),
                Steps = L("Click Excel AI > Compare Sources.",
                          "For each source choose the sheet (or + Add a file...), its Key and optionally its Value column.",
                          "+ Add a sheet for more sources; Remove for extra ones.",
                          "Set the tolerance for values.",
                          "Click Compare and review the status chips and the problem keys.",
                          "Click Create comparison sheet."),
                Output = "A sheet listing every key with Yes / No per source, the values, the largest difference and the status.",
                Checks = L("Duplicate keys in one source are added up and reported.", "The sources are only read.")
            },
            new Sop
            {
                Id = "filter", Module = "Data", Title = "Filter Records", Ribbon = "Excel AI > Filter Records", Page = Page.Filter,
                Purpose = "Pick the records that meet several conditions and copy them to a new sheet or mark them Yes / No.",
                Steps = L("Click Excel AI > Filter Records and choose the sheet.",
                          "Add conditions: column, operator (equals, contains, is one of, greater than, between, is blank...) and value.",
                          "Choose All conditions (AND) or Any condition (OR).",
                          "Choose the result: a new sheet, or a Yes / No column.",
                          "Click Preview: check the count and how many each condition matches.",
                          "Apply; optionally Save filter for next month."),
                Output = "A new sheet with the matching records, or a Yes / No column after the data.",
                Checks = L("Enter dates like 01-04-2026; values for 'is one of' are separated by commas.")
            },
            new Sop
            {
                Id = "split", Module = "Data", Title = "Column Split", Ribbon = "Excel AI > Column Split", Page = Page.Split,
                Purpose = "Create one worksheet or Excel file per value of a column (Center, Employee, Client, Status).",
                Steps = L("Click Excel AI > Column Split and choose the sheet and the Split by column.",
                          "Tick the values needed; decide on blank values and Only rows visible in the current filter.",
                          "Choose Separate worksheets, or Separate Excel files in a folder (optionally ZIP); add a name prefix if needed.",
                          "Check the preview line (values, records, sheets / files).",
                          "Click Split and confirm (existing sheets / files that would be replaced are listed)."),
                Output = "One sheet or file per value, with the header, formats and widths of the source.",
                Checks = L("The source sheet is never changed.", "Formulas referring to other rows are copied as values.")
            },
            new Sop
            {
                Id = "aging", Module = "Data", Title = "Aging Analysis", Ribbon = "Excel AI > Aging Analysis", Page = Page.Aging,
                Purpose = "Show how long receivables, payables or pending items are overdue, in buckets, with totals per customer.",
                Steps = L("Click Excel AI > Aging Analysis and choose the sheet and date column.",
                          "Say whether the date is the due date, or the invoice date plus credit days.",
                          "Choose the Amount, Group by (customer / party) and the statuses to age (paid ones are unticked).",
                          "Set As of (e.g. month end) and the bucket limits, e.g. 30, 60, 90, 180.",
                          "Click Preview, check the totals, then Create aging sheet."),
                Output = "Aging summary, key figures, customer-wise aging and every record with days overdue and bucket.",
                Checks = L("Records without a valid date are listed as No date.", "Follow up the oldest buckets first.")
            },
            new Sop
            {
                Id = "extract", Module = "Data", Title = "Text Extraction", Ribbon = "Excel AI > Text Extraction", Page = Page.Extract,
                Purpose = "Take UTR / reference, invoice and cheque numbers, GSTIN, PAN, dates, amounts and more out of a narration column.",
                Steps = L("Click Excel AI > Text Extraction; choose the sheet and the narration / description column.",
                          "Tick the fields to extract (the ones found are ticked) and rename output columns if needed.",
                          "Optional: add your own fields (text after a word, part of the text, pattern).",
                          "Choose first value or all values, and new columns on this sheet or a new sheet.",
                          "Click Preview, check the first rows, then Extract and confirm."),
                Output = "New columns with the extracted values.",
                Checks = L("Re-running with the same column names replaces them only after you confirm.")
            },
            new Sop
            {
                Id = "budget", Module = "Data", Title = "Budget vs Actual", Ribbon = "Excel AI > Budget vs Actual", Page = Page.Budget,
                Purpose = "Compare actual amounts with the budget per account head / department for a period, with variance and status.",
                Steps = L("Click Excel AI > Budget vs Actual; choose the Actual sheet and the Budget sheet.",
                          "Compare by: the line column in each sheet (e.g. Account Head), optionally a second level (Center).",
                          "Choose the actual Amount and Date columns.",
                          "Say how the budget is laid out: one amount per line, one column per month, or one row per month.",
                          "Choose the period (from / to month), expense or income, and the on-track range.",
                          "Click Compare, review the lines, then Create budget vs actual sheet."),
                Output = "Summary, variance table with chart, month-wise totals and a month-by-line table.",
                Checks = L("'No budget' lines are often a name written differently in the two sheets.")
            },
            new Sop
            {
                Id = "forecast", Module = "Analyze", Title = "Forecast", Ribbon = "Excel AI > Forecast", Page = Page.Forecast,
                Purpose = "Forecast a value (sales, collections, expenses, quantity) for the coming periods from its history, in total or per center / product, with a low-high range.",
                Before = L("A sheet with a date column and a value column: one row per transaction or one row per month.", "At least 4 periods of history; 2 full years for a seasonal pattern."),
                Steps = L("Click Excel AI > Forecast (or ask the chat, e.g. \"forecast sales for the next 6 months\").",
                          "Choose the sheet; check the suggested Date and Value columns. Optionally choose Per (e.g. Center) for one forecast per center.",
                          "Choose whether the values are added up (sales, expenses) or averaged (prices, rates) per period.",
                          "Enter the periods ahead and the period (Auto picks months for most data). Keep Method on Auto.",
                          "Click Forecast; read the method used, its accuracy, the chart and the table.",
                          "Click Create forecast sheet."),
                Output = "A sheet with the summary, the methods compared, history and forecast with low / high and a chart, and per-group tables.",
                Checks = L("Accuracy is measured on the last part of your own history that the methods did not see.", "An incomplete last month is left out (the result says so); untick the option to keep it.", "A one-off spike or a change of business pattern is not predicted; read the range, not just the forecast.")
            },
            new Sop
            {
                Id = "format", Module = "Data", Title = "Format Sheets", Ribbon = "Excel AI > Format Sheets", Page = Page.Format,
                Purpose = "Give many reports one standard look: font, header, number formats, borders, widths, frozen header, filters.",
                Steps = L("Click Excel AI > Format Sheets.",
                          "Tick the sheets, and/or Also format every Excel file in a folder (saved as copies in 'Formatted').",
                          "Set the standard: font, header fill, amount / number / date formats, borders, widths, freeze, filter, gridlines.",
                          "Click Apply standard format and confirm.",
                          "Optional: Save as my standard."),
                Output = "Formatted sheets (or file copies) and a list of results per sheet.",
                Checks = L("Values are never changed; formatting cannot be undone with Ctrl+Z.")
            },
            new Sop
            {
                Id = "automate", Module = "Data", Title = "Automate", Ribbon = "Excel AI > Automate", Page = Page.Automate,
                Purpose = "Auto format a range, combine sheets, consolidate files, format as a table, and export a sheet.",
                Steps = L("Click Excel AI > Automate and choose the task.",
                          "Auto formatting: choose Selected cells or Entire sheet and the width / height / border options, then apply and confirm.",
                          "Combine worksheets: tick the sheets; they are stacked by header name with a Source column.",
                          "Consolidate Excel files: add the files; the first sheet of each is stacked.",
                          "Export the active sheet to PDF, a workbook (values) or CSV."),
                Output = "A Combined / Consolidated data sheet, formatted range, or exported file.",
                Checks = L("Source files are opened read-only and not changed.")
            },
            // ---------------------------------------------------------------- Tools
            new Sop
            {
                Id = "payroll", Module = "Tools", Title = "Payroll", Ribbon = "Excel AI > Payroll", Page = Page.Payroll,
                Purpose = "Calculate the month's salary: earnings for paid days, PF, ESIC, professional tax, TDS, net pay and employer cost.",
                Before = L("A salary sheet with one row per employee: name / ID, Basic, other earnings, LOP or paid days, deductions."),
                Steps = L("Click Excel AI > Payroll; choose the salary sheet and the month.",
                          "Check the columns: employee, Basic (and DA), paid / LOP days, earnings and other deductions.",
                          "Check the statutory rules: PF, ESIC, professional tax state, TDS mode.",
                          "Click Calculate and check gross, deductions and net per employee.",
                          "Click Create payroll register."),
                Output = "Payroll register and the payments due (PF, ESIC, PT, TDS, net pay transfer).",
                Checks = L("Check the rates against the current rules before paying.", "The TDS estimate is an estimate only.")
            },
            new Sop
            {
                Id = "email", Module = "Tools", Title = "Email Reports", Ribbon = "Excel AI > Email Reports", Page = Page.Email,
                Purpose = "Send each Center / customer / manager only their rows, as an attachment and/or a table in the email.",
                Before = L("Email addresses in a column of the data, or in a recipients sheet keyed on the same value.", "Outlook on this PC for drafts; otherwise .eml files."),
                Steps = L("Click Excel AI > Email Reports; choose the data sheet and One email per (e.g. Center).",
                          "Choose the recipients: an email column, or a recipients sheet with the key, email, CC and name.",
                          "Write the subject and text (placeholders {Value} {Name} {Rows} {Total} {Month}); choose attachment and/or table.",
                          "Choose delivery: Outlook drafts (default), open each, send now, or .eml files.",
                          "Click Prepare emails, untick any not wanted, then create them."),
                Output = "One email per value with only its rows; values without a valid address are skipped and listed.",
                Checks = L("Nothing is sent unless you choose Send now and confirm.", "Check a couple of drafts before sending.")
            },
            new Sop
            {
                Id = "pdf", Module = "Tools", Title = "PDF Import", Ribbon = "Excel AI > PDF Import", Page = Page.Pdf,
                Purpose = "Take the table out of a text PDF (bank statement, invoice lines, ledger) into a new sheet.",
                Steps = L("Click Excel AI > PDF Import and Browse to the PDF; optionally enter pages (e.g. 1-3, 5).",
                          "Keep Rows start with a date for statements; tick Join wrapped text for invoices.",
                          "Click Read the PDF and check the columns and first rows.",
                          "Click Import to a new sheet."),
                Output = "An Excel Table with real dates and numbers and the page of each row.",
                Checks = L("Scanned PDFs (images) have no text and cannot be read.", "Compare the closing balance with the PDF.")
            },
            new Sop
            {
                Id = "stock", Module = "Tools", Title = "Stock Check", Ribbon = "Excel AI > Stock Check", Page = Page.Stock,
                Purpose = "Compare book stock with the physical count per item: shortage, excess, not counted, not in books, valued.",
                Before = L("Book stock: a stock summary (closing qty) or a stock ledger (opening, inward, outward).", "Physical count: item and counted quantity (several locations are added)."),
                Steps = L("Click Excel AI > Stock Check.",
                          "Choose the book stock sheet (or File...): item, description, and either Closing quantity or Opening + inward - outward; optionally Rate.",
                          "Choose the physical count sheet (or File...): item and counted qty.",
                          "Set Ignore differences up to (qty) if small differences are acceptable.",
                          "Click Check and review the shortage and excess value.",
                          "Click Create stock check sheet."),
                Output = "A table of every item with book qty, physical qty, difference, value and status.",
                Checks = L("Recount items with large differences before adjusting the books.", "Items 'Not in books' often have a different code.")
            },
            new Sop
            {
                Id = "audit", Module = "Tools", Title = "Audit Trail", Ribbon = "Excel AI > Audit Trail", Page = Page.Audit,
                Purpose = "Record who changed which cell, when, and from what to what, inside the workbook.",
                Steps = L("Open the workbook to track and click Excel AI > Audit Trail.",
                          "Click Start tracking and confirm.",
                          "Work as usual and save; entries are written to a hidden log sheet when you save.",
                          "To review: open Audit Trail, type in Find (user, sheet, cell or value).",
                          "Click Create audit report sheet for a visible, filterable copy.",
                          "Stop tracking keeps the log; Clear the log deletes it after confirmation."),
                Output = "A log of changes kept in the workbook, and an audit report sheet on request.",
                Checks = L("The old value is known when the cell was selected before editing (normal typing).", "It records edits made with the add-in loaded; it is not a protection.")
            },
            // ---------------------------------------------------------------- Options
            new Sop
            {
                Id = "settings", Module = "Options", Title = "Settings", Ribbon = "Excel AI > Settings", Page = Page.Settings,
                Purpose = "Set the target Excel version, analysis limits, recommendation rules and the local AI model; see history and logs.",
                Steps = L("Click Excel AI > Settings.",
                          "Choose the Target Excel version used by the people who open the workbooks.",
                          "Adjust Maximum rows to analyze and Number of recommendations if needed.",
                          "Optional Local AI: choose the engine (Ollama / llama.cpp), model, Test connection, Save AI settings.",
                          "Use History, Open log folder or Open data folder when needed."),
                Output = "Saved preferences used by every tool.",
                Checks = L("Only a model on this computer (localhost) can be used.")
            }
        };

        /// <summary>All SOPs as a Markdown document (docs/SOP.md is generated from this).</summary>
        public static string ToMarkdown()
        {
            var sb = new StringBuilder();
            sb.AppendLine("# Excel AI Assistant - Standard Operating Procedures");
            sb.AppendLine();
            sb.AppendLine("One SOP per tool, grouped by the module (ribbon group) of the Excel AI tab. The same SOPs are in the add-in: Excel AI > SOP.");
            sb.AppendLine();
            foreach (var m in Modules)
            {
                var list = All.Where(s => s.Module == m).ToList();
                if (list.Count == 0) continue;
                sb.AppendLine($"## {m} module");
                sb.AppendLine();
                foreach (var s in list)
                {
                    sb.AppendLine($"### {s.Title}");
                    sb.AppendLine();
                    sb.AppendLine($"**Open:** {s.Ribbon}  ");
                    sb.AppendLine($"**Purpose:** {s.Purpose}");
                    sb.AppendLine();
                    if (s.Before.Length > 0) { sb.AppendLine("**Before you start**"); sb.AppendLine(); foreach (var b in s.Before) sb.AppendLine("- " + b); sb.AppendLine(); }
                    sb.AppendLine("**Steps**"); sb.AppendLine();
                    for (int i = 0; i < s.Steps.Length; i++) sb.AppendLine($"{i + 1}. {s.Steps[i]}");
                    sb.AppendLine();
                    sb.AppendLine($"**Result:** {s.Output}");
                    sb.AppendLine();
                    if (s.Checks.Length > 0) { sb.AppendLine("**Checks and tips**"); sb.AppendLine(); foreach (var c in s.Checks) sb.AppendLine("- " + c); sb.AppendLine(); }
                }
            }
            return sb.ToString();
        }
    }
}
