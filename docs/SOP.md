# Excel AI Assistant - Standard Operating Procedures

One SOP per tool, grouped by the module (ribbon group) of the Excel AI tab. The same SOPs are in the add-in: Excel AI > SOP.

## Assistant module

### Home and the assistant pane

**Open:** Excel AI > Assistant / Home  
**Purpose:** Open the assistant, see which workbook, sheet and cell it is working on, and start common actions.

**Steps**

1. Click Excel AI > Assistant to show or hide the pane on the right.
2. Click Home: check the workbook, sheet and cell shown at the top.
3. Use a quick action or a top recommendation, or open any tool from its ribbon button.
4. Recent activity lists what was done in this workbook (also under Settings > History).

**Result:** The pane shows the page of the button you clicked; nothing in the workbook changes.

**Checks and tips**

- Every tool opens from its own ribbon button; the pane has no tab row.
- If Excel says it is busy, finish editing the cell (Enter or Esc) and try again.

## Analyze module

### AI Chat

**Open:** Excel AI > AI Chat  
**Purpose:** Ask questions about the data in plain language: totals, X-wise summaries, which X is highest, monthly trends and growth, this month vs last month, forecasts, duplicates, matching rows, formulas.

**Before you start**

- Click a cell inside the data (one header row).
- Optional: a local AI model under Settings > Local AI. Without it, built-in rules answer.

**Steps**

1. Click Excel AI > AI Chat.
2. Type the request, e.g. "Show me center-wise revenue" or "Total amount for Pune where status is Paid in March 2025".
3. Or ask about time: "Monthly trend of revenue", "Compare revenue this month vs last month by center", "Forecast revenue for the next 6 months".
4. Read how the request was understood (built-in rules or the local model) and check the numbers.
5. Follow up in a few words ("now only for Mumbai", "same by month", "top 3", "forecast it") or click a question under Ask next.
6. Use the buttons on the answer: Preview as PivotTable, Select rows, Insert formula, Create forecast sheet, or open the report / dashboard preview.

**Result:** An answer with the figures, the rows counted and the Excel formula; the workbook changes only when you press Insert or Create.

**Checks and tips**

- Numbers are always calculated from your data, not by the model.
- Nothing is sent outside this computer.

### Analyze data

**Open:** Excel AI > Analyze Data  
**Purpose:** Profile a data range and get recommended PivotTables, charts, formulas and data-quality insights. Most other tools start from this.

**Before you start**

- The data has one header row (title rows above are fine).
- Select the whole range if it contains blank rows; otherwise one cell is enough.

**Steps**

1. Click any cell inside the data.
2. Click Excel AI > Analyze Data. Large sheets show progress; Cancel stops it.
3. Read the Dataset profile: range, rows, columns, blanks, duplicate rows.
4. Review Insights: duplicates, blanks, numbers or dates stored as text, spelling variants, outliers. Use Go to row / Select rows to see them.
5. Check the Columns list: each column's type and role.
6. Use a Recommended action (PivotTable, chart, formula, report) with its Preview button.

**Result:** The Data page with profile, insights and ranked recommendations. The sheet is only read.

**Checks and tips**

- Re-analyze after changing the data; an unchanged range reuses the earlier result.
- If insights show text numbers or spelling variants, run Data Cleaning first.

### Forecast

**Open:** Excel AI > Forecast  
**Purpose:** Forecast a value (sales, collections, expenses, quantity) for the coming periods from its history, in total or per center / product, with a low-high range.

**Before you start**

- A sheet with a date column and a value column: one row per transaction or one row per month.
- At least 4 periods of history; 2 full years for a seasonal pattern.

**Steps**

1. Click Excel AI > Forecast (or ask the chat, e.g. "forecast sales for the next 6 months").
2. Choose the sheet; check the suggested Date and Value columns. Optionally choose Per (e.g. Center) for one forecast per center.
3. Choose whether the values are added up (sales, expenses) or averaged (prices, rates) per period.
4. Enter the periods ahead and the period (Auto picks months for most data). Keep Method on Auto.
5. Click Forecast; read the method used, its accuracy, the chart and the table.
6. Click Create forecast sheet.

**Result:** A sheet with the summary, the methods compared, history and forecast with low / high and a chart, and per-group tables.

**Checks and tips**

- Accuracy is measured on the last part of your own history that the methods did not see.
- An incomplete last month is left out (the result says so); untick the option to keep it.
- A one-off spike or a change of business pattern is not predicted; read the range, not just the forecast.

## Build module

### Formula Assistant

**Open:** Excel AI > Formula Assistant  
**Purpose:** Write formulas from plain English, or explain and check an existing formula.

**Before you start**

- Analyze the data first so your real column names are used.
- Select the empty cell where the formula should go.

**Steps**

1. Click Excel AI > Formula Assistant.
2. Generate: describe the calculation, e.g. "total amount for Pune where status is Paid" or "count of unique customer".
3. Compare the alternatives (SUMIFS, SUMPRODUCT, FILTER...) and the Excel version each needs.
4. Click Insert into active cell. If the cell is not empty you are asked first.
5. Explain and check: click a cell with a formula and press Read active cell (or paste a formula).
6. Read the step-by-step explanation, the problems found and the suggested improvements (e.g. VLOOKUP to XLOOKUP).

**Result:** The formula in the active cell, or an explanation with fixes.

**Checks and tips**

- Dynamic-array formulas need empty cells below / right to spill.
- Set Settings > Target Excel version if others use older Excel.

### PivotTable

**Open:** Excel AI > PivotTable  
**Purpose:** Create a native Excel PivotTable (and PivotChart) from a recommendation, after previewing and editing it.

**Before you start**

- Analyze the data first.

**Steps**

1. Click Excel AI > PivotTable (or Preview and create on a recommendation).
2. Choose a suggested PivotTable.
3. In Preview and edit: rename it, add or remove fields in Rows / Columns / Values / Filters, change Sum / Count / Average, group dates by month / quarter / year, keep the top N, add a chart.
4. Fix any problem shown in red.
5. Click Create PivotTable on a new sheet.

**Result:** A PivotTable (and PivotChart) on a new sheet. The data is not changed.

**Checks and tips**

- Refresh later with Refresh PivotTables after the data changes.

### Refresh PivotTables

**Open:** Excel AI > Refresh PivotTables  
**Purpose:** Refresh every PivotTable and dashboard in the workbook after the data changes.

**Steps**

1. Update the source data.
2. Click Excel AI > Refresh PivotTables.
3. Check the message: how many PivotTables were refreshed.

**Result:** All PivotTables, PivotCharts, KPI cards and slicers show the new data.

**Checks and tips**

- Each data cache is refreshed once, so large workbooks refresh faster than one by one.

### Reports (MIS)

**Open:** Excel AI > Reports  
**Purpose:** Build MIS and operational reports: Financial / Monthly MIS, category performance, billing pending, productivity, variance, top / bottom 10.

**Before you start**

- Analyze the data first. Only reports your columns support are offered (e.g. Monthly MIS needs dates of two months or more).

**Steps**

1. Click Excel AI > Reports (or Preview report on a recommendation).
2. Choose the report.
3. Check or change Group by, Measure and Date.
4. Choose Live formulas (SUMIFS that update with the data) or Values only (a fixed snapshot).
5. Click Create report on a new sheet.

**Result:** A formatted report on a new sheet. The data is not changed.

**Checks and tips**

- Top / bottom lists are chosen when created; recreate the report to refresh them.
- On very large data, Values only keeps the workbook fast.

### Dashboard

**Open:** Excel AI > Dashboard  
**Purpose:** Build an interactive dashboard: KPI cards, trend / category / share / top charts, a summary table and slicers.

**Before you start**

- Analyze the data first.
- The date column should hold real dates (no text or blanks) for the monthly trend and timeline.

**Steps**

1. Click Excel AI > Dashboard.
2. Set the Title and Measure ("(none)" counts records).
3. Choose the Date, Category chart, Share chart and Top performers.
4. Tick up to four Slicers, and the Date timeline and Summary table if needed.
5. Check the preview, then click Create dashboard on a new sheet.

**Result:** A dashboard sheet whose cards, charts and table all follow the slicers.

**Checks and tips**

- Do not edit the hidden PivotTables that feed it.
- Refresh with Refresh PivotTables after the data changes.

## Data module

### Data Cleaning

**Open:** Excel AI > Data Cleaning  
**Purpose:** Fix extra spaces, spelling variants, numbers and dates stored as text, blank rows and duplicates - with a preview and a backup.

**Before you start**

- Analyze the data (select the whole range if it has blank rows).

**Steps**

1. Click Excel AI > Data Cleaning. Only the problems found are listed, already ticked.
2. Untick what you do not want; optionally standardize case, one date format, remove blank or duplicate rows.
3. Click Preview changes and check every before / after value.
4. Keep Save a backup copy ticked, click Apply changes and confirm.
5. Check the result (the data is analyzed again).

**Result:** Cleaned data in place, and a backup copy of the sheet.

**Checks and tips**

- Excel's Undo cannot reverse add-in changes - keep the backup until you have checked.
- Formula cells are never changed.
- Find blank cells / rows with missing required values without changing anything.

### Reconcile two sheets (or a sheet and a file)

**Open:** Excel AI > Reconcile Sheets  
**Purpose:** Match the records of two lists on key columns and compare chosen columns: matched, mismatched, only in A, only in B.

**Before you start**

- Both lists have a header row and a key column (e.g. Invoice No).
- The second list can be another sheet or an Excel / CSV file (File... link).

**Steps**

1. Click Excel AI > Reconcile Sheets and choose Sheet A (or File...).
2. Tick Match with a second sheet and choose Sheet B (or File...); Match records on: Key columns.
3. Pair the columns: same or similar names are paired; pick a column in either list to pair different names.
4. Tick the Key column(s), the columns to Compare, and Show for columns you only want to see (e.g. Narration).
5. Set the tolerance and the sign rule (Same / Opposite / Ignore sign).
6. Choose what to show on the sheet (summaries, which records).
7. Click Reconcile, check the counts, then Create reconciliation sheet.

**Result:** A new sheet with the record summary, column-wise reconciliation, group-wise totals (if chosen) and every record with its status.

**Checks and tips**

- Neither sheet nor file is changed.
- If most differences are the same amount with opposite signs, use Opposite signs.
- Duplicate keys are paired in order - add another key column if warned.

### Bank reconciliation (amount and date)

**Open:** Excel AI > Reconcile Sheets > Amount and date  
**Purpose:** Match a bank statement with the ledger when there is no common ID: by reference, amount and date, and split payments.

**Before you start**

- Statement and ledger in this workbook (or one as a file); use PDF Import first for a PDF statement.

**Steps**

1. Open Reconcile Sheets; Sheet A = bank statement, tick Match with a second sheet, Sheet B = ledger.
2. Match records on: Amount and date.
3. Check the columns: date, Amount or Debit / Credit, Reference (UTR, cheque) and Narration of each sheet.
4. Check the sign (a bank credit is usually a ledger debit: Opposite signs), days apart (default 3), tolerance and split payments.
5. Click Reconcile and review matched, unmatched and the difference explained.
6. Click Create bank reconciliation sheet.

**Result:** Matching summary, reconciliation statement and every entry (unmatched first) with Match ID and how it matched.

**Checks and tips**

- Investigate unmatched entries first; they explain the balance difference.
- Same reference with a different amount shows as Amount differs.

### GST reconciliation (books vs GSTR-2B)

**Open:** Excel AI > Reconcile Sheets > GST invoices  
**Purpose:** Match the purchase register with GSTR-2B: GSTIN + invoice no., taxable value and each tax head; find ITC at risk.

**Before you start**

- Copy the B2B sheet of the GSTR-2B Excel from the GST portal into the workbook (the portal headers are read as they are).

**Steps**

1. Open Reconcile Sheets; Sheet A = purchase register, tick Match with a second sheet, Sheet B = GSTR-2B.
2. Match records on: GST invoices.
3. Check the columns: GSTIN, invoice no., taxable value, date, IGST, CGST, SGST, cess, supplier name.
4. Choose the matching rules (ignore prefix / year in invoice numbers, match on GSTIN + date + value) and tolerance (default Rs 1).
5. Click Reconcile; review only in register (ITC at risk), only in GSTR-2B (not booked) and mismatches with reasons.
6. Click Create GST reconciliation sheet.

**Result:** Summary per status, supplier-wise follow-up table and every invoice with both sides' values.

**Checks and tips**

- Follow up suppliers with invoices only in the register.
- Invalid GSTINs (format or check digit) are reported.

### Item rules (Reco sheet)

**Open:** Excel AI > Reconcile Sheets > Item rules  
**Purpose:** Pick the records whose Description / Item matches saved rules (Starts With, Contains, Exact, Ends With) into the Reco sheet each month.

**Before you start**

- The records sheet (e.g. FIN 14) has an item / description column and a Transaction ID.

**Steps**

1. Open Reconcile Sheets, choose Sheet A and tick Item rules.
2. Choose the Item column and optionally the Entry By column.
3. Add rules (+ Add rule, Add next to a found item, or Import from a sheet: Item Pattern | Match | Entry By).
4. Choose the Reco sheet and the Transaction ID column.
5. Click Reconcile, check counts per rule and the new records.
6. Click Add ... new record(s).

**Result:** New matching records appended to the Reco sheet with Matched Rule, Source and Added On.

**Checks and tips**

- Existing Reco rows and your remarks are never changed or added again.
- Rules are saved: next month only choose the new sheet.

### Lookup (multi-condition)

**Open:** Excel AI > Lookup  
**Purpose:** Bring columns from a master, rate list or mapping where several columns match, optionally the value in force on a date.

**Before you start**

- Your sheet and the master both have header rows and the matching columns (e.g. Center and Item).

**Steps**

1. Click Excel AI > Lookup.
2. Add columns to: your sheet. Look up in: the master sheet, or File... for another Excel / CSV file.
3. Check Match when: each pair of columns that must be equal; + Add a condition for more.
4. Optional: tick As of a date and choose your date and the effective-from date.
5. Tick the columns to bring; choose what to do with several matches and what a no-match shows.
6. Optional: Write live XLOOKUP formulas (Excel 2021 / 365, same workbook, no as-of date).
7. Click Preview, check the samples, then Add the columns.

**Result:** New columns after your data with the looked-up values or formulas.

**Checks and tips**

- Check the no-match count: usually a spelling or code difference in the master.
- A column with the same name is replaced only after you confirm.

### Compare several sheets or files

**Open:** Excel AI > Compare Sources  
**Purpose:** Compare three or more lists on a key (books, bank, portal; or three months): which keys are missing where and whether amounts agree.

**Before you start**

- Each list has a key column; for amounts, a value column in every list.

**Steps**

1. Click Excel AI > Compare Sources.
2. For each source choose the sheet (or + Add a file...), its Key and optionally its Value column.
3. + Add a sheet for more sources; Remove for extra ones.
4. Set the tolerance for values.
5. Click Compare and review the status chips and the problem keys.
6. Click Create comparison sheet.

**Result:** A sheet listing every key with Yes / No per source, the values, the largest difference and the status.

**Checks and tips**

- Duplicate keys in one source are added up and reported.
- The sources are only read.

### Filter Records

**Open:** Excel AI > Filter Records  
**Purpose:** Pick the records that meet several conditions and copy them to a new sheet or mark them Yes / No.

**Steps**

1. Click Excel AI > Filter Records and choose the sheet.
2. Add conditions: column, operator (equals, contains, is one of, greater than, between, is blank...) and value.
3. Choose All conditions (AND) or Any condition (OR).
4. Choose the result: a new sheet, or a Yes / No column.
5. Click Preview: check the count and how many each condition matches.
6. Apply; optionally Save filter for next month.

**Result:** A new sheet with the matching records, or a Yes / No column after the data.

**Checks and tips**

- Enter dates like 01-04-2026; values for 'is one of' are separated by commas.

### Column Split

**Open:** Excel AI > Column Split  
**Purpose:** Create one worksheet or Excel file per value of a column (Center, Employee, Client, Status).

**Steps**

1. Click Excel AI > Column Split and choose the sheet and the Split by column.
2. Tick the values needed; decide on blank values and Only rows visible in the current filter.
3. Choose Separate worksheets, or Separate Excel files in a folder (optionally ZIP); add a name prefix if needed.
4. Check the preview line (values, records, sheets / files).
5. Click Split and confirm (existing sheets / files that would be replaced are listed).

**Result:** One sheet or file per value, with the header, formats and widths of the source.

**Checks and tips**

- The source sheet is never changed.
- Formulas referring to other rows are copied as values.

### Aging Analysis

**Open:** Excel AI > Aging Analysis  
**Purpose:** Show how long receivables, payables or pending items are overdue, in buckets, with totals per customer.

**Steps**

1. Click Excel AI > Aging Analysis and choose the sheet and date column.
2. Say whether the date is the due date, or the invoice date plus credit days.
3. Choose the Amount, Group by (customer / party) and the statuses to age (paid ones are unticked).
4. Set As of (e.g. month end) and the bucket limits, e.g. 30, 60, 90, 180.
5. Click Preview, check the totals, then Create aging sheet.

**Result:** Aging summary, key figures, customer-wise aging and every record with days overdue and bucket.

**Checks and tips**

- Records without a valid date are listed as No date.
- Follow up the oldest buckets first.

### Text Extraction

**Open:** Excel AI > Text Extraction  
**Purpose:** Take UTR / reference, invoice and cheque numbers, GSTIN, PAN, dates, amounts and more out of a narration column.

**Steps**

1. Click Excel AI > Text Extraction; choose the sheet and the narration / description column.
2. Tick the fields to extract (the ones found are ticked) and rename output columns if needed.
3. Optional: add your own fields (text after a word, part of the text, pattern).
4. Choose first value or all values, and new columns on this sheet or a new sheet.
5. Click Preview, check the first rows, then Extract and confirm.

**Result:** New columns with the extracted values.

**Checks and tips**

- Re-running with the same column names replaces them only after you confirm.

### Budget vs Actual

**Open:** Excel AI > Budget vs Actual  
**Purpose:** Compare actual amounts with the budget per account head / department for a period, with variance and status.

**Steps**

1. Click Excel AI > Budget vs Actual; choose the Actual sheet and the Budget sheet.
2. Compare by: the line column in each sheet (e.g. Account Head), optionally a second level (Center).
3. Choose the actual Amount and Date columns.
4. Say how the budget is laid out: one amount per line, one column per month, or one row per month.
5. Choose the period (from / to month), expense or income, and the on-track range.
6. Click Compare, review the lines, then Create budget vs actual sheet.

**Result:** Summary, variance table with chart, month-wise totals and a month-by-line table.

**Checks and tips**

- 'No budget' lines are often a name written differently in the two sheets.

### Format Sheets

**Open:** Excel AI > Format Sheets  
**Purpose:** Give many reports one standard look: font, header, number formats, borders, widths, frozen header, filters.

**Steps**

1. Click Excel AI > Format Sheets.
2. Tick the sheets, and/or Also format every Excel file in a folder (saved as copies in 'Formatted').
3. Set the standard: font, header fill, amount / number / date formats, borders, widths, freeze, filter, gridlines.
4. Click Apply standard format and confirm.
5. Optional: Save as my standard.

**Result:** Formatted sheets (or file copies) and a list of results per sheet.

**Checks and tips**

- Values are never changed; formatting cannot be undone with Ctrl+Z.

### Automate

**Open:** Excel AI > Automate  
**Purpose:** Auto format a range, combine sheets, consolidate files, format as a table, and export a sheet.

**Steps**

1. Click Excel AI > Automate and choose the task.
2. Auto formatting: choose Selected cells or Entire sheet and the width / height / border options, then apply and confirm.
3. Combine worksheets: tick the sheets; they are stacked by header name with a Source column.
4. Consolidate Excel files: add the files; the first sheet of each is stacked.
5. Export the active sheet to PDF, a workbook (values) or CSV.

**Result:** A Combined / Consolidated data sheet, formatted range, or exported file.

**Checks and tips**

- Source files are opened read-only and not changed.

## Tools module

### Payroll

**Open:** Excel AI > Payroll  
**Purpose:** Calculate the month's salary: earnings for paid days, PF, ESIC, professional tax, TDS, net pay and employer cost.

**Before you start**

- A salary sheet with one row per employee: name / ID, Basic, other earnings, LOP or paid days, deductions.

**Steps**

1. Click Excel AI > Payroll; choose the salary sheet and the month.
2. Check the columns: employee, Basic (and DA), paid / LOP days, earnings and other deductions.
3. Check the statutory rules: PF, ESIC, professional tax state, TDS mode.
4. Click Calculate and check gross, deductions and net per employee.
5. Click Create payroll register.

**Result:** Payroll register and the payments due (PF, ESIC, PT, TDS, net pay transfer).

**Checks and tips**

- Check the rates against the current rules before paying.
- The TDS estimate is an estimate only.

### Email Reports

**Open:** Excel AI > Email Reports  
**Purpose:** Send each Center / customer / manager only their rows, as an attachment and/or a table in the email.

**Before you start**

- Email addresses in a column of the data, or in a recipients sheet keyed on the same value.
- Outlook on this PC for drafts; otherwise .eml files.

**Steps**

1. Click Excel AI > Email Reports; choose the data sheet and One email per (e.g. Center).
2. Choose the recipients: an email column, or a recipients sheet with the key, email, CC and name.
3. Write the subject and text (placeholders {Value} {Name} {Rows} {Total} {Month}); choose attachment and/or table.
4. Choose delivery: Outlook drafts (default), open each, send now, or .eml files.
5. Click Prepare emails, untick any not wanted, then create them.

**Result:** One email per value with only its rows; values without a valid address are skipped and listed.

**Checks and tips**

- Nothing is sent unless you choose Send now and confirm.
- Check a couple of drafts before sending.

### PDF Import

**Open:** Excel AI > PDF Import  
**Purpose:** Take the table out of a text PDF (bank statement, invoice lines, ledger) into a new sheet.

**Steps**

1. Click Excel AI > PDF Import and Browse to the PDF; optionally enter pages (e.g. 1-3, 5).
2. Keep Rows start with a date for statements; tick Join wrapped text for invoices.
3. Click Read the PDF and check the columns and first rows.
4. Click Import to a new sheet.

**Result:** An Excel Table with real dates and numbers and the page of each row.

**Checks and tips**

- Scanned PDFs (images) have no text and cannot be read.
- Compare the closing balance with the PDF.

### Stock Check

**Open:** Excel AI > Stock Check  
**Purpose:** Compare book stock with the physical count per item: shortage, excess, not counted, not in books, valued.

**Before you start**

- Book stock: a stock summary (closing qty) or a stock ledger (opening, inward, outward).
- Physical count: item and counted quantity (several locations are added).

**Steps**

1. Click Excel AI > Stock Check.
2. Choose the book stock sheet (or File...): item, description, and either Closing quantity or Opening + inward - outward; optionally Rate.
3. Choose the physical count sheet (or File...): item and counted qty.
4. Set Ignore differences up to (qty) if small differences are acceptable.
5. Click Check and review the shortage and excess value.
6. Click Create stock check sheet.

**Result:** A table of every item with book qty, physical qty, difference, value and status.

**Checks and tips**

- Recount items with large differences before adjusting the books.
- Items 'Not in books' often have a different code.

### Audit Trail

**Open:** Excel AI > Audit Trail  
**Purpose:** Record who changed which cell, when, and from what to what, inside the workbook.

**Steps**

1. Open the workbook to track and click Excel AI > Audit Trail.
2. Click Start tracking and confirm.
3. Work as usual and save; entries are written to a hidden log sheet when you save.
4. To review: open Audit Trail, type in Find (user, sheet, cell or value).
5. Click Create audit report sheet for a visible, filterable copy.
6. Stop tracking keeps the log; Clear the log deletes it after confirmation.

**Result:** A log of changes kept in the workbook, and an audit report sheet on request.

**Checks and tips**

- The old value is known when the cell was selected before editing (normal typing).
- It records edits made with the add-in loaded; it is not a protection.

## Options module

### Settings

**Open:** Excel AI > Settings  
**Purpose:** Set the target Excel version, analysis limits, recommendation rules and the local AI model; see history and logs.

**Steps**

1. Click Excel AI > Settings.
2. Choose the Target Excel version used by the people who open the workbooks.
3. Adjust Maximum rows to analyze and Number of recommendations if needed.
4. Optional Local AI: choose the engine (Ollama / llama.cpp), model, Test connection, Save AI settings.
5. Use History, Open log folder or Open data folder when needed.

**Result:** Saved preferences used by every tool.

**Checks and tips**

- Only a model on this computer (localhost) can be used.

