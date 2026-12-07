# Excel AI Assistant – User Guide

Everything runs on your computer. Your workbook data is never sent anywhere.

## Opening the assistant

Open the **Excel AI** tab on the ribbon. Each button opens its page in the assistant pane (the pane has no tabs of
its own, so it keeps the full height for the page):

| Button | What it does |
|---|---|
| Assistant | Shows or hides the assistant pane on the right |
| Home | Workbook context, quick actions, top recommendations, recent activity |
| AI Chat | Ask about the data in plain language |
| Analyze Data | Analyzes the data around the selected cell |
| Formula Assistant | Write formulas from plain English; explain and check existing formulas |
| PivotTable | Suggested PivotTables and charts, with preview and editing |
| Refresh PivotTables | Refreshes every PivotTable in the workbook |
| Reports | MIS and operational reports with preview, as live formulas or values |
| Dashboard | Interactive dashboard with KPI cards, charts and slicers |
| Data Cleaning | Preview and apply fixes to the data, with a backup copy |
| Reconcile Sheets | Match two sheets (or a sheet and another Excel / CSV file) on key columns, compare chosen columns, list differences and missing records |
| Lookup | Bring columns from another sheet or file where several columns match, optionally as of a date; values or XLOOKUP formulas |
| Compare Sources | Three or more sheets or files on a key: missing where, and whether an amount agrees |
| Column Split | One worksheet or Excel file per value of a column |
| Aging Analysis | Days overdue in buckets (Not due, 0-30, 31-60 ...) with totals per customer or center |
| Text Extraction | UTR, invoice and cheque numbers, GSTIN, PAN, dates, amounts... out of a narration into new columns |
| Budget vs Actual | Variance, variance %, budget used and over / under budget per account head for a period |
| Forecast | The next months (or weeks, quarters, years) from history, per Center if wanted; the most accurate method is picked |
| Filter Records | Records meeting several conditions, copied to a new sheet or marked Yes / No |
| Format Sheets | One standard format for many sheets of the workbook or every Excel file in a folder |
| Payroll | Salary, PF, ESIC, professional tax, TDS, net pay and employer cost for the month |
| Email Reports | One email per Center / customer with only their rows: Outlook drafts or .eml files |
| PDF Import | The table of a text PDF (bank statement, invoice) to a new sheet |
| Stock Check | Book stock vs physical count per item: shortage, excess, not counted, not in books, valued |
| Audit Trail | Who changed which cell, when, from what to what; kept hidden in the workbook |
| Automate | Combine sheets, consolidate files, format as table, export |
| SOP | Step-by-step standard operating procedure for every tool: search, open the tool, copy, save as a document |
| Settings | Excel version targeting, rule settings, history, log files |

## Analyzing data

1. Click any cell inside your data. The data needs one header row. A selected range or an Excel Table also works.
2. Click **Analyze Data**. Large sheets show progress; you can **Cancel** at any time.
3. The **Data** page shows:
   * **Dataset profile**: range, rows, columns, blank cells, duplicate rows.
   * **Recommended actions**: PivotTables, charts and formulas ranked by score, each with the reason.
     Filter by type with the chips above the list.
   * **Insights**: duplicates, repeated IDs, blanks, numbers or dates stored as text, extra spaces, inconsistent
     spellings ("Pune" / "pune "), error values, negative amounts, unusual values (outliers), largest groups and the
     month-on-month trend. **Go to row / Select rows** selects the affected rows in the sheet.
   * **Columns**: each column's detected type and role (identifier, measure, category, date, text) and why.

Analyzing an unchanged range again reuses the earlier result instantly; **Re-analyze** forces a fresh read.

## Formulas

**Generate**: describe the calculation, for example

* `total amount for Pune where status is Paid`
* `center-wise revenue`
* `count of unique customer`
* `top 10 by amount`
* `average amount by department in March 2025`
* `amount above 1.5 lakh` / `between 01-04-2025 and 30-06-2025`
* `find duplicate invoice no`
* `find the amount for master id in H2`

The assistant uses your real column names and values and offers alternatives (for example SUMIFS, SUMPRODUCT and
FILTER). Each shows the Excel version it needs. **Insert into active cell** writes the formula; if the cell is not
empty you are asked first. Dynamic-array formulas need empty cells below/right to spill.

**Explain and check**: click a cell with a formula and press **Read active cell**, or paste a formula. You get a
step-by-step explanation (innermost calculation first), problems (syntax, argument counts, functions not available in
your Excel version, volatile functions, approximate VLOOKUP/MATCH, whole-column array maths) and ready-made improvements
such as VLOOKUP to XLOOKUP, nested IF to IFS, or repeated parts to LET. Error results such as #N/A are explained.

The **Function reference** at the bottom searches the built-in knowledge base.

## PivotTables

1. Analyze your data, then open **PivotTable** (or press **Preview and create** on a recommendation).
2. In **Preview and edit** you can rename it, remove fields, add any column to Rows / Columns / Values / Filters,
   change Sum/Count/Average/Min/Max, group dates by month/quarter/year, keep the top N, and add a chart.
   Problems are shown in red and must be fixed before creating.
3. **Create PivotTable on a new sheet** builds a native Excel PivotTable (and PivotChart) on a new sheet. Your data is
   never modified. Refresh it later from the PivotTable page or with **Refresh PivotTables**.

## Reports

Analyze your data, then open **Reports** on the ribbon (or press **Preview report** on a recommendation).
Only reports your columns support are offered:

| Report | Needs | Contents |
|---|---|---|
| Financial MIS | a date and money columns | Headline figures, month-wise totals with month-on-month change, category breakdown |
| Monthly MIS | at least two months of dates | Monthly transactions, totals, averages, MoM %, category-by-month grid |
| Category performance (e.g. Center-wise) | a grouping column and an amount | Transactions, total, average, share, rank, last month vs previous month |
| Revenue and expense | revenue and expense columns, or a type column with Income/Expense values | Income, expense, net, margin by month and by category |
| Billing pending | a status with values like Pending/Due/Outstanding, or an outstanding-amount column | Pending records, pending amount, % pending, oldest pending date |
| Employee productivity | an employee/staff/agent column | Transactions, share, rank, per month, total and average amount |
| Reconciliation | refund/void statuses, or two amount columns | Gross, refunds, voids, net; IDs that have both a refund and a void; or column A vs B with differences flagged |
| Transaction summary | a status or payment-mode column | Counts, amounts and shares |
| Variance analysis | two or more months | Latest month vs previous month (and same month last year) per group, largest changes first |
| Top 10 and Bottom 10 | a column with more than 10 values | Highest and lowest totals |

In the preview you can change the **Group by**, **Measure** and **Date** columns. Choose:

* **Live formulas**: the report uses SUMIFS/COUNTIFS formulas that update when the source data changes.
  On very large data the pane warns you if this could make the workbook slow.
* **Values only**: a fixed snapshot.

**Create report on a new sheet** never changes your data. Top/Bottom lists and the refund-and-void ID list are chosen
when the report is created; recreate the report to refresh those selections.

## Dashboards

Analyze your data, then open **Dashboard** on the ribbon (or **Design dashboard** on the recommendation).
The designer is pre-filled with the strongest columns; you can change:

* **Title** and **Measure** (choose "(none)" for a dashboard that counts records instead of totalling).
* **Date** for the monthly trend line, **Category chart** (bar or column), **Share chart** (doughnut or pie,
  12 values at most) and **Top performers** (with how many to show).
* **Slicers**: tick up to four fields. Each slicer filters every card, chart and table on the dashboard.
* **Date timeline** and **Summary table with data bars**.

The preview shows the unfiltered numbers. **Create dashboard on a new sheet** builds:

* KPI cards (total, transactions, average, number of categories) that follow the slicers,
* PivotCharts for the trend, category comparison, share and top performers,
* a summary PivotTable with % of total and data bars,
* slicers on the right and a timeline above the charts.

The PivotTables that feed the dashboard are in hidden columns of the same sheet; do not edit them.
Refresh after the data changes with **Data > Refresh All** or **Refresh PivotTables** on the Excel AI tab.
If the date column contains blanks or text, months cannot be grouped and the timeline is skipped (you are told which).

## Data cleaning

Analyze the data (select the whole range if it contains blank rows), then open **Data Cleaning**.
The page lists only the problems that were found, already ticked:

* **Trim extra spaces** (leading, trailing, repeated and non-breaking spaces),
* **Unify inconsistent spellings** ("pune", "Pune ", "PUNE" become the most common spelling),
* **Convert numbers stored as text** (handles 1,20,000 / ₹1,200 / (500) / 12% / 1,250-),
* **Convert dates stored as text** (day/month order is detected from values such as 15/04; when every value is
  ambiguous your Windows date setting is used and the preview says so).

You can also standardize the case of one column, apply one date format to every date column, remove completely
blank rows and remove duplicate rows (comparing whole rows or only the columns you tick, like Excel's Remove
Duplicates, which ignores upper/lower case).

1. Press **Preview changes**. Every changed cell is listed with its before and after value (spaces shown as dots).
2. Press **Apply changes** and confirm. With **Save a backup copy** ticked (the default) the sheet is copied first,
   because Excel's Undo cannot reverse changes made by add-ins.
3. The data is analyzed again so you can see the result.

Cells containing formulas are never changed. Changing any option clears the preview; preview again before applying.

**Find (nothing is changed):** select all blank cells in the data (type a value and press Ctrl+Enter to fill
them), or tick required columns and list/select the rows where any of them is empty.

## Reconciling two sheets

Use **Excel AI > Reconcile Sheets**. Everything happens on one page: choose
**Sheet A** (the records sheet, e.g. FIN 14) and tick the **matching criteria** you need:

| Ticked | What Reconcile does |
|---|---|
| Match with a second sheet | All records of A are matched with sheet B on key columns and compared; the result goes to a new reconciliation sheet. |
| Item rules | Records of A whose Description/Item matches the rules are added to the Reco sheet (only new ones). |
| Second sheet, matched as GST invoices | Purchase register vs GSTR-2B: GSTIN + invoice no., taxable value and each tax head; see *GST reconciliation* below. |
| Second sheet, matched on amount and date | Bank statement vs ledger without a common ID: references, equal amounts a few days apart and split payments; see *Bank reconciliation* below. |
| Both | Only the records picked by the item rules are matched with sheet B. If B has a column paired with the item column, B is filtered by the same rules; otherwise only B's records with the key of a picked record are compared. The result goes to a new reconciliation sheet and the rules show how many records they picked in each sheet. |

A blue line under the criteria always says what will happen. One **Reconcile** button runs it. Neither sheet is
changed. Typical second-sheet uses: books against a bank statement, a billing register against collections,
or this month against last month.

1. **Choose Sheet A and Sheet B.** Each sheet needs a header row (title rows above it are skipped).
2. **Pair the columns.** Every column of **both** sheets is listed, side by side: a list for sheet A and a list for
   sheet B on each line. Columns with the same or an abbreviated name ("Invoice No" / "Inv No", "Amount" / "Amt")
   are paired automatically. Columns of sheet B with no match get their own line with *(not in sheet A)*, and columns
   of A with no match show *(not in sheet B)*. To pair columns with different names (e.g. *Child ID* and *Student No*),
   pick the column in either list on one line; it moves off the line it was on, and a column you unpair comes back
   on its own line, so every column is always listed once.
3. **Tick the Key column(s).** The key identifies a record, e.g. *Invoice No*. Tick several for a combined key,
   e.g. *Center + Bill Date*. An identifier column is suggested.
4. **Tick the columns to Compare.** These are checked record by record and reconciled column by column. Number
   columns are suggested; *Compare all paired columns* ticks every paired column.
5. **Tick Show for columns you only want to see** next to each record, such as *Description* or *Narration*. They are
   copied but not compared; a column that is in one sheet only can be shown too. Key and Compare need a column in
   both sheets. Description-like columns are ticked automatically.
6. **Matching rules:**
   * the number tolerance (default 0.01);
   * **Amounts in sheet B have:** *Same sign* (A = B, difference A − B), *Opposite signs* (A = −B, for debit/credit
     or refund/adjustment registers, difference A + B, so −604.65 and 604.65 match), or *Ignore sign* (|A| = |B|);
   * ignoring case and extra spaces, numbers stored as text ("00123" = 123), blanks as 0 in number columns;
   * comparing dates by day. Dates typed as text ("10/27/2026") are converted, so they match real Excel dates.
7. **Show on the sheet:** tick which summaries to include and which records to list in the details (for example
   only Mismatched and Only in A/B, leaving out the matched ones).
8. **Reconcile** shows the counts and the column-wise result in the pane; **Create
   reconciliation sheet** writes it.

If most differences are the same amount with the opposite sign, the result says so and suggests *Opposite signs*.

Each record gets one status:

| Status | Meaning |
|---|---|
| Matched | Key found in both sheets and every compared column agrees |
| Mismatched | Key found in both sheets but at least one compared column differs |
| Only in A / Only in B | Key found in one sheet only |

The new sheet contains:

* **Record summary** – the number of records in each status.
* **Column-wise reconciliation** – for each compared column: records compared, matched, mismatched, the total in
  sheet A, the total in sheet B, the difference, and the difference on records present in both. This shows which
  column the differences come from.
* **Group-wise reconciliation** (if chosen) – rows and totals per group in A and B, with the difference.
* **Record details** – an Excel Table (use the filter on *Status*) with the key, each compared column's value in A
  and in B, the difference (numbers) or *Yes/No* (text and dates), and the original row numbers in both sheets.
  Mismatches and missing records are highlighted; problems are listed first.

Dates are compared exactly and are not totalled. If a key appears more than once in a sheet, the duplicates are
paired in order of appearance and a warning suggests adding another key column.

## Bank reconciliation (amount and date)

When the two sheets have no common ID - a bank statement against the ledger - tick **Match with a second sheet**
and choose **Match records on: Amount and date**.

1. **Columns of each sheet:** the date, and either one **Amount** column or **Debit** and **Credit** (credit counts
   as plus), optionally a **Reference** (UTR, cheque no., RRN) and the **Narration**. They are suggested from the
   headers.
2. **Amounts in the second sheet have** the same sign, opposite signs (a bank credit is a ledger debit) or are
   compared without sign. The sign is suggested from the amounts.
3. **Dates may differ by up to** N days (default 3), **amount tolerance** (default 0.01) and **split payments**
   (one entry may equal 2, 3 or 4 entries of the other sheet together).
4. **Reconcile** matches in this order:
   * **Reference** - the same UTR / cheque number (leading zeros ignored, so `001234` = `1234`), also when it only
     appears inside the other sheet's narration (then the amount must be equal too). The same reference in both
     reference columns with a different amount is shown as **Amount differs**;
   * **Amount, same date**, then **amount within N days** (nearest date first);
   * **Split payment** - one entry against several entries of the other sheet with the same total, within N days.
   Rows without an amount (opening balance, title lines) are left out.
5. The pane shows the counts, the totals and the difference explained by the unmatched entries, and the unmatched
   entries. **Create bank reconciliation sheet** writes the matching summary, the reconciliation statement and every
   entry (unmatched first) with its Match ID, how it matched and the days apart, as a filterable table.

With **Item rules** also ticked, only the records of sheet A picked by the rules are matched.

## GST reconciliation (purchase register vs GSTR-2B)

Put the purchase register and the GSTR-2B (the **B2B** sheet of the Excel downloaded from the GST portal) in one
workbook. On the Reconcile page choose the purchase register as **Sheet A**, tick **Match with a second sheet**, choose
the GSTR-2B as **Sheet B** and **Match records on: GST invoices**. The title lines and the two-row header of the
portal download ("Invoice details" over "Invoice number", "Tax Amount" over "Integrated Tax") are read automatically.

1. **Columns** of both sheets: supplier GSTIN, invoice no., taxable value (required), invoice date, IGST, CGST,
   SGST/UTGST, cess and supplier name. They are suggested from the headers.
2. **Matching rules:**
   * invoices pair on **GSTIN + invoice no.** (case, spaces, symbols and leading zeros ignored: `inv 2051` = `INV-2051`);
   * optionally also when the numbers differ only in **prefix, financial year or symbols** (`BC/0778/26-27` = `778`);
   * optionally on **GSTIN + invoice date + taxable value** when the number was typed differently;
   * amounts are equal within the **tolerance** (default Rs 1); a different invoice date can count as a mismatch.
3. **Reconcile** shows matched, mismatched, *only in the register* (not in GSTR-2B: input tax credit at risk -
   follow up with the supplier) and *only in GSTR-2B* (not booked), the suppliers to follow up and the invoices to
   check with the reason: *Taxable value*, *IGST*, *CGST*, *SGST*, *Cess*, *Invoice date*, or *IGST vs CGST/SGST*
   (same tax booked under the wrong head). Invalid GSTINs (format or check digit) are reported.
4. **Create GST reconciliation sheet** writes the summary (invoices, taxable value and tax per status), the
   supplier-wise table (largest tax difference first) and every invoice with both sides' values and differences.

## Item rules (Reconcile)

Tick **Item rules** on the Reconcile page - alone, for example when FIN 14's Description/Item column decides which
records belong on the Reco sheet, or together with **Match with a second sheet** to reconcile only those records.

1. **Item column** (Description/Item) of sheet A and optionally its **Entry By column**. Every record is checked,
   including rows hidden by a filter.
2. **Rules**: each rule has an item pattern, a match type and an Entry By:

   | Match | Picks the record when the item... |
   |---|---|
   | Starts With | begins with the pattern |
   | Contains | has the pattern anywhere |
   | Exact Match | equals the pattern |
   | Ends With | ends with the pattern |

   Upper/lower case, extra spaces, non-breaking spaces and dash styles (– — -) are ignored, and so are spaces
   around dashes: "Billing Adjustment Credit -Billing Error" matches "Billing Adjustment Credit - Billing Error".
   With an Entry By column chosen, the record's Entry By must equal the rule's Entry By (several values:
   separate with commas; empty = anyone). Without it, the rule's Entry By is written to the Reco sheet as a label.
   Rules are checked top to bottom and the first match wins. Untick a rule to pause it; the x deletes it.
   Add rules with **+ Add rule**, by clicking **Add** next to an item found in the data, or with **Import** from a
   sheet with the columns *Item Pattern | Match | Entry By*. Rules and column choices are saved automatically, so
   next month you only pick the new sheet and click **Find matching records**.
3. **Reco sheet** (item rules without a second sheet): the target sheet (default *Reco*; created on the first
   run) and the **Transaction ID** column (e.g. Txn ID). **Reconcile** shows the counts per rule and the first
   100 new records; **Add ... new record(s)** appends them below the existing
   rows. Each added row keeps all original columns (the item text exactly as in the source) plus *Matched Rule*,
   *Source* (sheet and row) and *Added On*.

Safety: rows already on the Reco sheet (matched on the Transaction ID, or on the whole row) are never added
again, changed or reordered, so your own columns (e.g. Remarks), edits and records you moved in by hand stay as
they are. Every added record is logged in the hidden sheet *ExcelAI Reco Log*; with **Don't add records again
that I removed** ticked, a record you deleted from Reco is not added back next month. Repeated transactions in
the source (same Transaction ID, or identical rows) are added once.

## Column Split

**Excel AI > Column Split** creates one worksheet or one Excel file for every value of a column,
for example per Center, Employee, Client or Status.

1. Choose the sheet and the **Split by** column. The list shows every value with its number of rows; values that
   differ only in case or surrounding spaces form one group.
2. Optional: tick only the values you need, untick **Include rows with a blank value** (otherwise they go to
   *Blank*), or tick **Only rows visible in the sheet's current filter** after filtering the sheet in Excel.
3. Output: **Separate worksheets** in this workbook, or **Separate Excel files** (.xlsx) in a folder, optionally
   also packed into one ZIP (with or without keeping the separate files). A **name prefix** such as "Nov - " is
   put before each name.
4. The preview line shows how many values, records and sheets/files will be created. **Split** asks for
   confirmation (and lists any existing sheets or files that would be replaced), then shows progress; Cancel
   stops after the current value.

Each output keeps the header row, column widths, number formats, borders, fills and validation of the source,
and an Excel Table style if the source is a table. Formulas that only use cells of their own row (e.g.
=D2*E2) stay formulas; formulas that refer to other rows (running totals), tables or - for files - other sheets
are copied as values, because they would point at the wrong cells. Names are made valid: Excel's 31-character
limit, no : \ / ? * [ ], unique names, and safe Windows file names. The source sheet is never changed.

## Aging analysis

**Excel AI > Aging Analysis** shows how long records have been overdue or outstanding -
receivables, payables, pending bills, open tickets. The sheet is only read; the result goes to a new sheet.

1. **Sheet and date column.** The due date column is suggested; otherwise an invoice/bill/transaction date.
2. **The date column holds** either *the due date* (days overdue = as-of date - due date) or *the invoice / bill /
   transaction date* plus a **credit period** (due date = date + credit days; 0 = days outstanding since the date).
3. **Amount** (optional): the balance or amount totalled per bucket. *Leave out rows whose amount is 0 or blank*
   skips fully paid balances.
4. **Group by** (optional): customer, party, vendor or center for the group-wise aging table.
5. **Status** (optional): tick which statuses to age. Paid, Closed, Settled, Cancelled and similar are unticked
   automatically; *Partially Paid*, *Unpaid*, *Pending* stay ticked. *Only open ones* and *Tick all* reset the ticks.
6. **As of** (default today, e.g. 31-Oct-2026 for a month-end aging) and the **bucket limits**, e.g. `30, 60, 90, 180`
   gives *Not due, 0-30, 31-60, 61-90, 91-180, Over 180 days*. Any limits work, e.g. `15, 30, 45, 60`.
7. **Preview** shows the bucket totals and the largest customers in the pane; **Create aging sheet** writes:
   * the aging summary (records, amount, % per bucket; older buckets in red),
   * key figures (overdue records and amount, average days overdue, oldest item),
   * the group-wise aging table (one line per customer, amount per bucket, total, oldest),
   * every record, oldest first, with its due date, days overdue and bucket as a filterable Excel table.

Dates typed as text ("15/12/2025") and amounts stored as text ("1,500.50") are read correctly. Records without a valid
date are listed as *No date* and counted separately. Spelling variants of a customer ("asha traders " and
"Asha Traders") are grouped together.

## Text extraction

**Excel AI > Text Extraction** takes specific information out of a narration, description,
particulars or remarks column into new columns. It uses rules that run on this computer.

1. **Sheet and text column.** The narration/description column is suggested; the first three texts are shown.
2. **What to extract.** Each ready-made field shows how often it appears in the first 500 rows, and the ones found
   are ticked. You can rename the output column.

   | Field | Finds, for example |
   |---|---|
   | UTR / Ref No | `UTR No: HDFCR52026101512345678`, `NEFT/UTIBN5202.../`, `UPI/612345678901/`, `IMPS/P2A/6123.../`, `Ref# 7788991122` |
   | Invoice No | `INV-2045`, `INV2051`, `Bill No 77`, `Invoice No. 2045/26` |
   | Cheque No | `CHQ 001234`, `CHQ DEP 001234`, `Cheque No.456789`, `CLG/RTN/998877` (leading zeros kept) |
   | Payment mode | NEFT, RTGS, IMPS, UPI, NACH, Cheque, Cash, ATM, Card, Net banking |
   | Date | `12.10.2026`, `12-Oct-26`, `2026-10-12`, `Oct 12, 2026` (day first, as in India) |
   | Amount | `Rs 1,500.50`, `INR 1,25,000`, `₹ 99`; otherwise numbers like `2,000.00` |
   | GSTIN / PAN | `27AAPFU0939F1ZV` / `AAPFU0939F` (a PAN inside a GSTIN is not counted as a PAN) |
   | UPI ID, Mobile, Email, IFSC, Account No | `asha@okhdfcbank`, `+91 98765 43210`, `accounts@asha.in`, `HDFC0001234`, `A/c XXXX1234` |

3. **Your own fields** (kept for next time):
   * *Text after a word* - e.g. after `Remarks:` up to the next `/ | , ;` (or up to a text you enter);
   * *Part of the text* - e.g. separator `/`, part `3` gives *ASHA TRADERS* from `NEFT/UTIB123/ASHA TRADERS/INV-2045`
     (`-1` = the last part);
   * *Pattern* - a regular expression; the first `( )` group is taken, e.g. `ORD-(\d+)`.
4. **Options:** when a row has several values, take the first or all of them (joined with commas); write **new
   columns on this sheet** (the first empty columns to the right of the data; a column that has anything in it is
   skipped, and an Excel Table is widened to include them) or **a new sheet** with a copy of the data.
5. **Preview** shows the counts and the first 25 rows with what was found; **Extract** asks for confirmation first.
   Running it again next month with the same column names replaces those columns only after you confirm.

## Budget vs actual

**Excel AI > Budget vs Actual** compares the actual amounts with the budget for a period.

1. **Actual sheet** (transactions such as the expense ledger, or totals) and **Budget sheet**.
2. **Compare by**: the line column in each sheet, e.g. *Account Head* (names may differ between the sheets), and
   optionally a second level such as *Center*. Spelling variants (case, extra spaces) are treated as the same line.
3. **Actual**: the amount column and the date column (needed for a period and month-wise figures).
4. **The budget sheet has** one of:
   * *one budget amount per line* (for the whole period);
   * *one column per month* - `Apr`, `May`... or `Apr-26`, `April 2026`, `2026-05`; a *Total* column is ignored;
   * *one row per line and month* - a month column and an amount column.
5. **Period**: from / to month. Suggested: the first month to the last month with actual amounts (year to date).
   With month columns, only the months in the period are budgeted.
6. **The amounts are** expenses (over budget is unfavourable) or income / sales (below target is unfavourable), and
   the **on-track range** (default within 5% of the budget).
7. **Compare** shows the totals, the status counts, every line and the month-wise totals. Statuses: *Over budget*,
   *Under budget*, *On track*, *No budget* (actual without a budget - often a name written differently), *Not spent*;
   for income *Below target*, *Above target*, *No income yet*. **Create budget vs actual sheet** writes the summary,
   the variance table (unfavourable lines first) with a budget-vs-actual chart of the 10 largest lines, the
   month-wise totals with year-to-date figures and a filterable month-by-line table.

## Forecast

**Excel AI > Forecast** predicts the next periods of an amount (sales, collections, patients, expenses) from its history.

1. **Sheet**, then the **date column** and the **value column** (suggested from the data). Optionally **one forecast
   per** a column such as *Center*: each value gets its own forecast and the total is forecast too.
2. **Values per period**: *add up* (sales, cost, count of bills) or *average* (rate, price, balance).
3. **Period**: *Auto* picks month, quarter, year, week or day from how the dates are spread; **Forecast ahead**: how
   many periods (default 6). **Method**: *Auto (most accurate)* or one method chosen by you.
4. **Leave out an incomplete last period** (on by default): a month with data only up to the 9th would pull the
   forecast down, so it is left out and the forecast starts from it.
5. **Preview** tries every method on the latest periods it held back - moving average, linear trend, exponential
   smoothing, trend smoothing (Holt) and seasonal (Holt-Winters, needs two full years of months) - and uses the one
   with the smallest error. The table **Methods compared** shows each method's accuracy. The result shows the forecast
   with a **low-high range** (about 80% of outcomes fall inside it) and a chart.
6. **Create forecast sheet** writes the summary, the methods compared, history and forecast with the range, a line
   chart and, per group, each value's forecast in a filterable table. Nothing else in the workbook changes.

A forecast continues the pattern of the past; it cannot know about price changes, new branches or one-off events.
At least 4 periods of history are needed.

## Filter records (multi-condition)

**Excel AI > Filter Records** picks the records that meet several business rules at once.

1. Choose the **sheet**. Each condition is a **column**, an **operator** and a **value**:
   *equals*, *is not*, *contains*, *does not contain*, *starts with*, *ends with*, *is one of* / *is not one of*
   (values separated by commas, e.g. `Pending, Partially Paid`), *greater than / after*, *at least / on or after*,
   *less than / before*, *at most / on or before*, *between* (two values), *is blank*, *is not blank*.
   Under each condition the column's values are shown (most common values, or the number / date range).
2. **All conditions (AND)** or **Any condition (OR)**.
3. Numbers stored as text (`15,500`) and dates typed as text are understood; enter dates like `01-04-2026`.
   Text ignores upper / lower case and extra spaces.
4. **Result goes to** a **new sheet** (the matching records with all their columns and number formats, as a table
   under the criteria), or a **Yes / No column** in the first empty column after the data (an existing column with
   the same name is replaced only after you confirm).
5. **Preview** shows how many records meet the filter, how many each condition matches on its own and the first 25
   records. **Save filter** keeps the conditions under a name; choose it from **Saved filter** next time (for example
   on next month's sheet).

## Format many sheets (standard report format)

**Excel AI > Format Sheets** gives many reports one standard look. Cell values are never changed.

1. Tick the **sheets of this workbook** (All / None), and/or **Also format every Excel file in a folder**. Files are
   saved as **formatted copies in a "Formatted" subfolder** (the originals stay as they are), or - after you
   confirm - saved over.
2. **Standard format**:
   * **Font** and size (or keep);
   * **Header**: bold with a fill colour (green, blue, dark / light grey, light green, or no fill); long header names
     wrap. The header row is found under any title rows. Excel Tables keep their own header style;
   * **Number formats by column type**: amounts (`1,234,567.00`, Indian `12,34,567.00`, ...), whole numbers
     (`1,234`) and dates (`dd-mmm-yyyy`, ...). Invoice numbers, codes, phone numbers, years, percentages and text
     stay as they are;
   * **Borders** (all / outside / inside / header), **column widths** fitted up to a maximum (longer text wraps);
   * **Freeze the header row**, **filter buttons** on the header, **hide gridlines**.
3. **Apply standard format** asks first (formatting cannot be undone with Ctrl+Z) and lists every sheet with its
   result. **Save as my standard** keeps your choices for next time.

## Payroll

**Excel AI > Payroll** (Tools group) calculates the month's salary from a salary sheet with one row per employee.

1. Choose the **salary sheet** and the **month** (days in the month; February professional tax).
2. **Columns**: employee name and ID, **Basic** (and DA) for PF, **paid days** or **LOP days** (leave both empty for a
   full month), the **earnings** (full-month Basic, HRA, allowances...) and **other deductions** (advance, loan...).
   All are suggested from the headers.
3. **Statutory rules** (all editable - check them against the current rules):
   * **PF** 12% of Basic + DA, wages limited to 15,000 (switch off for actual wages); employer EPS 8.33% (on up to
     15,000) and EPF the rest of 12%;
   * **ESIC** 0.75% employee and 3.25% employer when the month's gross is up to 21,000 (rounded up to the rupee);
   * **Professional tax** by state slabs (Maharashtra, Karnataka, West Bengal, Telangana, Andhra Pradesh, Gujarat or
     your own, e.g. `0-7500:0, 7501-10000:175, 10001+:200; Feb:300`);
   * **TDS**: none, from a column, or an **estimate** under the new tax regime (this month's salary x 12, standard
     deduction 75,000, rebate up to 12 lakh taxable, 4% cess; no surcharge - an estimate only).
4. Earnings are paid for the paid days (paid days / days in month). **Calculate** shows gross, deductions and net pay
   per employee and the totals; **Create payroll register** writes the register (earnings, gross, PF, ESIC, PT, TDS,
   other deductions, net pay, employer EPF / EPS / ESIC, cost to company) and the payments due for the month (PF and
   ESIC challans, PT, TDS, bank transfer of net pay).

## Email reports

**Excel AI > Email Reports** sends each value of a column its own report - e.g. every Center manager gets an email with
only their Center's rows.

1. **Data sheet** and **One email per** (Center, Customer, Manager...); **Total of** an amount column for `{Total}`.
2. **Recipients**: an **email column** in the data, or a **recipients sheet** with the same values (e.g. Center),
   the email, optional CC and name. Several addresses can be separated by `;`. Several rows for one value all receive it.
3. **Subject and text** with placeholders `{Value}` `{Name}` `{Rows}` `{Total}` `{Month}` (last month) `{Date}`
   `{Sheet}` `{Column}`; **attach the rows as an Excel file** and/or **show them in the email as a table** (first 50).
4. **Delivery** through the Outlook on this PC: **drafts** (default; you check and send them), **open each email**, or
   **send now** (asks first) - or **.eml files** in a folder (they open as drafts in Outlook or any mail program).
5. **Prepare emails** lists every email with its recipients; values without a valid address are shown and skipped.
   Untick any you do not want, then create them. Nothing is sent unless you choose *Send now* and confirm.

## PDF import

**Excel AI > PDF Import** takes the table out of a PDF - a bank statement, invoice lines, a ledger - into a new sheet.

1. **Browse** to the PDF and optionally enter **pages** (e.g. `1-3, 5`).
2. The **header line** (Date, Narration / Description, Debit, Credit, Balance, Qty, Rate, Amount...) sets the
   columns. Amounts are placed correctly whether they are aligned left or right; a header repeated on each page,
   page numbers, opening / closing balance lines and totals are left out.
3. **Rows start with a date** (statements): a line without a date that holds only text (narration that wraps onto
   the next line) is joined to the row above. **Join wrapped text** does the same for invoices.
4. **Read the PDF** shows the columns and the first 25 rows; **Import to a new sheet** writes them as an Excel Table
   with real dates, numbers (`1,23,456.00`, `250.00 Dr` as a negative balance), reference numbers kept as text, and
   the page of each row. It is read on this computer. **Scanned PDFs (images) have no text and cannot be read.**

## Lookup (multi-condition)

**Excel AI > Lookup** (Data group) adds columns from a master, rate list or mapping to your sheet where **several
columns match** - e.g. the Rate for the same Center *and* Item.

1. **Add columns to**: your sheet. **Look up in**: another sheet of the workbook, or **File...** for the first sheet
   of another Excel or CSV file.
2. **Match when**: the column pairs that must be equal (suggested from matching names; **+ Add a condition** for
   more). Text is compared ignoring case and extra spaces; `00123` and `123` stay different.
3. **As of a date** (optional): of the matching rows, the one with the latest date on or before your date is taken -
   e.g. the rate effective on the bill date.
4. **Bring these columns**, then what to do with **several matches** (first, last, add them up, count, list them)
   and what a row **without a match** shows (blank, or e.g. `Not found`).
5. **Write live XLOOKUP formulas** (Excel 2021 / Microsoft 365, sheets of this workbook, no as-of date) keeps the
   result linked: a change in the rate sheet updates your sheet.
6. **Preview**, then **Add the columns**: new columns after your data. A column with the same name is replaced only
   after you confirm.

## Compare several sheets or files

**Excel AI > Compare Sources** matches **three or more lists** on a key - books, bank and GST portal, or three
months of a register. Add each source as a sheet of the workbook or **+ Add a file...** (Excel / CSV; only read),
choose its **key** column and optionally a **value** column (choose one in every source to compare amounts).

**Compare** shows, per key, where it is missing (`Missing in Bank, Portal`) and whether the values agree within the
tolerance. **Create comparison sheet** writes every key with a Yes / No column per source, the values, the largest
difference, the row in each source and the status (problems coloured). Duplicate keys in one source are added up
and reported.

**Reconcile Sheets** also takes a file: use **File...** beside Sheet A or Sheet B to reconcile a sheet against an
Excel or CSV file without copying it into the workbook.

## Stock check

**Excel AI > Stock Check** (Tools group) compares the **book stock** with the **physical count** per item.

* **Book stock**: a stock summary with a **closing quantity** column, or a stock ledger with **opening + inward -
  outward** (all rows of one item are added). **Rate** (optional) values each difference.
* **Physical count**: item and counted quantity; several counts of one item (different locations) are added.
* **Check** gives **Matched**, **Shortage**, **Excess**, **Not counted**, **Not in books**, with the difference
  (physical - book) and its value, and the total shortage and excess value. **Ignore differences up to** treats small
  differences as matched. **Create stock check sheet** writes the result as a table.

## Audit trail

**Excel AI > Audit Trail** records changes to a workbook once you **Start tracking** for it.

* Each changed cell is recorded with the **time**, **user** (Office user name and Windows login), **sheet**, **cell**,
  **old value** and **new value** (formulas as formulas). Large changes at once (inserting rows, pasting thousands of
  cells) are recorded as one line.
* The log is kept in a **very hidden sheet** inside the workbook, so it travels with the file. Entries are written
  when you **save** (so Undo keeps working); unsaved changes are shown as pending.
* The old value is known for cells that were selected before the change (the normal way of editing); otherwise the
  entry says so.
* **Find** filters by user, sheet, cell or value. **Create audit report sheet** copies the log to a visible table.
  **Stop tracking** keeps the log; **Clear the log** deletes it after confirmation.
* It is a record of edits made in Excel with this add-in loaded - not a protection: someone with the add-in can
  clear it, and edits made without it are not recorded.

## Automation

* **Auto formatting**: choose *Selected cells* (a single selected cell means its whole data block; whole
  columns are limited to the used range) or *Entire sheet*, then switch each option on or off:
  * **Auto column width** fits headers and values, up to a maximum width (default 60 characters); columns
    cut at the maximum get wrapped text so nothing is hidden.
  * **Auto row height** fits wrapped and multi-line text.
  * **Auto borders**: *All borders*, *Outside borders*, *Inside borders* or *Header borders* (thin grey lines,
    darker under the header).
  **Save as my defaults** keeps your choices for next time. Cell values are not changed; Excel cannot undo
  formatting done by an add-in, so the target range is shown and confirmed first.

* **Combine worksheets**: tick two or more sheets; their tables are stacked into a new "Combined data" sheet,
  matched by header name, with a Source column. Title rows above the header are skipped.
* **Consolidate Excel files**: add workbooks or CSV files; the first sheet of each is read (files are opened
  read-only with macros disabled and are not changed) and stacked into "Consolidated data".
* **Format as table**: turns the analyzed data into a styled Excel Table with filters, a frozen header and
  consistent date and number formats. Values are not changed.
* **Export the active sheet** to PDF (landscape, one page wide), a separate workbook (formulas saved as values)
  or a UTF-8 CSV.

## AI chat

Open **AI Chat** on the ribbon and type a request, for example:

* "Show me center-wise revenue" - a table of totals per center, with **Preview as PivotTable**.
* "Total amount for Pune where status is Paid in March 2025" - the number, the rows counted and the SUMIFS formula.
* "Find duplicate master IDs" / "Find transactions where Void and Refund both exist" - the values, with **Select rows**.
* "Show rows where amount is above 50000" - matching rows and a FILTER formula.
* "Write a formula for the average amount by department" / "Explain this formula" (uses the active cell).
* "Create a monthly summary report", "Create a dashboard using this dataset", "Clean the data" - opens the preview.
* "Monthly trend of revenue", "month-on-month growth for Pune", "quarterly amount by center" - totals per period with
  change and change %, the highest and lowest period, the latest period against the one before (and the same period
  last year) and whether the trend is rising or falling; per center, which grew most and least.
* "Compare revenue this month vs last month", "2025 vs 2026 by center", "Q1 2026 vs Q2 2026", "March vs April",
  "FY 2025-26 vs FY 2024-25" - each period, the change and %, the biggest rise and fall per group. "This month" and
  "last year" are counted from the newest date in the data; a period that is not complete yet is pointed out.
* "Which center has the highest revenue?", "which department has the lowest sales", "bottom 3 centers" - the answer
  first with its share of the total, then the ranking.
* "Forecast revenue for the next 6 months", "predict the number of bills next quarter", "forecast amount center wise
  for 2027" - the same forecast as the Forecast page, with the range, the methods tried and **Create forecast sheet**.

**Follow-up questions.** After an answer, a few words change it: "now only for Mumbai", "what about Delhi?",
"same by month", "same by department", "top 3", "what about the average?", "forecast it", "same without filter".
Each answer also suggests questions to ask next; click one to ask it.

Every answer says how it was understood ("built-in rules" or the local model). Numbers are always calculated by the
assistant from your data. Nothing in the workbook changes until you press a button such as Insert or Create.

**Using a local AI model (optional).** Without a model, built-in rules understand the requests above. A local model
understands freer wording. Under **Settings > Local AI**:

1. Install Ollama and run `ollama pull llama3.2:3b` (or a larger model such as `qwen2.5:7b` on a stronger PC), or start
   llama.cpp's `llama-server -m model.gguf --port 8080`.
2. Choose the engine, check the address (only `localhost` is allowed) and the model, and press **Test connection**.
3. Optional hardware settings: GPU layers (-1 automatic, 0 CPU only), CPU threads, context size, and how long the model
   stays loaded between questions (so it is not reloaded every time). Press **Save AI settings**.

If the model is not running or gives an unusable answer, the built-in rules answer instead and the reason is shown.

## SOP (how to use each tool)

**Excel AI > SOP** (Options group) has a standard operating procedure for every module and tool: the purpose, what
you need first, numbered steps, the result and what to check. **Find** searches titles and steps (e.g. *GST*,
*salary*, *duplicate*); the module buttons (Assistant, Analyze, Build, Data, Tools, Options) show one module. Click
an SOP to open it; **Open this tool** starts the tool, **Copy SOP** copies it as text for an email or a Word file,
and **Save as document...** saves the SOPs shown as one page to print, open in Word or share. The same SOPs are in
[SOP.md](SOP.md).

## Settings

* **Target Excel version**: pick an older version if the workbook will be used on older Excel, so only compatible
  functions are suggested.
* **Maximum rows to analyze** and **Number of recommendations**.
* **Recommendation rules**: switch rules on/off and change their weight.
* **History**, **Open log folder** and **Open data folder**.

## Troubleshooting

* *"Excel is busy"*: finish editing the cell (Enter or Esc) and try again.
* *The Excel AI tab is missing*: File > Options > Add-ins > Manage: COM Add-ins > Go, and tick Excel AI Assistant.
  If it was disabled after a crash, re-enable it under Manage: Disabled Items.
* Logs: `%LOCALAPPDATA%\ExcelAI\logs`.
