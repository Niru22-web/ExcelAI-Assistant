using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// Writes an aging analysis to a new worksheet: bucket summary, key figures, the party/center-wise aging table and
    /// every record with its due date, days overdue and bucket (oldest first, as a filterable Excel Table).
    /// The source sheet is only read. A failed write removes the new sheet.
    /// </summary>
    internal sealed class AgingWriter
    {
        private const int Green = 0x417C10;
        private const int Muted = 0x736859;
        private const int RedFill = 0xCEC7FF, RedText = 0x06009C;
        private const int AmberFill = 0x9CEBFF, AmberText = 0x005C9C;
        private const int GreenFill = 0xCEEFC6, GreenText = 0x006100;
        private const string AmountFormat = "#,##0.00;[Red]-#,##0.00";

        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public AgingWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Write(Excel.Workbook wb, AgingResult result)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var spec = result.Spec;
            var t = result.Source;
            using var com = new ComScope();
            Excel.Worksheet ws = null;
            var calc = _app.Calculation;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    var sheets = com.Track(wb.Worksheets);
                    ws = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                    ws.Name = SheetNames.Unique(wb, $"Aging {TextUtil.Truncate(t.Name, 22)}");
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }

                    string asOf = spec.AsOf.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
                    ReconWriter.Set(ws, 1, 1, $"Aging analysis: {t.Name} as of {asOf}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    ReconWriter.Set(ws, 2, 1, Describe(result) + $"  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;

                    // ---- Bucket summary ----
                    ReconWriter.Heading(ws, row++, "Aging summary", com);
                    bool amount = result.HasAmount;
                    var summary = new List<object[]>
                    {
                        amount ? new object[] { "Bucket", "Records", spec.AmountColumn, "% of amount", "% of records" } : new object[] { "Bucket", "Records", "% of records" }
                    };
                    foreach (var b in result.Buckets) summary.Add(SummaryLine(b.Label, b.Records, b.Amount, result, amount));
                    if (result.NoDate > 0) summary.Add(SummaryLine(AgingResult.NoDateLabel, result.NoDate, result.NoDateAmount, result, amount));
                    summary.Add(SummaryLine("Total", result.Records, result.TotalAmount, result, amount));
                    int firstBucket = row + 1;
                    row = ReconWriter.Block(ws, row, summary, com, amount ? new[] { null, "#,##0", AmountFormat, "0.0%", "0.0%" } : new[] { null, "#,##0", "0.0%" });
                    Bold(ws, row - 1, summary[0].Length, com);
                    ColorBuckets(ws, firstBucket, result, com);
                    row++;

                    // ---- Key figures ----
                    ReconWriter.Heading(ws, row++, "Key figures", com);
                    var key = new List<object[]>
                    {
                        new object[] { "Figure", "Value" },
                        new object[] { "Overdue records (past the due date)", result.OverdueRecords },
                    };
                    if (amount) key.Add(new object[] { "Overdue " + spec.AmountColumn, result.OverdueAmount });
                    key.Add(new object[] { "Average days overdue", Math.Round(result.AverageDaysOverdue, 1) });
                    key.Add(new object[] { "Oldest item (days overdue)", result.MaxDays });
                    if (result.Buckets.Count >= 2)
                    {
                        var last = result.Buckets[result.Buckets.Count - 1];
                        key.Add(new object[] { $"Records {last.Label.ToLowerInvariant()}", last.Records });
                        if (amount) key.Add(new object[] { $"{spec.AmountColumn} {last.Label.ToLowerInvariant()}", last.Amount });
                    }
                    int keyTop = row + 1;
                    row = ReconWriter.Block(ws, row, key, com, new string[] { null, null });
                    for (int r = keyTop; r < row; r++)
                    {
                        string label = Convert.ToString(com.Track((Excel.Range)ws.Cells[r, 1]).Value2, CultureInfo.InvariantCulture) ?? string.Empty;
                        com.Track((Excel.Range)ws.Cells[r, 2]).NumberFormat = amount && (label.StartsWith("Overdue " + spec.AmountColumn, StringComparison.Ordinal) || label.StartsWith(spec.AmountColumn + " ", StringComparison.Ordinal)) ? AmountFormat
                            : label.StartsWith("Average", StringComparison.Ordinal) ? "#,##0.0" : "#,##0";
                    }
                    row++;

                    // ---- Group-wise aging ----
                    if (result.Groups.Count > 0 && spec.GroupColumn != null)
                    {
                        Heading(ws, row++, $"{spec.GroupColumn}-wise aging ({(amount ? spec.AmountColumn : "number of records")}, largest first)", com);
                        bool noDate = result.NoDate > 0;
                        var header = new List<object> { spec.GroupColumn };
                        header.AddRange(result.Buckets.Select(b => (object)b.Label));
                        if (noDate) header.Add(AgingResult.NoDateLabel);
                        header.AddRange(new object[] { "Total", "Records", "Oldest (days)" });
                        var lines = new List<object[]> { header.ToArray() };
                        int slots = result.Buckets.Count + (noDate ? 1 : 0);
                        var totals = new double[slots];
                        foreach (var g in result.Groups)
                        {
                            var line = new List<object> { g.Name };
                            for (int i = 0; i < slots; i++)
                            {
                                double v = amount ? g.Amounts[i] : g.Counts[i];
                                totals[i] += v;
                                line.Add(v == 0 ? null : (object)v);
                            }
                            line.Add(amount ? g.Total : g.Records);
                            line.Add(g.Records);
                            line.Add(g.MaxDays > 0 ? (object)g.MaxDays : null);
                            lines.Add(line.ToArray());
                        }
                        const int maxGroups = 5000;
                        bool cut = result.Groups.Count > maxGroups;
                        if (cut) { lines.RemoveRange(maxGroups + 1, lines.Count - maxGroups - 1); result.Warnings.Add($"Only the {maxGroups:N0} largest of {result.Groups.Count:N0} {spec.GroupColumn} values are listed in the {spec.GroupColumn}-wise table."); }
                        var total = new List<object> { "Total" };
                        total.AddRange(totals.Select(v => (object)v));
                        total.Add(amount ? result.TotalAmount : result.Records);
                        total.Add(result.Records);
                        total.Add(result.MaxDays > 0 ? (object)result.MaxDays : null);
                        lines.Add(total.ToArray());
                        string valueFormat = amount ? AmountFormat : "#,##0";
                        var formats = new List<string> { null };
                        formats.AddRange(Enumerable.Repeat(valueFormat, slots + 1));
                        formats.AddRange(new[] { "#,##0", "#,##0" });
                        int first = row + 1;
                        row = ReconWriter.Block(ws, row, lines, com, formats.ToArray());
                        Bold(ws, row - 1, header.Count, com);
                        // Older buckets in red, the bucket before them in amber.
                        int n = result.Buckets.Count;
                        for (int i = 0; i < n; i++)
                        {
                            int col = 2 + i;
                            string range = ExcelAddress.Range(first, col, row - 2, col);
                            if (i >= n - 2 && n >= 4) Highlight(ws, range, "=0", RedFill, RedText, com);
                            else if (i == n - 3 && n >= 4) Highlight(ws, range, "=0", AmberFill, AmberText, com);
                        }
                        row++;
                    }

                    // ---- Details ----
                    ReconWriter.Heading(ws, row++, "Records, oldest first (filter the Aging bucket column)", com);
                    int written = WriteDetails(ws, row, result, com);

                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    string status = $"{result.Records:N0} record(s): {result.OverdueRecords:N0} overdue"
                                    + (amount ? $" ({result.OverdueAmount.ToString("N2", CultureInfo.CurrentCulture)} of {result.TotalAmount.ToString("N2", CultureInfo.CurrentCulture)})" : string.Empty)
                                    + $", oldest {result.MaxDays:N0} day(s).";
                    var ok = OperationResult.Ok($"Created the aging analysis on the new sheet \"{ws.Name}\". {status}", ws.Name, "A1");
                    ok.Warnings.AddRange(result.Warnings);
                    if (written < result.Rows.Count) ok.Warnings.Add($"Only the first {written:N0} of {result.Rows.Count:N0} records fit on the sheet.");
                    _log.Info($"Aging written to {ws.Name}: {status}");
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the aging analysis failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the aging analysis: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        public static string Describe(AgingResult r)
        {
            var s = r.Spec;
            string basis = s.Basis == AgingBasis.DueDate
                ? $"Days past the due date in {s.DateColumn}"
                : s.CreditDays > 0 ? $"Days past {s.DateColumn} + {s.CreditDays} credit day(s)" : $"Days since {s.DateColumn}";
            string filter = s.IncludeStatuses != null ? $"  |  Only {s.StatusColumn}: {string.Join(", ", s.IncludeStatuses.Take(6))}{(s.IncludeStatuses.Count > 6 ? ", ..." : string.Empty)}" : string.Empty;
            string skipped = r.FilteredOut > 0 ? $"  |  {r.FilteredOut:N0} of {r.RowsRead:N0} rows left out" : string.Empty;
            return basis + filter + skipped;
        }

        private static object[] SummaryLine(string label, int records, double amount, AgingResult r, bool hasAmount)
        {
            object recShare = r.Records > 0 ? (object)((double)records / r.Records) : null;
            if (!hasAmount) return new object[] { label, records, recShare };
            object amtShare = Math.Abs(r.TotalAmount) > 0.005 ? (object)(amount / r.TotalAmount) : null;
            return new object[] { label, records, amount, amtShare, recShare };
        }

        private static void Bold(Excel.Worksheet ws, int row, int cols, ComScope com)
        {
            var range = com.Track(ws.Range[ExcelAddress.Range(row, 1, row, cols)]);
            com.Track(range.Font).Bold = true;
            com.Track(range.Interior).Color = 0xF2F2F2;
        }

        /// <summary>Colours the bucket labels: Not due green, the oldest two buckets red, the one before amber.</summary>
        private static void ColorBuckets(Excel.Worksheet ws, int firstRow, AgingResult r, ComScope com)
        {
            int n = r.Buckets.Count;
            for (int i = 0; i < n; i++)
            {
                int fill, text;
                if (i == 0) { fill = GreenFill; text = GreenText; }
                else if (i >= n - 2 && n >= 4) { fill = RedFill; text = RedText; }
                else if (i == n - 3 && n >= 4) { fill = AmberFill; text = AmberText; }
                else continue;
                var cell = com.Track((Excel.Range)ws.Cells[firstRow + i, 1]);
                com.Track(cell.Interior).Color = fill;
                com.Track(cell.Font).Color = text;
            }
        }

        private static void Heading(Excel.Worksheet ws, int row, string text, ComScope com) => ReconWriter.Heading(ws, row, text, com);

        private void Highlight(Excel.Worksheet ws, string address, string notEqual, int fill, int text, ComScope com)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                var fc = (Excel.FormatCondition)conditions.Add(Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlNotEqual, notEqual);
                com.Track(fc);
                com.Track(fc.Interior).Color = fill;
                com.Track(fc.Font).Color = text;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
        }

        private void HighlightText(Excel.Worksheet ws, string address, string value, int fill, int text, ComScope com)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                var fc = (Excel.FormatCondition)conditions.Add(Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlEqual, ReconWriter.Quote(value));
                com.Track(fc);
                com.Track(fc.Interior).Color = fill;
                com.Track(fc.Font).Color = text;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
        }

        private int WriteDetails(Excel.Worksheet ws, int top, AgingResult result, ComScope com)
        {
            var t = result.Source;
            var spec = result.Spec;
            int src = t.Headers.Length;
            bool dueColumn = spec.Basis == AgingBasis.DocumentDate && spec.CreditDays > 0;
            var headers = new List<string>(t.Headers.Select(h => string.IsNullOrWhiteSpace(h) ? "Column" : h));
            if (dueColumn) headers.Add("Due date");
            headers.Add(spec.Basis == AgingBasis.DocumentDate && spec.CreditDays == 0 ? "Days outstanding" : "Days overdue");
            headers.Add("Aging bucket");
            headers = ReconWriter.UniqueHeaders(headers);
            int cols = headers.Count;
            int dueCol = dueColumn ? src + 1 : 0, daysCol = src + (dueColumn ? 2 : 1), bucketCol = daysCol + 1;

            int available = ExcelAddress.MaxRows - top;
            int written = Math.Min(result.Rows.Count, available);
            var head = new object[1, cols];
            for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;

            int last = top + Math.Max(1, written);
            for (int c = 0; c < src; c++)
            {
                string f = t.NumberFormats != null && c < t.NumberFormats.Length ? t.NumberFormats[c] : null;
                if (string.Equals(t.Headers[c], spec.DateColumn, StringComparison.OrdinalIgnoreCase) && (string.IsNullOrEmpty(f) || f == "General")) f = "dd-mmm-yyyy";
                if (!string.IsNullOrEmpty(f) && f != "General")
                    try { com.Track(ws.Range[ExcelAddress.Range(top + 1, c + 1, last, c + 1)]).NumberFormat = f; } catch (COMException) { }
            }
            if (dueColumn) com.Track(ws.Range[ExcelAddress.Range(top + 1, dueCol, last, dueCol)]).NumberFormat = "dd-mmm-yyyy";
            com.Track(ws.Range[ExcelAddress.Range(top + 1, daysCol, last, daysCol)]).NumberFormat = "#,##0";

            int dateIndex = Array.FindIndex(t.Headers, h => string.Equals(h, spec.DateColumn, StringComparison.OrdinalIgnoreCase));
            const int chunk = 50_000;
            for (int start = 0; start < written; start += chunk)
            {
                int count = Math.Min(chunk, written - start);
                var block = new object[count, cols];
                for (int i = 0; i < count; i++)
                {
                    var rec = result.Rows[start + i];
                    for (int c = 0; c < src; c++)
                    {
                        var v = t.Rows[rec.Index, c];
                        // A date typed as text is written as a real date, so it sorts and filters as one.
                        if (c == dateIndex && v is string && rec.DueSerial.HasValue) v = rec.DueSerial.Value - (dueColumn ? spec.CreditDays : 0);
                        block[i, c] = ReconWriter.Cell(v);
                    }
                    if (dueColumn) block[i, dueCol - 1] = rec.DueSerial;
                    block[i, daysCol - 1] = rec.Days;
                    block[i, bucketCol - 1] = result.BucketLabel(rec.Bucket);
                }
                var range = ws.Range[ExcelAddress.Range(top + 1 + start, 1, top + start + count, cols)];
                try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
            }
            if (written == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No records";

            var all = com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]);
            try
            {
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, all, Type.Missing, Excel.XlYesNoGuess.xlYes));
                lo.Name = UniqueTableName(ws);
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
            }
            catch (COMException ex) { _log.Warn("Aging table formatting failed.", ex); }

            if (written > 0)
            {
                string bucketRange = ExcelAddress.Range(top + 1, bucketCol, last, bucketCol);
                int n = result.Buckets.Count;
                HighlightText(ws, bucketRange, result.Buckets[0].Label, GreenFill, GreenText, com);
                if (n >= 4)
                {
                    HighlightText(ws, bucketRange, result.Buckets[n - 1].Label, RedFill, RedText, com);
                    HighlightText(ws, bucketRange, result.Buckets[n - 2].Label, RedFill, RedText, com);
                    HighlightText(ws, bucketRange, result.Buckets[n - 3].Label, AmberFill, AmberText, com);
                }
                HighlightText(ws, bucketRange, AgingResult.NoDateLabel, AmberFill, AmberText, com);
            }
            com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(last, top + 2000), cols)]).Columns).AutoFit();
            for (int c = 1; c <= cols; c++)
            {
                var column = com.Track((Excel.Range)ws.Columns[c]);
                double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                if (w > 45) column.ColumnWidth = 45;
                else if (w < 9) column.ColumnWidth = 9;
            }
            if (top + 1 <= 40) FreezeAt(ws, top + 1, com);
            return written;
        }

        private static string UniqueTableName(Excel.Worksheet ws)
        {
            var wb = (Excel.Workbook)ws.Parent;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (Excel.Worksheet s in wb.Worksheets)
                {
                    foreach (Excel.ListObject lo in s.ListObjects) { names.Add(lo.Name); Marshal.ReleaseComObject(lo); }
                    Marshal.ReleaseComObject(s);
                }
            }
            finally { Marshal.ReleaseComObject(wb); }
            for (int i = 1; ; i++) { string n = i == 1 ? "tblAging" : "tblAging" + i; if (!names.Contains(n)) return n; }
        }

        private void FreezeAt(Excel.Worksheet ws, int firstDataRow, ComScope com)
        {
            var window = _app.ActiveWindow;
            if (window == null) return;
            try
            {
                ws.Activate();
                window.FreezePanes = false;
                window.ScrollRow = 1;
                window.SplitColumn = 0;
                window.SplitRow = firstDataRow - 1;
                window.FreezePanes = true;
            }
            catch (COMException) { }
        }
    }
}
