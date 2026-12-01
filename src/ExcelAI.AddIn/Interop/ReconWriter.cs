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
    /// Writes a reconciliation to a new worksheet: record summary, column-wise summary, optional group-wise
    /// summary and the record-level detail as a filterable Excel Table with differences highlighted.
    /// The two source sheets are only read, never changed. A failed write removes the new sheet.
    /// </summary>
    internal sealed class ReconWriter
    {
        private const int Green = 0x417C10;          // #107C41 (BGR)
        private const int HeaderText = 0xFFFFFF;
        private const int Muted = 0x736859;
        private const int RedFill = 0xCEC7FF;        // #FFC7CE
        private const int RedText = 0x06009C;        // #9C0006
        private const int AmberFill = 0x9CEBFF;      // #FFEB9C
        private const int AmberText = 0x005C9C;      // #9C5C00
        private const int GreenFill = 0xCEEFC6;      // #C6EFCE
        private const int GreenText = 0x006100;      // #006100

        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public ReconWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public static string StatusText(ReconStatus s, ReconSpec spec) => s switch
        {
            ReconStatus.Matched => "Matched",
            ReconStatus.Mismatched => "Mismatched",
            ReconStatus.OnlyInA => "Only in " + spec.NameA,
            _ => "Only in " + spec.NameB
        };

        public OperationResult Write(Excel.Workbook wb, ReconResult result)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var spec = result.Spec;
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
                    ws.Name = SheetNames.Unique(wb, $"Reco {TextUtil.Truncate(spec.NameA, 12)} vs {TextUtil.Truncate(spec.NameB, 12)}");
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }

                    // ---- Title ----
                    var output = spec.Output ?? new ReconOutput();
                    Set(ws, 1, 1, $"Reconciliation: {spec.NameA} vs {spec.NameB}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    string compared = spec.Compare.Count == 0 ? "none (presence only)" : string.Join(", ", spec.Compare.Select(c => c.Label));
                    Set(ws, 2, 1, $"Matched on: {string.Join(" + ", spec.Keys.Select(k => k.Label))}  |  Compared: {compared}  |  Difference = {spec.DifferenceFormula}, tolerance {spec.Tolerance.ToString("0.########", CultureInfo.CurrentCulture)}  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;

                    // ---- Record summary ----
                    if (output.RecordSummary)
                    {
                        Heading(ws, row++, "Record summary", com);
                        var summary = new List<object[]>
                        {
                            new object[] { "Status", "Records", "Meaning" },
                            new object[] { "Matched", result.Matched, "Found in both sheets; every compared column agrees" },
                            new object[] { "Mismatched", result.Mismatched, "Found in both sheets; at least one compared column differs" },
                            new object[] { StatusText(ReconStatus.OnlyInA, spec), result.OnlyInA, $"Key found in {spec.NameA} but not in {spec.NameB}" },
                            new object[] { StatusText(ReconStatus.OnlyInB, spec), result.OnlyInB, $"Key found in {spec.NameB} but not in {spec.NameA}" },
                            new object[] { "Rows read", $"{result.RowsA:N0} in {spec.NameA}, {result.RowsB:N0} in {spec.NameB}", result.FullyReconciled ? "Fully reconciled" : "Differences found: see the details below" }
                        };
                        row = Block(ws, row, summary, com, numberFormats: new[] { null, "#,##0", null });
                        row++;
                    }

                    // ---- Column-wise summary ----
                    if (output.ColumnSummary && result.Columns.Count > 0)
                    {
                        Heading(ws, row++, "Column-wise reconciliation", com);
                        var cols = new List<object[]> { new object[] { "Column", "Type", "Records compared", "Matched", "Mismatched", $"Total in {spec.NameA}", $"Total in {spec.NameB}", $"Difference ({spec.DifferenceFormula})", "Difference on records in both" } };
                        foreach (var c in result.Columns)
                            cols.Add(new object[]
                            {
                                c.Column.Label, c.TypeName, c.Compared, c.Matched, c.Mismatched,
                                c.Numeric ? (object)c.TotalA : null, c.Numeric ? (object)c.TotalB : null,
                                c.Numeric ? (object)c.Difference : null, c.Numeric ? (object)c.MatchedRecordsDifference : null
                            });
                        int first = row + 1;
                        row = Block(ws, row, cols, com, numberFormats: new[] { null, null, "#,##0", "#,##0", "#,##0", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00" });
                        Highlight(ws, ExcelAddress.Range(first, 5, row - 1, 5), Excel.XlFormatConditionOperator.xlGreater, "=0", null, com);
                        Highlight(ws, ExcelAddress.Range(first, 8, row - 1, 9), Excel.XlFormatConditionOperator.xlNotBetween, Num(-spec.Tolerance), Num(spec.Tolerance), com);
                        row++;
                    }

                    // ---- Group / description-wise summary ----
                    if (output.GroupSummary && result.Groups.Count > 0 && spec.GroupBy != null)
                    {
                        Heading(ws, row++, spec.IsFiltered ? $"{spec.GroupBy.A}-wise reconciliation (selected items)" : $"{spec.GroupBy.A}-wise reconciliation", com);
                        var header = new List<object> { spec.GroupBy.A, $"Rows in {spec.NameA}", $"Rows in {spec.NameB}", "Matched", "Mismatched", StatusText(ReconStatus.OnlyInA, spec), StatusText(ReconStatus.OnlyInB, spec) };
                        var formats = new List<string> { null, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0" };
                        foreach (int i in result.NumericColumns)
                        {
                            string label = result.Columns[i].Column.A;
                            header.AddRange(new object[] { $"{label} ({spec.NameA})", $"{label} ({spec.NameB})", $"{label} difference" });
                            formats.AddRange(new[] { "#,##0.00", "#,##0.00", "#,##0.00" });
                        }
                        var groups = new List<object[]> { header.ToArray() };
                        foreach (var g in result.Groups)
                        {
                            var line = new List<object> { g.Group, g.RowsA, g.RowsB, g.Matched, g.Mismatched, g.OnlyInA, g.OnlyInB };
                            for (int k = 0; k < result.NumericColumns.Count; k++) line.AddRange(new object[] { g.TotalsA[k], g.TotalsB[k], g.Differences[k] });
                            groups.Add(line.ToArray());
                        }
                        int first = row + 1;
                        row = Block(ws, row, groups, com, formats.ToArray(), maxRows: 5000);
                        Highlight(ws, ExcelAddress.Range(first, 5, row - 1, 7), Excel.XlFormatConditionOperator.xlGreater, "=0", null, com);
                        for (int k = 0; k < result.NumericColumns.Count; k++)
                        {
                            int col = 8 + k * 3 + 2;
                            Highlight(ws, ExcelAddress.Range(first, col, row - 1, col), Excel.XlFormatConditionOperator.xlNotBetween, Num(-spec.Tolerance), Num(spec.Tolerance), com);
                        }
                        if (result.Groups.Count > 5000) result.Warnings.Add($"Only the first 5,000 of {result.Groups.Count:N0} groups are listed.");
                        row++;
                    }

                    // ---- Details ----
                    int detailRows = 0, detailWanted = 0;
                    if (output.Details)
                    {
                        var shown = output.DetailStatuses.Count == 4 ? "all records" : string.Join(", ", output.DetailStatuses.OrderBy(s => (int)s).Select(s => StatusText(s, spec)));
                        Heading(ws, row++, $"Record details: {shown} (filter the Status column; differences are highlighted)", com);
                        var rows = result.Rows.Where(r => output.DetailStatuses.Contains(r.Status)).ToList();
                        detailWanted = rows.Count;
                        WriteDetails(ws, row, result, rows, com, out detailRows, out int lastCol);
                    }

                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    string status = result.FullyReconciled
                        ? $"Fully reconciled: all {result.Matched:N0} record(s) match."
                        : $"{result.Matched:N0} matched, {result.Mismatched:N0} mismatched, {result.OnlyInA:N0} only in {spec.NameA}, {result.OnlyInB:N0} only in {spec.NameB}.";
                    var ok = OperationResult.Ok($"Created the reconciliation on the new sheet \"{ws.Name}\". {status}", ws.Name, "A1");
                    ok.Warnings.AddRange(result.Warnings);
                    if (detailRows < detailWanted) ok.Warnings.Add($"Only the first {detailRows:N0} of {detailWanted:N0} records fit on the sheet.");
                    _log.Info($"Reconciliation written to {ws.Name}: {status}");
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the reconciliation failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the reconciliation: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        private static bool LooksLikeDate(string f)
        {
            if (string.IsNullOrEmpty(f) || f == "General" || f == "@") return false;
            var s = System.Text.RegularExpressions.Regex.Replace(f, @"""[^""]*""|\[[^\]]*\]|\\.", string.Empty).ToLowerInvariant();
            return s.IndexOfAny(new[] { 'd', 'y', 'm' }) >= 0 && s.IndexOfAny(new[] { '0', '#' }) < 0;
        }

        private static string ValueFormat(ReconColumnSummary col, string sourceFormat)
        {
            if (col.IsDate) return LooksLikeDate(sourceFormat) ? sourceFormat : "dd-mmm-yyyy";
            if (col.Numeric) return string.IsNullOrEmpty(sourceFormat) || sourceFormat == "General" || sourceFormat == "@" ? "#,##0.00" : sourceFormat;
            return sourceFormat == "@" ? null : sourceFormat;
        }

        private void WriteDetails(Excel.Worksheet ws, int top, ReconResult result, List<ReconRow> rows, ComScope com, out int written, out int lastCol)
        {
            var spec = result.Spec;
            var headers = new List<string> { "Status" };
            var kinds = new List<char> { 's' };                 // s status, k key, x shown, a/b value, d difference, m match flag, r row
            var formats = new List<string> { null };
            for (int k = 0; k < spec.Keys.Count; k++) { headers.Add(spec.Keys[k].A); kinds.Add('k'); formats.Add(result.KeyFormats?[k]); }
            for (int s = 0; s < spec.Show.Count; s++)
            {
                var sc = spec.Show[s];
                if (sc.A != null) { headers.Add($"{sc.A} ({spec.NameA})"); kinds.Add('x'); formats.Add(result.ShowFormatsA?[s]); }
                if (sc.B != null) { headers.Add($"{sc.B} ({spec.NameB})"); kinds.Add('x'); formats.Add(result.ShowFormatsB?[s]); }
            }
            for (int i = 0; i < result.Columns.Count; i++)
            {
                var c = result.Columns[i];
                headers.Add($"{c.Column.A} ({spec.NameA})"); kinds.Add('a'); formats.Add(ValueFormat(c, c.NumberFormat));
                headers.Add($"{c.Column.B} ({spec.NameB})"); kinds.Add('b'); formats.Add(ValueFormat(c, c.NumberFormatB));
                headers.Add(c.Numeric ? $"{c.Column.A} difference" : $"{c.Column.A} matches"); kinds.Add(c.Numeric ? 'd' : 'm');
                formats.Add(c.Numeric ? "#,##0.00;[Red]-#,##0.00" : null);
            }
            headers.Add($"Row in {spec.NameA}"); kinds.Add('r'); formats.Add(null);
            headers.Add($"Row in {spec.NameB}"); kinds.Add('r'); formats.Add(null);
            headers = UniqueHeaders(headers);
            lastCol = headers.Count;

            int available = ExcelAddress.MaxRows - top;
            written = Math.Min(rows.Count, available);
            var head = new object[1, headers.Count];
            for (int c = 0; c < headers.Count; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top, headers.Count)]).Value2 = head;

            // Column formats before the values (dates keep looking like dates, amounts like amounts).
            for (int c = 0; c < formats.Count; c++) Format(ws, top + 1, top + Math.Max(1, written), c + 1, formats[c], com);

            const int chunk = 50_000;
            for (int start = 0; start < written; start += chunk)
            {
                int count = Math.Min(chunk, written - start);
                var block = new object[count, headers.Count];
                for (int r = 0; r < count; r++)
                {
                    var rec = rows[start + r];
                    int c = 0;
                    block[r, c++] = StatusText(rec.Status, spec);
                    foreach (var k in rec.Keys) block[r, c++] = Cell(k);
                    for (int s = 0; s < spec.Show.Count; s++)
                    {
                        if (spec.Show[s].A != null) block[r, c++] = Cell(rec.ShowA?[s]);
                        if (spec.Show[s].B != null) block[r, c++] = Cell(rec.ShowB?[s]);
                    }
                    for (int i = 0; i < result.Columns.Count; i++)
                    {
                        bool inA = rec.RowA > 0, inB = rec.RowB > 0;
                        block[r, c++] = inA ? Cell(rec.ValuesA[i]) : null;
                        block[r, c++] = inB ? Cell(rec.ValuesB[i]) : null;
                        if (inA && inB) block[r, c++] = result.Columns[i].Numeric ? (object)rec.Differences[i] : rec.Differs[i] ? "No" : "Yes";
                        else block[r, c++] = null;
                    }
                    block[r, c++] = rec.RowA > 0 ? (object)rec.RowA : null;
                    block[r, c] = rec.RowB > 0 ? (object)rec.RowB : null;
                }
                var range = ws.Range[ExcelAddress.Range(top + 1 + start, 1, top + start + count, headers.Count)];
                try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
            }

            // Excel Table for filtering/sorting; then highlight problems.
            int bottom = top + Math.Max(1, written);
            if (written == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No records";
            var all = com.Track(ws.Range[ExcelAddress.Range(top, 1, bottom, headers.Count)]);
            try
            {
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, all, Type.Missing, Excel.XlYesNoGuess.xlYes));
                lo.Name = UniqueTableName(ws);
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
            }
            catch (COMException ex) { _log.Warn("Reconciliation table formatting failed.", ex); }

            if (written > 0)
            {
                string statusRange = ExcelAddress.Range(top + 1, 1, bottom, 1);
                Highlight(ws, statusRange, Excel.XlFormatConditionOperator.xlEqual, Quote("Mismatched"), null, com, AmberFill, AmberText);
                Highlight(ws, statusRange, Excel.XlFormatConditionOperator.xlEqual, Quote(StatusText(ReconStatus.OnlyInA, spec)), null, com);
                Highlight(ws, statusRange, Excel.XlFormatConditionOperator.xlEqual, Quote(StatusText(ReconStatus.OnlyInB, spec)), null, com);
                Highlight(ws, statusRange, Excel.XlFormatConditionOperator.xlEqual, Quote("Matched"), null, com, GreenFill, GreenText);
                for (int c = 0; c < kinds.Count; c++)
                {
                    string colRange = ExcelAddress.Range(top + 1, c + 1, bottom, c + 1);
                    if (kinds[c] == 'd') Highlight(ws, colRange, Excel.XlFormatConditionOperator.xlNotBetween, Num(-spec.Tolerance), Num(spec.Tolerance), com);
                    else if (kinds[c] == 'm') Highlight(ws, colRange, Excel.XlFormatConditionOperator.xlEqual, Quote("No"), null, com);
                }
            }
            com.Track(com.Track(ws.Range[ExcelAddress.Range(top, 1, Math.Min(bottom, top + 2000), headers.Count)]).Columns).AutoFit();
            for (int c = 1; c <= headers.Count; c++)
            {
                var column = com.Track((Excel.Range)ws.Columns[c]);
                if (Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture) > 45) column.ColumnWidth = 45;
                if (Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture) < 9) column.ColumnWidth = 9;
            }
            if (top + 1 <= 30) FreezeAt(ws, top + 1, com); // freezing deeper would hide most of the screen
        }

        internal static object Cell(object v) => v is int ? null : v is string s ? ExcelText.ForValue2(s) : v; // error values are not copied

        internal static List<string> UniqueHeaders(List<string> headers)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var list = new List<string>();
            foreach (var h0 in headers)
            {
                string h = string.IsNullOrWhiteSpace(h0) ? "Column" : h0.Trim();
                string candidate = h;
                for (int i = 2; !seen.Add(candidate); i++) candidate = $"{h} {i}";
                list.Add(candidate);
            }
            return list;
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
            for (int i = 1; ; i++) { string n = i == 1 ? "tblReconciliation" : "tblReconciliation" + i; if (!names.Contains(n)) return n; }
        }

        internal static string Quote(string s) => "=\"" + s.Replace("\"", "\"\"") + "\"";
        internal static string Num(double d) => "=" + d.ToString("R", CultureInfo.InvariantCulture);

        internal static void Set(Excel.Worksheet ws, int row, int col, object value, ComScope com) =>
            com.Track((Excel.Range)ws.Cells[row, col]).Value2 = value is string s ? ExcelText.ForValue2(s) : value;

        internal static void Heading(Excel.Worksheet ws, int row, string text, ComScope com)
        {
            Set(ws, row, 1, text, com);
            var f = com.Track(com.Track((Excel.Range)ws.Cells[row, 1]).Font); f.Size = 12; f.Bold = true; f.Color = Green;
        }

        /// <summary>Writes a small header + rows block; returns the row after it.</summary>
        internal static int Block(Excel.Worksheet ws, int top, List<object[]> lines, ComScope com, string[] numberFormats, int maxRows = int.MaxValue)
        {
            int cols = lines.Max(l => l.Length);
            int count = lines.Count - 1 > maxRows ? maxRows + 1 : lines.Count; // header + at most maxRows rows (no int overflow)
            var data = new object[count, cols];
            for (int r = 0; r < count; r++)
                for (int c = 0; c < lines[r].Length; c++) data[r, c] = lines[r][c] is string s ? ExcelText.ForValue2(s) : lines[r][c];
            for (int c = 0; c < cols && c < numberFormats.Length; c++)
                if (numberFormats[c] != null && count > 1) com.Track(ws.Range[ExcelAddress.Range(top + 1, c + 1, top + count - 1, c + 1)]).NumberFormat = numberFormats[c];
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top + count - 1, cols)]).Value2 = data;
            var head = com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]);
            var hf = com.Track(head.Font); hf.Bold = true; hf.Color = HeaderText;
            com.Track(head.Interior).Color = Green;
            var body = com.Track(ws.Range[ExcelAddress.Range(top, 1, top + count - 1, cols)]);
            var borders = com.Track(body.Borders);
            borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            borders.Color = 0xD5E6DA;
            return top + count;
        }

        private static void Format(Excel.Worksheet ws, int r0, int r1, int col, string format, ComScope com)
        {
            if (string.IsNullOrEmpty(format) || format == "General") return;
            try { com.Track(ws.Range[ExcelAddress.Range(r0, col, r1, col)]).NumberFormat = format; } catch (COMException) { }
        }

        /// <summary>Cell-value conditional format (no relative references, so it does not depend on the active cell).</summary>
        private void Highlight(Excel.Worksheet ws, string address, Excel.XlFormatConditionOperator op, string f1, string f2, ComScope com, int fill = RedFill, int text = RedText)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                var fc = (Excel.FormatCondition)(f2 == null
                    ? conditions.Add(Excel.XlFormatConditionType.xlCellValue, op, f1)
                    : conditions.Add(Excel.XlFormatConditionType.xlCellValue, op, f1, f2));
                com.Track(fc);
                com.Track(fc.Interior).Color = fill;
                com.Track(fc.Font).Color = text;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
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
