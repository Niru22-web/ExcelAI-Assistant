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
    /// Writes the records that meet the filter: copied to a new sheet (values and number formats, as an Excel Table
    /// under the criteria), or marked Yes/No in a new column next to the data (never overwriting existing cells).
    /// </summary>
    internal sealed class FilterWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public FilterWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Write(Excel.Workbook wb, FilterResult r) => r.Spec.Target == FilterTarget.FlagColumn ? Flag(wb, r) : Copy(wb, r);

        private OperationResult Flag(Excel.Workbook wb, FilterResult r)
        {
            var t = r.Source;
            var values = new object[t.RowCount, 1];
            var match = new HashSet<int>(r.Rows);
            for (int i = 0; i < t.RowCount; i++)
            {
                bool skipped = r.Spec.ExcludedSheetRows != null && r.Spec.ExcludedSheetRows.Contains(t.SheetRow(i));
                bool empty = Enumerable.Range(0, t.Headers.Length).All(c => t.Rows[i, c] == null || t.Rows[i, c] is string s && s.Trim().Length == 0);
                if (!skipped && !empty) values[i, 0] = match.Contains(i) ? "Yes" : "No";
            }
            var ex = new ExtractResult
            {
                Spec = new ExtractSpec { Target = ExtractTarget.Columns, ReplaceExisting = r.Spec.ReplaceExisting, ExcludedSheetRows = r.Spec.ExcludedSheetRows },
                Source = t,
                Fields = new List<ExtractField> { new ExtractField { Kind = ExtractKind.Pattern, Name = string.IsNullOrWhiteSpace(r.Spec.FlagName) ? "Matches filter" : r.Spec.FlagName.Trim() } },
                Values = values,
                Found = new[] { r.Rows.Count },
                RowsWithText = r.RowsChecked
            };
            var op = new ExtractWriter(_app, _log).Write(wb, ex);
            if (!op.Success) return op;
            var ok = OperationResult.Ok($"Marked {r.Rows.Count:N0} of {r.RowsChecked:N0} record(s) \"Yes\" in the {(r.Spec.ReplaceExisting ? "" : "new ")}column \"{ex.Fields[0].Name}\" on {t.Name} ({r.Description}). Filter that column on Yes to see them.", op.SheetName, op.Address);
            ok.Warnings.AddRange(op.Warnings.Where(w => w.StartsWith("Replaced", StringComparison.Ordinal)));
            ok.Warnings.AddRange(r.Warnings);
            return ok;
        }

        private OperationResult Copy(Excel.Workbook wb, FilterResult r)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var t = r.Source;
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
                    ws.Name = SheetNames.Unique(wb, $"{TextUtil.Truncate(t.Name, 22)} filtered");
                    ReconWriter.Set(ws, 1, 1, $"{r.Rows.Count:N0} of {r.RowsChecked:N0} record(s) of {t.Name}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 14; tf.Bold = true; tf.Color = Green;
                    ReconWriter.Set(ws, 2, 1, $"Where {r.Description}  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;

                    int top = 4, cols = t.Headers.Length, n = Math.Min(r.Rows.Count, ExcelAddress.MaxRows - top), last = top + Math.Max(1, n);
                    var headers = ReconWriter.UniqueHeaders(t.Headers.ToList());
                    var head = new object[1, cols];
                    for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
                    com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;
                    for (int c = 0; c < cols; c++)
                    {
                        string f = t.NumberFormats != null && c < t.NumberFormats.Length ? t.NumberFormats[c] : null;
                        if (!string.IsNullOrEmpty(f) && f != "General")
                            try { com.Track(ws.Range[ExcelAddress.Range(top + 1, c + 1, last, c + 1)]).NumberFormat = f; } catch (COMException) { }
                    }
                    const int chunk = 50_000;
                    for (int start = 0; start < n; start += chunk)
                    {
                        int count = Math.Min(chunk, n - start);
                        var block = new object[count, cols];
                        for (int i = 0; i < count; i++) for (int c = 0; c < cols; c++) block[i, c] = SheetLookup.Cell(t.Rows[r.Rows[start + i], c]);
                        var range = ws.Range[ExcelAddress.Range(top + 1 + start, 1, top + start + count, cols)];
                        try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
                    }
                    if (n == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No records meet the filter";
                    try
                    {
                        var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                        try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
                    }
                    catch (COMException ex) { _log.Warn("Filter table formatting failed.", ex); }
                    com.Track(com.Track(ws.Range[ExcelAddress.Range(top, 1, Math.Min(last, top + 2000), cols)]).Columns).AutoFit();
                    for (int c = 1; c <= cols; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 45) column.ColumnWidth = 45; else if (w < 8) column.ColumnWidth = 8;
                    }
                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    var ok = OperationResult.Ok($"Copied {r.Rows.Count:N0} of {r.RowsChecked:N0} record(s) to the new sheet \"{ws.Name}\" ({r.Description}).", ws.Name, "A1");
                    ok.Warnings.AddRange(r.Warnings);
                    if (n < r.Rows.Count) ok.Warnings.Add($"Only the first {n:N0} records fit on the sheet.");
                    _log.Info(ok.Message);
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the filtered records failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the filtered records: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }
    }
}
