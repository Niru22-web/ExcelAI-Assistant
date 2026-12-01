using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelAI.Cleaning;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// Writes extracted values either as new columns to the right of the data (existing cells are never
    /// overwritten unless the user confirmed replacing same-named columns) or to a new sheet with a copy of the data.
    /// </summary>
    internal sealed class ExtractWriter
    {
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public ExtractWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        private static string FormatOf(ExtractKind k) => k switch
        {
            ExtractKind.Amount => "#,##0.00",
            ExtractKind.Date => "dd-mmm-yyyy",
            _ => "@"   // identifiers keep leading zeros and all their digits
        };

        private static object CellValue(object v, ExtractKind k) => v switch
        {
            null => null,
            double d => d,
            string s => ExcelText.ForValue2(s),
            _ => v
        };

        public OperationResult Write(Excel.Workbook wb, ExtractResult result)
        {
            return result.Spec.Target == ExtractTarget.NewSheet ? WriteSheet(wb, result) : WriteColumns(wb, result);
        }

        private OperationResult WriteColumns(Excel.Workbook wb, ExtractResult result)
        {
            var t = result.Source;
            using var com = new ComScope();
            var ws = SheetLookup.Find(wb, t.Name);
            if (ws == null) return OperationResult.Fail($"The sheet {t.Name} was not found.");
            com.Track(ws);
            if (ws.ProtectContents) return OperationResult.Fail($"{ws.Name} is protected. Unprotect it (Review > Unprotect Sheet), or extract to a new sheet.");
            if (t.SheetColumns == null || t.FirstDataRow <= 0) return OperationResult.Fail("The position of the data on the sheet is not known; extract to a new sheet instead.");

            int headerRow = t.HeaderRow;
            int firstRow = t.FirstDataRow;
            int lastRow = t.SheetRows != null ? t.SheetRows.Max() : firstRow + t.RowCount - 1;
            int lastCol = t.SheetColumns.Max();

            // Where each field goes: a same-named existing column (only when replacing was confirmed) or the next empty column.
            var targets = new int[result.Fields.Count];
            var replaced = new List<string>();
            var used = new HashSet<int>();
            int next = lastCol + 1;
            for (int i = 0; i < result.Fields.Count; i++)
            {
                int existing = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), result.Fields[i].Name.Trim(), StringComparison.OrdinalIgnoreCase));
                if (existing >= 0)
                {
                    if (!result.Spec.ReplaceExisting) return OperationResult.Fail($"{t.Name} already has a column named {t.Headers[existing]}. Confirm replacing it, or rename the field.");
                    targets[i] = t.SheetColumns[existing];
                    used.Add(targets[i]);
                    replaced.Add(t.Headers[existing]);
                    continue;
                }
                while (used.Contains(next) || !ColumnEmpty(ws, headerRow, lastRow, next, com)) next++;
                if (next > ExcelAddress.MaxColumns) return OperationResult.Fail("There is no free column to the right of the data.");
                targets[i] = next;
                used.Add(next);
                next++;
            }

            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                var calc = _app.Calculation;
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    var headerStyle = com.Track((Excel.Range)ws.Cells[headerRow, t.SheetColumns[t.SheetColumns.Length - 1]]);
                    int n = lastRow - firstRow + 1;
                    var rowIndex = new Dictionary<int, int>();
                    for (int r = 0; r < t.RowCount; r++) rowIndex[t.SheetRow(r)] = r;
                    for (int i = 0; i < result.Fields.Count; i++)
                    {
                        var f = result.Fields[i];
                        int col = targets[i];
                        var body = com.Track(ws.Range[ExcelAddress.Range(firstRow, col, lastRow, col)]);
                        // Rows that were not processed (hidden by the filter) keep what they had.
                        object[,] old = null;
                        if (result.Spec.ExcludedSheetRows != null && result.Spec.ExcludedSheetRows.Count > 0)
                        {
                            var v = body.Value2;
                            old = v as object[,];
                            if (old == null && n == 1) { old = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 }); old[1, 1] = v; }
                        }
                        body.NumberFormat = f.NumberFormat ?? FormatOf(f.Kind);
                        var data = new object[n, 1];
                        for (int k = 0; k < n; k++)
                        {
                            int sheetRow = firstRow + k;
                            if (result.Spec.ExcludedSheetRows != null && result.Spec.ExcludedSheetRows.Contains(sheetRow)) { data[k, 0] = old?[k + 1, 1]; continue; }
                            data[k, 0] = rowIndex.TryGetValue(sheetRow, out int r) ? (f.IsFormula ? result.Values[r, i] : CellValue(result.Values[r, i], f.Kind)) : null;
                        }
                        body.Value2 = data;

                        var head = com.Track((Excel.Range)ws.Cells[headerRow, col]);
                        head.Value2 = ExcelText.ForValue2(f.Name);
                        try
                        {
                            com.Track(head.Font).Bold = com.Track(headerStyle.Font).Bold;
                            com.Track(head.Font).Color = com.Track(headerStyle.Font).Color;
                            var fill = com.Track(headerStyle.Interior);
                            if (Convert.ToInt32(fill.ColorIndex, CultureInfo.InvariantCulture) != (int)Excel.XlColorIndex.xlColorIndexNone)
                                com.Track(head.Interior).Color = fill.Color;
                            head.HorizontalAlignment = headerStyle.HorizontalAlignment;
                        }
                        catch (COMException) { }
                        catch (InvalidCastException) { }
                    }
                    ExtendTable(ws, headerRow, lastRow, lastCol, targets, com);
                    foreach (int col in targets)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[col]);
                        com.Track(com.Track(ws.Range[ExcelAddress.Range(headerRow, col, Math.Min(lastRow, headerRow + 2000), col)]).Columns).AutoFit();
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 40) column.ColumnWidth = 40; else if (w < 8) column.ColumnWidth = 8;
                    }
                    _app.Calculation = calc;
                }
                catch (COMException ex)
                {
                    _log.Error("Writing extracted columns failed.", ex);
                    return OperationResult.Fail("Excel could not write the extracted columns: " + ex.Message);
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }

            string where = targets.Length == 1 ? ColumnName(targets[0]) : $"{ColumnName(targets.Min())}-{ColumnName(targets.Max())}";
            var ok = OperationResult.Ok($"{(replaced.Count > 0 ? "Wrote" : "Added")} {result.Fields.Count} column(s) {(replaced.Count > 0 ? "on" : "to")} {t.Name} ({where}): "
                + string.Join(", ", result.Fields.Select((f, i) => $"{f.Name} {result.Found[i]:N0}")) + $" of {result.RowsWithText:N0} text row(s).", t.Name, ExcelAddress.Range(headerRow, targets.Min(), headerRow, targets.Min()));
            if (replaced.Count > 0) ok.Warnings.Add("Replaced the existing column(s): " + string.Join(", ", replaced) + ".");
            ok.Warnings.AddRange(result.Warnings);
            _log.Info(ok.Message);
            return ok;
        }

        private static bool ColumnEmpty(Excel.Worksheet ws, int top, int bottom, int col, ComScope com)
        {
            var range = com.Track(ws.Range[ExcelAddress.Range(top, col, bottom, col)]);
            return Convert.ToDouble(ws.Application.WorksheetFunction.CountA(range), CultureInfo.InvariantCulture) == 0;
        }

        /// <summary>When the data is an Excel Table and the new columns sit right next to it, the table is widened to include them.</summary>
        private void ExtendTable(Excel.Worksheet ws, int headerRow, int lastRow, int lastCol, int[] targets, ComScope com)
        {
            try
            {
                var lo = com.Track((Excel.Range)ws.Cells[headerRow, lastCol]).ListObject;
                if (lo == null) return;
                com.Track(lo);
                var range = com.Track(lo.Range);
                int right = range.Column + range.Columns.Count - 1;
                var sorted = targets.OrderBy(c => c).ToList();
                int newRight = right;
                foreach (int c in sorted) { if (c == newRight + 1) newRight = c; }
                if (newRight > right)
                    lo.Resize(com.Track(ws.Range[ExcelAddress.Range(range.Row, range.Column, range.Row + range.Rows.Count - 1, newRight)]));
            }
            catch (COMException ex) { _log.Warn("Could not widen the Excel Table to the extracted columns.", ex); }
        }

        private static string ColumnName(int col)
        {
            string s = string.Empty;
            while (col > 0) { int m = (col - 1) % 26; s = (char)('A' + m) + s; col = (col - 1) / 26; }
            return s;
        }

        private OperationResult WriteSheet(Excel.Workbook wb, ExtractResult result)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var t = result.Source;
            using var com = new ComScope();
            Excel.Worksheet ws = null;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                var calc = _app.Calculation;
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    var sheets = com.Track(wb.Worksheets);
                    ws = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                    ws.Name = SheetNames.Unique(wb, $"{TextUtil.Truncate(t.Name, 20)} extracted");
                    var rows = Enumerable.Range(0, t.RowCount).Where(r => result.Spec.ExcludedSheetRows == null || !result.Spec.ExcludedSheetRows.Contains(t.SheetRow(r))).ToList();
                    int src = t.Headers.Length, cols = src + result.Fields.Count;
                    var headers = ReconWriter.UniqueHeaders(t.Headers.Concat(result.Fields.Select(f => f.Name)).ToList());
                    var head = new object[1, cols];
                    for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
                    com.Track(ws.Range[ExcelAddress.Range(1, 1, 1, cols)]).Value2 = head;
                    int last = 1 + Math.Max(1, rows.Count);
                    for (int c = 0; c < src; c++)
                    {
                        string fmt = t.NumberFormats != null && c < t.NumberFormats.Length ? t.NumberFormats[c] : null;
                        if (!string.IsNullOrEmpty(fmt) && fmt != "General")
                            try { com.Track(ws.Range[ExcelAddress.Range(2, c + 1, last, c + 1)]).NumberFormat = fmt; } catch (COMException) { }
                    }
                    for (int i = 0; i < result.Fields.Count; i++)
                        com.Track(ws.Range[ExcelAddress.Range(2, src + i + 1, last, src + i + 1)]).NumberFormat = result.Fields[i].NumberFormat ?? FormatOf(result.Fields[i].Kind);
                    const int chunk = 50_000;
                    for (int start = 0; start < rows.Count; start += chunk)
                    {
                        int count = Math.Min(chunk, rows.Count - start);
                        var block = new object[count, cols];
                        for (int k = 0; k < count; k++)
                        {
                            int r = rows[start + k];
                            for (int c = 0; c < src; c++) block[k, c] = SheetLookup.Cell(t.Rows[r, c]);
                            for (int i = 0; i < result.Fields.Count; i++) block[k, src + i] = result.Fields[i].IsFormula ? result.Values[r, i] : CellValue(result.Values[r, i], result.Fields[i].Kind);
                        }
                        var range = ws.Range[ExcelAddress.Range(2 + start, 1, 1 + start + count, cols)];
                        try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
                    }
                    try
                    {
                        var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(1, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                        try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
                    }
                    catch (COMException ex) { _log.Warn("Extraction table formatting failed.", ex); }
                    com.Track(com.Track(ws.Range[ExcelAddress.Range(1, 1, Math.Min(last, 2001), cols)]).Columns).AutoFit();
                    for (int c = 1; c <= cols; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 45) column.ColumnWidth = 45; else if (w < 8) column.ColumnWidth = 8;
                    }
                    _app.Calculation = calc;
                    ws.Activate();
                    var ok = OperationResult.Ok($"Created the sheet \"{ws.Name}\" with {rows.Count:N0} row(s) and the extracted column(s): "
                        + string.Join(", ", result.Fields.Select((f, i) => $"{f.Name} {result.Found[i]:N0}")) + ".", ws.Name, "A1");
                    ok.Warnings.AddRange(result.Warnings);
                    _log.Info(ok.Message);
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the extraction sheet failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the extracted data: " + ex.Message + " No changes were kept.");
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
