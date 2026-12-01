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
    /// <summary>A result sheet: title, a summary block, and a detail table (Excel Table) whose status column is coloured.</summary>
    internal sealed class ReportSheetWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private const int RedFill = 0xCEC7FF, RedText = 0x06009C, AmberFill = 0x9CEBFF, AmberText = 0x005C9C, GreenFill = 0xCEEFC6, GreenText = 0x006100;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public ReportSheetWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public sealed class Report
        {
            public string SheetName, Title, Subtitle, DetailTitle;
            public List<object[]> Summary;
            public string[] SummaryFormats;
            public List<string> Headers;
            public List<object[]> Rows;
            public string[] Formats;
            public int StatusColumn = -1;
            public string[] Bad = new string[0], Warn = new string[0], Good = new string[0];
        }

        public OperationResult Write(Excel.Workbook wb, Report rep, string message)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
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
                    ws.Name = SheetNames.Unique(wb, rep.SheetName);
                    ReconWriter.Set(ws, 1, 1, rep.Title, com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    ReconWriter.Set(ws, 2, 1, rep.Subtitle + $"  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;
                    if (rep.Summary != null && rep.Summary.Count > 1)
                    {
                        ReconWriter.Heading(ws, row++, "Summary", com);
                        row = ReconWriter.Block(ws, row, rep.Summary, com, rep.SummaryFormats ?? new string[0]) + 1;
                    }
                    ReconWriter.Heading(ws, row++, rep.DetailTitle, com);
                    int top = row, cols = rep.Headers.Count, n = Math.Min(rep.Rows.Count, ExcelAddress.MaxRows - top), last = top + Math.Max(1, n);
                    var headers = ReconWriter.UniqueHeaders(rep.Headers);
                    var head = new object[1, cols];
                    for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
                    com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;
                    for (int c = 0; c < cols && rep.Formats != null && c < rep.Formats.Length; c++)
                        if (rep.Formats[c] != null) com.Track(ws.Range[ExcelAddress.Range(top + 1, c + 1, last, c + 1)]).NumberFormat = rep.Formats[c];
                    const int chunk = 50_000;
                    for (int start = 0; start < n; start += chunk)
                    {
                        int count = Math.Min(chunk, n - start);
                        var block = new object[count, cols];
                        for (int i = 0; i < count; i++) for (int c = 0; c < cols; c++) { var v = rep.Rows[start + i][c]; block[i, c] = v is string s ? ExcelText.ForValue2(s) : v; }
                        var range = ws.Range[ExcelAddress.Range(top + 1 + start, 1, top + start + count, cols)];
                        try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
                    }
                    if (n == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No rows";
                    try
                    {
                        var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                        try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
                    }
                    catch (COMException ex) { _log.Warn("Report table formatting failed.", ex); }
                    if (rep.StatusColumn >= 0 && n > 0)
                    {
                        string address = ExcelAddress.Range(top + 1, rep.StatusColumn + 1, last, rep.StatusColumn + 1);
                        foreach (var v in rep.Bad) Highlight(ws, address, v, RedFill, RedText, com);
                        foreach (var v in rep.Warn) Highlight(ws, address, v, AmberFill, AmberText, com);
                        foreach (var v in rep.Good) Highlight(ws, address, v, GreenFill, GreenText, com);
                    }
                    com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(last, top + 2000), cols)]).Columns).AutoFit();
                    for (int c = 1; c <= cols; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 45) column.ColumnWidth = 45; else if (w < 9) column.ColumnWidth = 9;
                    }
                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    var ok = OperationResult.Ok(message.Replace("{sheet}", ws.Name), ws.Name, "A1");
                    _log.Info(ok.Message);
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the report sheet failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the sheet: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        private void Highlight(Excel.Worksheet ws, string address, string value, int fill, int text, ComScope com)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                // Text that starts with the value ("Missing in ..." matches "Missing in Bank").
                var fc = (Excel.FormatCondition)conditions.Add(Excel.XlFormatConditionType.xlTextString, Type.Missing, Type.Missing, Type.Missing, value, Excel.XlContainsOperator.xlBeginsWith);
                com.Track(fc);
                com.Track(fc.Interior).Color = fill;
                com.Track(fc.Font).Color = text;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
        }

        // ---- The reports -------------------------------------------------------------------------------------

        public OperationResult WriteCompare(Excel.Workbook wb, CompareResult r)
        {
            var names = r.Sources.Select(s => s.Name).ToList();
            var headers = new List<string> { "Key" };
            headers.AddRange(names.Select(n => "In " + n));
            if (r.HasValues) { headers.AddRange(r.Sources.Select(s => $"{s.ValueColumn} ({s.Name})")); headers.Add("Largest difference"); }
            headers.AddRange(names.Select(n => "Row in " + n));
            headers.Add("Status");
            var rows = r.Lines.Select(l =>
            {
                var row = new List<object> { l.Key };
                row.AddRange(l.Present.Select(p => (object)(p ? "Yes" : "No")));
                if (r.HasValues) { row.AddRange(l.Values); row.Add(l.Spread); }
                row.AddRange(l.Rows.Select(x => x == 0 ? null : (object)x));
                row.Add(l.Status);
                return row.ToArray();
            }).ToList();
            var formats = new string[headers.Count];
            formats[0] = "@";
            if (r.HasValues) for (int i = 0; i <= names.Count; i++) formats[1 + names.Count + i] = "#,##0.00;[Red]-#,##0.00";
            var summary = new List<object[]> { new object[] { "Status", "Keys" } };
            summary.AddRange(r.Lines.GroupBy(l => l.Status).OrderBy(g => g.Key.StartsWith("In all", StringComparison.Ordinal) ? 1 : 0).Select(g => new object[] { g.Key, g.Count() }));
            summary.Add(new object[] { "Total", r.Lines.Count });
            var rep = new Report
            {
                SheetName = $"Compare {names.Count} sources", Title = $"Comparison of {string.Join(", ", names)}",
                Subtitle = "Matched on " + string.Join(", ", r.Sources.Select(s => $"{s.KeyColumn} ({s.Name})")) + (r.HasValues ? $"; values within {r.Tolerance:0.##}" : string.Empty),
                DetailTitle = "Keys (problems first; filter Status)", Summary = summary, SummaryFormats = new[] { null, "#,##0" },
                Headers = headers, Rows = rows, Formats = formats, StatusColumn = headers.Count - 1,
                Bad = new[] { "Missing in" }, Warn = new[] { "In all, values differ" }, Good = new[] { "In all, values agree", "In all" }
            };
            int problems = r.Lines.Count(l => l.Problem);
            var op = Write(wb, rep, $"Created \"{{sheet}}\": {r.Lines.Count:N0} key(s) across {names.Count} sources, {problems:N0} with a problem.");
            op.Warnings.AddRange(r.Warnings);
            return op;
        }

        public OperationResult WriteStock(Excel.Workbook wb, StockResult r)
        {
            var s = r.Spec;
            string M = "#,##0.00;[Red]-#,##0.00", Q = "#,##0.###;[Red]-#,##0.###";
            var headers = new List<string> { "Item", "Description", $"Book qty ({s.BookName})", $"Physical qty ({s.CountName})", "Difference (physical - book)", "Rate", "Difference value", "Status" };
            var rows = r.Lines.Select(l => new object[] { l.Item, l.Description, l.BookQty, l.CountQty, l.Difference, l.Rate, l.DifferenceValue, l.Status }).ToList();
            List<StockLine> Of(string status) => r.Lines.Where(l => l.Status == status).ToList();
            var summary = new List<object[]> { new object[] { "Status", "Items", "Quantity", "Value" } };
            foreach (var st in new[] { "Matched", "Shortage", "Excess", "Not counted", "Not in books", "Not counted (nil in books)" })
            {
                var g = Of(st);
                if (g.Count == 0) continue;
                summary.Add(new object[] { st, g.Count, g.Sum(l => l.Difference), g.All(l => !l.DifferenceValue.HasValue) ? null : (object)g.Sum(l => l.DifferenceValue ?? 0) });
            }
            summary.Add(new object[] { "Net difference", r.Lines.Count, r.Lines.Sum(l => l.Difference), r.Lines.All(l => !l.DifferenceValue.HasValue) ? null : (object)r.Lines.Sum(l => l.DifferenceValue ?? 0) });
            var rep = new Report
            {
                SheetName = "Stock check", Title = $"Stock check: {s.BookName} vs {s.CountName}",
                Subtitle = (string.IsNullOrWhiteSpace(s.BookQty) ? "Book stock = opening + inward - outward" : $"Book stock = {s.BookQty}") + $"; physical = {s.CountQty}; difference = physical - book" + (s.Tolerance > 0 ? $"; matched within {s.Tolerance:0.###}" : string.Empty),
                DetailTitle = "Items (shortages first; filter Status)", Summary = summary, SummaryFormats = new[] { null, "#,##0", Q, M },
                Headers = headers, Rows = rows, Formats = new[] { "@", null, Q, Q, Q, M, M, null }, StatusColumn = 7,
                Bad = new[] { "Shortage", "Not in books" }, Warn = new[] { "Excess", "Not counted" }, Good = new[] { "Matched" }
            };
            var shortage = Of("Shortage");
            var op = Write(wb, rep, $"Created \"{{sheet}}\": {r.Lines.Count:N0} item(s), {Of("Matched").Count:N0} matched, {shortage.Count:N0} short" + (shortage.Any(l => l.DifferenceValue.HasValue) ? $" ({shortage.Sum(l => l.DifferenceValue ?? 0).ToString("N2", CultureInfo.CurrentCulture)})" : string.Empty) + $", {Of("Excess").Count:N0} excess.");
            op.Warnings.AddRange(r.Warnings);
            return op;
        }
    }
}
