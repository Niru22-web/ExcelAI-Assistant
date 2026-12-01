using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ExcelAI.Cleaning;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    internal static class SheetLookup
    {
        public static Excel.Worksheet Find(Excel.Workbook wb, string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;
            foreach (var s in wb.Worksheets)
            {
                var ws = (Excel.Worksheet)s;
                if (string.Equals(ws.Name, name.Trim(), StringComparison.OrdinalIgnoreCase)) return ws;
                Marshal.ReleaseComObject(ws);
            }
            return null;
        }

        public static object Cell(object v) => v is int ? null : v is string s ? ExcelText.ForValue2(s) : v; // error values are not copied

        public static int LastUsedRow(Excel.Worksheet ws)
        {
            var used = ws.UsedRange;
            try { return used.Row + used.Rows.Count - 1; }
            finally { Marshal.ReleaseComObject(used); }
        }
    }

    // =====================================================================================================
    // Rule-based records: appends the new matched records to the target (Reco) sheet and logs them.
    // =====================================================================================================
    internal sealed class RuleRecoWriter
    {
        public const string LogSheet = "ExcelAI Reco Log";
        private const int Green = 0x417C10;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public RuleRecoWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public RecoTargetState ReadTarget(Excel.Workbook wb, string targetSheet)
        {
            var state = new RecoTargetState();
            var ws = SheetLookup.Find(wb, targetSheet);
            if (ws != null)
            {
                try
                {
                    state.Exists = true;
                    if (SheetLookup.LastUsedRow(ws) > 1 || HasValue(ws))
                    {
                        try { state.Table = new DataOperations(_app, _log).ReadSheetTable(ws, ws.Name, allowNoRows: true); }
                        catch (UserFacingException)
                        {
                            throw new UserFacingException($"The sheet \"{ws.Name}\" has content but no table with a header row, so records cannot be added to it. Choose another target sheet name.");
                        }
                    }
                }
                finally { Marshal.ReleaseComObject(ws); }
            }
            var log = SheetLookup.Find(wb, LogSheet);
            if (log != null)
            {
                try
                {
                    var used = log.UsedRange;
                    try
                    {
                        if (used.Value2 is object[,] a)
                            for (int r = a.GetLowerBound(0) + 1; r <= a.GetUpperBound(0); r++)
                                if (string.Equals(Convert.ToString(a[r, a.GetLowerBound(1)], CultureInfo.InvariantCulture), targetSheet.Trim(), StringComparison.OrdinalIgnoreCase)
                                    && a.GetUpperBound(1) > a.GetLowerBound(1) && a[r, a.GetLowerBound(1) + 1] is string fp)
                                    state.Logged.Add(fp);
                    }
                    finally { Marshal.ReleaseComObject(used); }
                }
                finally { Marshal.ReleaseComObject(log); }
            }
            return state;
        }

        private static bool HasValue(Excel.Worksheet ws)
        {
            var used = ws.UsedRange;
            try { var v = used.Value2; return v is object[,] || v != null && !(v is string s && s.Length == 0); }
            finally { Marshal.ReleaseComObject(used); }
        }

        public OperationResult Write(Excel.Workbook wb, RuleRecoResult result)
        {
            var spec = result.Spec;
            int newCount = result.OutputRows.Count;
            string summary = Summary(result);
            if (newCount == 0)
                return OperationResult.Ok($"No new records for {spec.TargetSheet}. {summary}", spec.TargetSheet.Trim(), null);

            using var com = new ComScope();
            var target = SheetLookup.Find(wb, spec.TargetSheet);
            bool created = target == null;
            if (created && wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so the target sheet cannot be added.");
            if (target != null) com.Track(target);
            if (target != null && target.ProtectContents) return OperationResult.Fail($"The sheet \"{target.Name}\" is protected. Unprotect it and run the rules again.");
            var calc = _app.Calculation;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    var existing = result.Target.Table;
                    if (created)
                    {
                        var sheets = com.Track(wb.Worksheets);
                        target = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                        target.Name = TextUtil.SafeSheetName(spec.TargetSheet);
                        existing = null;
                    }

                    // Column of every output header on the sheet.
                    var headers = result.OutputHeaders;
                    int headerRow = existing?.HeaderRow ?? 1;
                    var cols = new int[headers.Count];
                    int known = existing?.Headers.Length ?? 0;
                    int nextCol = known == 0 ? 1 : existing.SheetColumns.Max() + 1;
                    for (int i = 0; i < headers.Count; i++) cols[i] = i < known ? existing.SheetColumns[i] : nextCol++;
                    int minCol = cols.Min(), maxCol = cols.Max();

                    // Headers of new columns.
                    Excel.Range firstHeader = known > 0 ? com.Track((Excel.Range)target.Cells[headerRow, cols[0]]) : null;
                    for (int i = known; i < headers.Count; i++)
                    {
                        var cell = com.Track((Excel.Range)target.Cells[headerRow, cols[i]]);
                        cell.Value2 = ExcelText.ForValue2(headers[i]);
                        var font = com.Track(cell.Font);
                        if (firstHeader != null)
                        {
                            var ff = com.Track(firstHeader.Font);
                            font.Bold = ff.Bold; font.Color = ff.Color;
                            var fi = com.Track(firstHeader.Interior);
                            if (!(fi.ColorIndex is int ci && ci == (int)Excel.XlColorIndex.xlColorIndexNone)) com.Track(cell.Interior).Color = fi.Color;
                        }
                        else { font.Bold = true; font.Color = 0xFFFFFF; com.Track(cell.Interior).Color = Green; }
                    }

                    int lastExisting = created ? headerRow : Math.Max(SheetLookup.LastUsedRow(target), headerRow);
                    int first = lastExisting + 1, last = lastExisting + newCount;
                    if (last > ExcelAddress.MaxRows) return OperationResult.Fail($"{target.Name} has no room for {newCount:N0} more rows.");

                    // New rows take the look of the last existing record (borders, fills, validation); new columns get the source formats.
                    if (existing != null && existing.RowCount > 0)
                    {
                        var model = com.Track(target.Range[ExcelAddress.Range(lastExisting, minCol, lastExisting, maxCol)]);
                        model.Copy(com.Track(target.Range[ExcelAddress.Range(first, minCol, last, maxCol)]));
                    }
                    for (int i = 0; i < headers.Count; i++)
                        if ((i >= known || existing == null || existing.RowCount == 0) && !string.IsNullOrEmpty(result.OutputFormats[i]) && result.OutputFormats[i] != "General")
                            com.Track(target.Range[ExcelAddress.Range(first, cols[i], last, cols[i])]).NumberFormat = result.OutputFormats[i];

                    const int chunk = 50_000;
                    int width = maxCol - minCol + 1;
                    for (int start = 0; start < newCount; start += chunk)
                    {
                        int count = Math.Min(chunk, newCount - start);
                        var block = new object[count, width];
                        for (int r = 0; r < count; r++)
                        {
                            var src = result.OutputRows[start + r];
                            for (int i = 0; i < headers.Count; i++) block[r, cols[i] - minCol] = SheetLookup.Cell(src[i]);
                        }
                        var range = target.Range[ExcelAddress.Range(first + start, minCol, first + start + count - 1, maxCol)];
                        try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
                    }

                    ExtendTableOrFilter(target, headerRow, minCol, last, maxCol, created, com);
                    if (created)
                    {
                        var all = com.Track(target.Range[ExcelAddress.Range(headerRow, minCol, Math.Min(last, headerRow + 2000), maxCol)]);
                        com.Track(all.Columns).AutoFit();
                        for (int c = minCol; c <= maxCol; c++)
                        {
                            var column = com.Track((Excel.Range)target.Columns[c]);
                            if (column.ColumnWidth is double w && w > 60) column.ColumnWidth = 60;
                        }
                    }
                    AppendLog(wb, result, com);

                    _app.Calculation = calc;
                    target.Activate();
                    var done = com.Track(target.Range[ExcelAddress.Range(first, minCol, last, maxCol)]);
                    done.Select();
                    var ok = OperationResult.Ok($"Added {newCount:N0} new record(s) to {target.Name} (rows {first:N0}-{last:N0}). {summary}", target.Name, done.Address[false, false]);
                    ok.Warnings.AddRange(result.Warnings);
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing rule-based records failed.", ex);
                    if (created && target != null) { try { target.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the records: " + ex.Message);
                    throw;
                }
                finally
                {
                    try { _app.Calculation = calc; } catch { }
                }
            }
        }

        public static string Summary(RuleRecoResult r)
        {
            var parts = new List<string> { $"{r.Matches.Count:N0} of {r.Scanned:N0} record(s) in {r.Source.Name} match the rules" };
            int already = r.Count(RuleRecoState.AlreadyInTarget), removed = r.Count(RuleRecoState.RemovedBefore), dup = r.Count(RuleRecoState.DuplicateInSource);
            if (already > 0) parts.Add($"{already:N0} already in {r.Spec.TargetSheet}");
            if (removed > 0) parts.Add($"{removed:N0} removed there earlier");
            if (dup > 0) parts.Add($"{dup:N0} repeated");
            return string.Join("; ", parts) + ".";
        }

        private static void ExtendTableOrFilter(Excel.Worksheet ws, int headerRow, int minCol, int lastRow, int maxCol, bool created, ComScope com)
        {
            var headerCell = com.Track((Excel.Range)ws.Cells[headerRow, minCol]);
            Excel.ListObject table = null;
            try { table = headerCell.ListObject; } catch (COMException) { }
            if (table != null)
            {
                com.Track(table);
                var range = com.Track(table.Range);
                int tableLastCol = range.Column + range.Columns.Count - 1;
                int tableLastRow = range.Row + range.Rows.Count - 1;
                if (tableLastRow < lastRow || tableLastCol < maxCol)
                {
                    try { table.Resize(com.Track(ws.Range[ExcelAddress.Range(range.Row, range.Column, Math.Max(lastRow, tableLastRow), Math.Max(maxCol, tableLastCol))])); }
                    catch (COMException) { }
                }
                return;
            }
            var full = com.Track(ws.Range[ExcelAddress.Range(headerRow, minCol, lastRow, maxCol)]);
            if (created) { full.AutoFilter(1); return; }
            if (ws.AutoFilterMode && !ws.FilterMode)
            {
                ws.AutoFilterMode = false;
                full.AutoFilter(1);
            }
        }

        private void AppendLog(Excel.Workbook wb, RuleRecoResult result, ComScope com)
        {
            var log = SheetLookup.Find(wb, LogSheet);
            if (log == null)
            {
                var sheets = com.Track(wb.Worksheets);
                log = (Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count]));
                log.Name = LogSheet;
                var h = com.Track(log.Range["A1:E1"]);
                h.Value2 = new object[,] { { "Target sheet", "Record fingerprint", "Added on", "Rule", "Source row" } };
                com.Track(h.Font).Bold = true;
                log.Visible = Excel.XlSheetVisibility.xlSheetHidden;
            }
            com.Track(log);
            int row = Math.Max(SheetLookup.LastUsedRow(log), 1) + 1;
            var news = result.NewRecords.ToList();
            var block = new object[news.Count, 5];
            double now = DateTime.Now.ToOADate();
            for (int i = 0; i < news.Count; i++)
            {
                block[i, 0] = ExcelText.ForValue2(result.Spec.TargetSheet.Trim());
                block[i, 1] = news[i].Fingerprint;
                block[i, 2] = now;
                block[i, 3] = ExcelText.ForValue2(result.Spec.Rules[news[i].RuleIndex].Label);
                block[i, 4] = ExcelText.ForValue2($"{result.Source.Name} row {news[i].SheetRow}");
            }
            if (news.Count > 0)
            {
                var range = com.Track(log.Range[ExcelAddress.Range(row, 1, row + news.Count - 1, 5)]);
                range.Value2 = block;
                com.Track(log.Range[ExcelAddress.Range(row, 3, row + news.Count - 1, 3)]).NumberFormat = "dd-mmm-yyyy hh:mm";
            }
        }
    }

    // =====================================================================================================
    // Column split: copies each group of rows, with the header, formats, widths and safe formulas, to a new
    // sheet of this workbook or to a new workbook file.
    // =====================================================================================================
    internal sealed class SplitWriter : ISplitWriter
    {
        private readonly Excel.Application _app;
        private readonly ILogger _log;
        private readonly Excel.Workbook _wb;
        private readonly Excel.Worksheet _source;
        private readonly SplitPlan _plan;
        private readonly int _headerRow, _minCol, _maxCol, _width;
        private readonly object[,] _values;          // 1-based, data rows x span columns
        private readonly Dictionary<int, object[,]> _formulas = new Dictionary<int, object[,]>(); // span column -> R1C1 formulas
        private readonly double[] _widths;
        private readonly string _tableStyle;
        private readonly bool _hadFilter;
        private readonly ExcelStateScope _state;
        private readonly Excel.XlCalculation _calc;
        private int _formulaValues, _errors;

        public SplitWriter(Excel.Application app, ILogger log, Excel.Workbook wb, SplitPlan plan)
        {
            _app = app; _log = log; _wb = wb; _plan = plan;
            var table = plan.Source;
            _source = SheetLookup.Find(wb, table.Name) ?? throw new UserFacingException($"The sheet \"{table.Name}\" was not found.");
            if (table.SheetColumns == null) throw new UserFacingException("The source columns could not be located on the sheet.");
            _headerRow = table.HeaderRow;
            _minCol = table.SheetColumns.Min();
            _maxCol = table.SheetColumns.Max();
            _width = _maxCol - _minCol + 1;
            int firstData = table.FirstDataRow, lastData = table.FirstDataRow + table.RowCount - 1;

            using var com = new ComScope();
            var data = com.Track(_source.Range[ExcelAddress.Range(firstData, _minCol, lastData, _maxCol)]);
            _values = data.Value2 is object[,] v ? v : new object[,] { { data.Value2 } };
            _values = Rebase(_values);
            _widths = new double[_width];
            for (int c = 0; c < _width; c++)
            {
                var column = com.Track(com.Track(data.Columns)[c + 1] as Excel.Range);
                var hasFormula = column.HasFormula;
                if (!(hasFormula is bool b && !b))
                {
                    var f = column.FormulaR1C1;
                    _formulas[c] = f is object[,] arr ? Rebase(arr) : new object[,] { { f } };
                }
                var sheetColumn = com.Track((Excel.Range)_source.Columns[_minCol + c]);
                _widths[c] = sheetColumn.ColumnWidth is double w ? w : 8.43;
            }
            var headerCell = com.Track((Excel.Range)_source.Cells[_headerRow, _minCol]);
            try
            {
                var lo = headerCell.ListObject;
                if (lo != null) { com.Track(lo); _tableStyle = (lo.TableStyle as Excel.TableStyle)?.Name ?? Convert.ToString(lo.TableStyle, CultureInfo.InvariantCulture); if (string.IsNullOrEmpty(_tableStyle)) _tableStyle = "TableStyleMedium2"; }
            }
            catch (COMException) { }
            _hadFilter = _tableStyle == null && _source.AutoFilterMode;
            _calc = _app.Calculation;
            _state = new ExcelStateScope(_app, suppressAlerts: true);
            try { _app.Calculation = Excel.XlCalculation.xlCalculationManual; } catch (COMException) { }
        }

        public List<string> Warnings { get; } = new List<string>();

        private static object[,] Rebase(object[,] a)
        {
            if (a.GetLowerBound(0) == 1 && a.GetLowerBound(1) == 1) return a;
            int rows = a.GetLength(0), cols = a.GetLength(1);
            var b = (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
            for (int r = 0; r < rows; r++) for (int c = 0; c < cols; c++) b[r + 1, c + 1] = a[a.GetLowerBound(0) + r, a.GetLowerBound(1) + c];
            return b;
        }

        public string Write(SplitGroup group, string filePath)
        {
            bool toFile = _plan.Spec.Target == SplitTarget.Files;
            using var com = new ComScope();
            Excel.Workbook book = null;
            Excel.Worksheet ws = null;
            try
            {
                if (toFile)
                {
                    book = _app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                    ws = com.Track((Excel.Worksheet)book.Worksheets[1]);
                    ws.Name = group.SheetName;
                }
                else
                {
                    if (_wb.ProtectStructure) throw new UserFacingException("The workbook structure is protected, so sheets cannot be added.");
                    var old = SheetLookup.Find(_wb, group.SheetName);
                    if (old != null) { old.Delete(); Marshal.ReleaseComObject(old); } // the user confirmed replacing it
                    var sheets = com.Track(_wb.Worksheets);
                    ws = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                    ws.Name = group.SheetName;
                }
                Fill(ws, group, toFile, com);
                if (toFile)
                {
                    if (File.Exists(filePath)) File.Delete(filePath); // the user confirmed replacing existing files
                    // Save with the user's calculation mode (a file saved in manual mode would switch Excel to manual when opened).
                    try { _app.Calculation = _calc; } catch (COMException) { }
                    ws.Calculate();
                    book.SaveAs(filePath, Excel.XlFileFormat.xlOpenXMLWorkbook, AddToMru: false);
                    try { _app.Calculation = Excel.XlCalculation.xlCalculationManual; } catch (COMException) { }
                    return filePath;
                }
                return ws.Name;
            }
            catch (Exception ex)
            {
                _log.Error($"Split: writing {group.Value} failed.", ex);
                if (!toFile && ws != null) { try { ws.Delete(); } catch { } }
                if (ex is COMException) throw new UserFacingException($"Excel could not write \"{group.Value}\": {ex.Message}", ex);
                throw;
            }
            finally
            {
                if (book != null) { try { book.Close(false); } catch { } Marshal.ReleaseComObject(book); }
            }
        }

        private void Fill(Excel.Worksheet ws, SplitGroup group, bool toFile, ComScope com)
        {
            var table = _plan.Source;
            int n = group.Rows.Count;
            // Header (values and formats) and column widths.
            var srcHeader = com.Track(_source.Range[ExcelAddress.Range(_headerRow, _minCol, _headerRow, _maxCol)]);
            srcHeader.Copy(com.Track(ws.Range[ExcelAddress.Range(1, 1, 1, _width)]));
            for (int c = 0; c < _width; c++) com.Track((Excel.Range)ws.Columns[c + 1]).ColumnWidth = _widths[c];
            var srcHeaderRow = com.Track((Excel.Range)_source.Rows[_headerRow]);
            com.Track((Excel.Range)ws.Rows[1]).RowHeight = srcHeaderRow.RowHeight;

            // Formats: every row takes the look of the group's first source row (number formats, borders, fills, validation).
            int modelRow = table.FirstDataRow + group.Rows[0];
            var model = com.Track(_source.Range[ExcelAddress.Range(modelRow, _minCol, modelRow, _maxCol)]);
            var dest = com.Track(ws.Range[ExcelAddress.Range(2, 1, n + 1, _width)]);
            model.Copy(dest);
            // Number formats per column from the source column's first data row, so mixed formats stay right.
            const int chunk = 50_000;
            for (int start = 0; start < n; start += chunk)
            {
                int count = Math.Min(chunk, n - start);
                var block = new object[count, _width];
                for (int r = 0; r < count; r++)
                {
                    int src = group.Rows[start + r] + 1;
                    for (int c = 0; c < _width; c++)
                    {
                        var v = _values[src, c + 1];
                        if (v is int) _errors++;
                        block[r, c] = SheetLookup.Cell(v);
                    }
                }
                foreach (var kv in _formulas)
                    for (int r = 0; r < count; r++)
                    {
                        int src = group.Rows[start + r] + 1;
                        if (kv.Value[src, 1] is string f && f.StartsWith("=", StringComparison.Ordinal))
                        {
                            if (SafeFormula(f, toFile)) block[r, kv.Key] = f;
                            else _formulaValues++;
                        }
                    }
                var range = ws.Range[ExcelAddress.Range(2 + start, 1, 1 + start + count, _width)];
                try
                {
                    if (_formulas.Count > 0) range.FormulaR1C1 = block; else range.Value2 = block;
                }
                finally { Marshal.ReleaseComObject(range); }
            }

            var all = com.Track(ws.Range[ExcelAddress.Range(1, 1, n + 1, _width)]);
            if (_tableStyle != null)
            {
                try
                {
                    var lo = com.Track(com.Track(ws.ListObjects).Add(Excel.XlListObjectSourceType.xlSrcRange, all, Type.Missing, Excel.XlYesNoGuess.xlYes));
                    lo.TableStyle = _tableStyle;
                }
                catch (COMException ex) { _log.Warn("Split: table style not applied.", ex); }
            }
            else if (_hadFilter) all.AutoFilter(1);

            ws.Activate();
            var window = _app.ActiveWindow;
            if (window != null)
            {
                try { window.FreezePanes = false; window.SplitColumn = 0; window.SplitRow = 1; window.FreezePanes = true; } catch (COMException) { }
            }
        }

        private static readonly Regex OtherRow = new Regex(@"(?<![A-Za-z_\.])R(\d+|\[-?[1-9]\d*\])", RegexOptions.Compiled);
        private static readonly Regex RelativeRef = new Regex(@"[RC]\[-?\d+\]", RegexOptions.Compiled);

        /// <summary>
        /// A formula is kept when it only refers to cells of its own row (e.g. =RC[-2]*RC[-1]); formulas that refer to other
        /// rows, tables or (for files) other sheets would point at the wrong cells after the split, so their values are copied.
        /// </summary>
        public static bool SafeFormula(string r1c1, bool toFile)
        {
            if (OtherRow.IsMatch(r1c1)) return false;
            if (RelativeRef.Replace(r1c1, string.Empty).IndexOf('[') >= 0) return false; // structured or external references
            if (toFile && r1c1.IndexOf('!') >= 0) return false;
            return true;
        }

        public void Dispose()
        {
            if (_formulaValues > 0) Warnings.Add($"{_formulaValues:N0} formula cell(s) referring to other rows, tables or sheets were copied as values.");
            if (_errors > 0) Warnings.Add($"{_errors:N0} error value(s) (#N/A, #DIV/0!...) were left blank.");
            try { _app.Calculation = _calc; } catch { }
            try { _source.Activate(); } catch { }
            _state.Dispose();
            Marshal.ReleaseComObject(_source);
        }
    }

    // =====================================================================================================
    // Auto formatting: column widths, row heights and borders for the selection or the whole sheet.
    // =====================================================================================================
    internal sealed class FormatOperations
    {
        private const int BorderGray = 0xBFBFBF;
        private const int HeaderLine = 0x595959;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public FormatOperations(Excel.Application app, ILogger log) { _app = app; _log = log; }

        /// <summary>The blocks the options would format (whole columns/rows are limited to the used range).</summary>
        public List<Excel.Range> Targets(FormatScope scope, ComScope com)
        {
            var ws = _app.ActiveSheet as Excel.Worksheet ?? throw new UserFacingException("Select a worksheet first.");
            com.Track(ws);
            var used = com.Track(ws.UsedRange);
            var list = new List<Excel.Range>();
            if (scope == FormatScope.Sheet)
            {
                if (IsBlank(used)) throw new UserFacingException($"{ws.Name} is empty.");
                list.Add(used);
                return list;
            }
            var selection = _app.Selection as Excel.Range ?? throw new UserFacingException("Select the cells to format.");
            com.Track(selection);
            var areas = com.Track(selection.Areas);
            for (int i = 1; i <= areas.Count; i++)
            {
                var area = com.Track(areas[i]);
                Excel.Range block;
                if (CountCells(area) == 1) block = com.Track(area.CurrentRegion);
                else block = com.Track(_app.Intersect(area, used));
                if (block == null || IsBlank(block)) continue;
                list.Add(block);
            }
            if (list.Count == 0) throw new UserFacingException("The selection has no data. Select a filled range, or choose Entire sheet.");
            return list;
        }

        private static long CountCells(Excel.Range r) => r.CountLarge is double d ? (long)d : Convert.ToInt64(r.CountLarge, CultureInfo.InvariantCulture);
        private bool IsBlank(Excel.Range r) => CountCells(r) == 1 ? r.Value2 == null : Convert.ToDouble(_app.WorksheetFunction.CountA(r), CultureInfo.InvariantCulture) == 0;

        public string Describe(FormatScope scope)
        {
            using var com = new ComScope();
            var targets = Targets(scope, com);
            var ws = com.Track((Excel.Worksheet)targets[0].Worksheet);
            return $"{ws.Name}!" + string.Join(", ", targets.Select(t => $"{t.Address[false, false]} ({t.Rows.Count:N0} rows x {t.Columns.Count:N0} columns)"));
        }

        public OperationResult Apply(AutoFormatOptions o)
        {
            if (!o.ColumnWidth && !o.RowHeight && !o.Borders) return OperationResult.Fail("Switch on at least one formatting option.");
            using var com = new ComScope();
            var targets = Targets(o.Scope, com);
            var ws = com.Track((Excel.Worksheet)targets[0].Worksheet);
            if (ws.ProtectContents) return OperationResult.Fail($"{ws.Name} is protected. Unprotect it to change its formatting.");
            var done = new List<string>();
            int capped = 0;
            using (new ExcelStateScope(_app))
            {
                foreach (var t in targets)
                {
                    if (o.Borders) ApplyBorders(t, o.BorderStyle, com);
                    if (o.ColumnWidth)
                    {
                        var columns = com.Track(t.Columns);
                        columns.AutoFit();
                        double max = Math.Max(5, Math.Min(255, o.MaxColumnWidth));
                        int n = columns.Count;
                        for (int c = 1; c <= n; c++)
                        {
                            var col = com.Track((Excel.Range)columns[c]);
                            var entire = com.Track(col.EntireColumn);
                            if (entire.ColumnWidth is double w && w > max)
                            {
                                entire.ColumnWidth = max;
                                if (o.WrapCappedColumns) col.WrapText = true;
                                capped++;
                            }
                        }
                    }
                    if (o.RowHeight) com.Track(t.Rows).AutoFit();
                }
            }
            if (o.Borders) done.Add(BorderText(o.BorderStyle));
            if (o.ColumnWidth) done.Add($"column widths fitted (max {o.MaxColumnWidth:0})");
            if (o.RowHeight) done.Add("row heights fitted");
            var address = string.Join(", ", targets.Select(t => t.Address[false, false]));
            var result = OperationResult.Ok($"Formatted {ws.Name}!{address}: {string.Join(", ", done)}.", ws.Name, targets[0].Address[false, false]);
            if (capped > 0) result.Warnings.Add($"{capped} column(s) were wider than {o.MaxColumnWidth:0} and were capped" + (o.WrapCappedColumns ? "; their text wraps onto more lines." : "."));
            return result;
        }

        private static string BorderText(BorderOption b) => b switch
        {
            BorderOption.Outside => "outside border",
            BorderOption.Inside => "inside borders",
            BorderOption.Header => "header borders",
            _ => "all borders"
        };

        internal static void ApplyBorders(Excel.Range r, BorderOption style, ComScope com)
        {
            var borders = com.Track(r.Borders);
            void Line(Excel.Range target, Excel.XlBordersIndex index, Excel.XlBorderWeight weight, int color)
            {
                var b = com.Track(com.Track(target.Borders)[index]);
                b.LineStyle = Excel.XlLineStyle.xlContinuous;
                b.Weight = weight;
                b.Color = color;
            }
            var edges = new[] { Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBordersIndex.xlEdgeTop, Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBordersIndex.xlEdgeRight };
            var inside = new[] { Excel.XlBordersIndex.xlInsideVertical, Excel.XlBordersIndex.xlInsideHorizontal };
            bool multiRow = r.Rows.Count > 1, multiCol = r.Columns.Count > 1;
            switch (style)
            {
                case BorderOption.Outside:
                    foreach (var e in edges) Line(r, e, Excel.XlBorderWeight.xlThin, HeaderLine);
                    break;
                case BorderOption.Inside:
                    if (multiCol) Line(r, Excel.XlBordersIndex.xlInsideVertical, Excel.XlBorderWeight.xlThin, BorderGray);
                    if (multiRow) Line(r, Excel.XlBordersIndex.xlInsideHorizontal, Excel.XlBorderWeight.xlThin, BorderGray);
                    break;
                case BorderOption.Header:
                    var header = com.Track(com.Track(r.Rows)[1] as Excel.Range);
                    foreach (var e in edges) Line(header, e, Excel.XlBorderWeight.xlThin, HeaderLine);
                    if (multiCol) Line(header, Excel.XlBordersIndex.xlInsideVertical, Excel.XlBorderWeight.xlThin, BorderGray);
                    Line(header, Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium, HeaderLine);
                    break;
                default:
                    foreach (var e in edges) Line(r, e, Excel.XlBorderWeight.xlThin, BorderGray);
                    foreach (var i in inside)
                        if (i == Excel.XlBordersIndex.xlInsideVertical ? multiCol : multiRow) Line(r, i, Excel.XlBorderWeight.xlThin, BorderGray);
                    if (multiRow) Line(com.Track(com.Track(r.Rows)[1] as Excel.Range), Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlThin, HeaderLine);
                    break;
            }
        }
    }
}
