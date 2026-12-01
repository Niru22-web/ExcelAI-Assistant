using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// Data-changing operations: applying cleaning plans, combining sheets/files, table formatting and export.
    /// Every operation either works on a new sheet / file or, for cleaning, follows a plan the user confirmed,
    /// optionally after backing up the sheet. Formula cells are never overwritten.
    /// </summary>
    internal sealed class DataOperations
    {
        private const int Green = 0x417C10;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public DataOperations(Excel.Application app, ILogger log) { _app = app; _log = log; }

        // ---- Cleaning -------------------------------------------------------------------------------

        public OperationResult ApplyCleaning(Excel.Workbook wb, CleaningPlan plan)
        {
            var region = plan.Region;
            using var com = new ComScope();
            var ws = com.Track((Excel.Worksheet)wb.Worksheets[region.SheetName]);
            if (ws.ProtectContents) return OperationResult.Fail($"{ws.Name} is protected. Unprotect it (Review > Unprotect Sheet) before cleaning.");
            if (!plan.HasWork) return OperationResult.Ok("Nothing to change.");

            var result = OperationResult.Ok(string.Empty, ws.Name, region.Address);
            var calc = _app.Calculation;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    string backupName = null;
                    if (plan.BackupSheet)
                    {
                        if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a backup sheet cannot be added. Unprotect it or turn off the backup option.");
                        ws.Copy(After: ws);
                        var backup = com.Track((Excel.Worksheet)_app.ActiveSheet);
                        backupName = SheetNames.Unique(wb, TextUtil.Truncate(ws.Name, 24) + " backup");
                        backup.Name = backupName;
                        ws.Activate();
                    }

                    // 1. Cell changes, column by column, in contiguous runs; formula cells skipped.
                    int written = 0, skipped = 0;
                    foreach (var column in plan.Changes.GroupBy(c => c.Column))
                    {
                        int col = region.FirstColumn + column.Key;
                        var formulaRows = FormulaRows(ws, region.FirstDataRow, region.LastRow, col, com);
                        var changes = column.Where(c => !formulaRows.Contains(region.FirstDataRow + c.Row)).OrderBy(c => c.Row).ToList();
                        skipped += column.Count() - changes.Count;
                        for (int i = 0; i < changes.Count;)
                        {
                            int j = i;
                            while (j + 1 < changes.Count && changes[j + 1].Row == changes[j].Row + 1) j++;
                            var values = new object[j - i + 1, 1];
                            for (int k = i; k <= j; k++) values[k - i, 0] = changes[k].After == null ? null : ExcelText.ForValue2(changes[k].After);
                            int top = region.FirstDataRow + changes[i].Row, bottom = region.FirstDataRow + changes[j].Row;
                            var range = ws.Range[ExcelAddress.Range(top, col, bottom, col)];
                            try { range.Value2 = values; }
                            finally { Marshal.ReleaseComObject(range); }
                            written += j - i + 1;
                            i = j + 1;
                        }
                    }
                    foreach (int c in plan.DateFormatColumns)
                    {
                        int col = region.FirstColumn + c;
                        com.Track(ws.Range[ExcelAddress.Range(region.FirstDataRow, col, Math.Max(region.FirstDataRow, region.LastRow), col)]).NumberFormat = plan.DateFormat;
                    }

                    // 2. Blank rows: delete only the region's cells (shift up), bottom-up, in batches.
                    int deletedBlank = DeleteRows(ws, region, plan.BlankRows.Select(r => region.FirstDataRow + r), com);
                    int lastRow = region.LastRow - deletedBlank;

                    // 3. Duplicates with Excel's own Remove Duplicates on the remaining rows.
                    int removedDuplicates = 0;
                    if (plan.DuplicateRows.Count > 0)
                    {
                        var all = com.Track(ws.Range[ExcelAddress.Range(region.FirstRow, region.FirstColumn, lastRow, region.LastColumn)]);
                        int before = NonBlankRows(ws, region, lastRow, com);
                        object keys = plan.DuplicateKeyColumns.Select(k => (object)(k + 1)).ToArray();
                        all.RemoveDuplicates(keys, region.HasHeader ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo);
                        removedDuplicates = before - NonBlankRows(ws, region, lastRow, com);
                    }

                    var parts = new List<string>();
                    if (written > 0) parts.Add($"{written:N0} cell(s) updated");
                    if (plan.DateFormatColumns.Count > 0) parts.Add($"date format {plan.DateFormat} applied to {plan.DateFormatColumns.Count} column(s)");
                    if (deletedBlank > 0) parts.Add($"{deletedBlank:N0} blank row(s) removed");
                    if (plan.DuplicateRows.Count > 0) parts.Add($"{removedDuplicates:N0} duplicate row(s) removed");
                    result.Message = "Cleaning complete: " + string.Join(", ", parts) + "." + (backupName != null ? $" The original is saved on the sheet \"{backupName}\"." : string.Empty);
                    if (skipped > 0) result.Warnings.Add($"{skipped:N0} cell(s) contain formulas and were left unchanged.");
                    if (removedDuplicates != plan.DuplicateRows.Count && plan.DuplicateRows.Count > 0)
                        result.Warnings.Add($"Excel removed {removedDuplicates:N0} duplicate row(s); the preview expected {plan.DuplicateRows.Count:N0} (Excel compares displayed values).");
                    _log.Info($"Cleaning applied to {region}: {result.Message}");
                    return result;
                }
                finally
                {
                    try { _app.Calculation = calc; } catch { }
                }
            }
        }

        private static HashSet<int> FormulaRows(Excel.Worksheet ws, int firstRow, int lastRow, int col, ComScope com)
        {
            var rows = new HashSet<int>();
            if (lastRow < firstRow) return rows;
            try
            {
                var cells = com.Track(com.Track(ws.Range[ExcelAddress.Range(firstRow, col, lastRow, col)]).SpecialCells(Excel.XlCellType.xlCellTypeFormulas));
                foreach (Excel.Range area in cells.Areas)
                {
                    for (int r = area.Row; r < area.Row + area.Rows.Count; r++) rows.Add(r);
                    Marshal.ReleaseComObject(area);
                }
            }
            catch (COMException) { /* "No cells were found" */ }
            return rows;
        }

        /// <summary>Deletes whole region-width rows (not entire sheet rows), bottom-up in multi-area batches.</summary>
        private static int DeleteRows(Excel.Worksheet ws, DataRegion region, IEnumerable<int> sheetRows, ComScope com)
        {
            var rows = sheetRows.Distinct().OrderByDescending(r => r).ToList();
            var batch = new StringBuilder();
            void Flush()
            {
                if (batch.Length == 0) return;
                com.Track(ws.Range[batch.ToString()]).Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                batch.Clear();
            }
            // Merge consecutive rows into one area (rows are descending).
            for (int i = 0; i < rows.Count;)
            {
                int j = i;
                while (j + 1 < rows.Count && rows[j + 1] == rows[j] - 1) j++;
                string area = ExcelAddress.Range(rows[j], region.FirstColumn, rows[i], region.LastColumn, absolute: false);
                if (batch.Length + area.Length + 1 > 240) Flush();
                if (batch.Length > 0) batch.Append(',');
                batch.Append(area);
                i = j + 1;
            }
            Flush();
            return rows.Count;
        }

        private static int NonBlankRows(Excel.Worksheet ws, DataRegion region, int lastRow, ComScope com)
        {
            if (lastRow < region.FirstDataRow) return 0;
            object v = com.Track(ws.Range[ExcelAddress.Range(region.FirstDataRow, region.FirstColumn, lastRow, region.LastColumn)]).Value2;
            if (!(v is object[,] a)) return v == null ? 0 : 1;
            int count = 0;
            for (int r = a.GetLowerBound(0); r <= a.GetUpperBound(0); r++)
                for (int c = a.GetLowerBound(1); c <= a.GetUpperBound(1); c++)
                    if (a[r, c] != null && !(a[r, c] is string s && s.Length == 0)) { count++; break; }
            return count;
        }

        public OperationResult SelectBlankCells(Excel.Workbook wb, DataRegion region)
        {
            using var com = new ComScope();
            var ws = com.Track((Excel.Worksheet)wb.Worksheets[region.SheetName]);
            ws.Activate();
            try
            {
                var blanks = com.Track(com.Track(ws.Range[ExcelAddress.Range(region.FirstDataRow, region.FirstColumn, Math.Max(region.FirstDataRow, region.LastRow), region.LastColumn)])
                    .SpecialCells(Excel.XlCellType.xlCellTypeBlanks));
                blanks.Select();
                long count = blanks.CountLarge is double d ? (long)d : Convert.ToInt64(blanks.CountLarge, CultureInfo.InvariantCulture);
                return OperationResult.Ok($"Selected {count:N0} blank cell(s). Type a value and press Ctrl+Enter to fill them all, or press Delete to leave them.");
            }
            catch (COMException) { return OperationResult.Ok("There are no blank cells in the data."); }
        }

        // ---- Reading tables -------------------------------------------------------------------------

        public IReadOnlyList<string> WorksheetNames(Excel.Workbook wb)
        {
            var list = new List<string>();
            foreach (var s in wb.Worksheets)
            {
                try { list.Add(((Excel.Worksheet)s).Name); } finally { Marshal.ReleaseComObject(s); }
            }
            return list;
        }

        public SourceTable ReadSheetTable(Excel.Worksheet ws, string name, bool allowNoRows = false)
        {
            using var com = new ComScope();
            var used = com.Track(ws.UsedRange);
            object raw = used.Value2;
            if (!(raw is object[,] a)) throw new UserFacingException($"\"{ws.Name}\" has no table to read (it needs a header row and at least one data row).");
            int r0 = a.GetLowerBound(0), r1 = a.GetUpperBound(0), c0 = a.GetLowerBound(1), c1 = a.GetUpperBound(1);
            bool Empty(object v) => v == null || v is string s && s.Trim().Length == 0;

            // Header = first row (within the first 20) with at least two values; skips title rows.
            int header = -1;
            for (int r = r0; r <= Math.Min(r1, r0 + 19) && header < 0; r++)
                if (Enumerable.Range(c0, c1 - c0 + 1).Count(c => !Empty(a[r, c])) >= 2) header = r;
            if (header < 0 || header == r1 && !allowNoRows) throw new UserFacingException($"\"{ws.Name}\" has no recognisable header row followed by data.");
            int last = r1;
            while (last > header && Enumerable.Range(c0, c1 - c0 + 1).All(c => Empty(a[last, c]))) last--;
            var cols = Enumerable.Range(c0, c1 - c0 + 1).Where(c => Enumerable.Range(header, last - header + 1).Any(r => !Empty(a[r, c]))).ToList();

            var table = new SourceTable
            {
                Name = name,
                Headers = cols.Select(c => Convert.ToString(a[header, c], CultureInfo.CurrentCulture)?.Trim() ?? string.Empty).ToArray(),
                Rows = new object[last - header, cols.Count],
                NumberFormats = new string[cols.Count],
                FirstDataRow = (int)used.Row + (header - r0) + 1,
                SheetColumns = cols.Select(c => (int)used.Column + (c - c0)).ToArray()
            };
            for (int r = header + 1; r <= last; r++)
                for (int k = 0; k < cols.Count; k++) table.Rows[r - header - 1, k] = a[r, cols[k]];
            if (last > header)
                for (int k = 0; k < cols.Count; k++)
                {
                    var cell = (Excel.Range)used.Cells[header - r0 + 2, cols[k] - c0 + 1];
                    try { table.NumberFormats[k] = cell.NumberFormat as string; } finally { Marshal.ReleaseComObject(cell); }
                }
            return table;
        }

        public SourceTable ReadFileTable(string path)
        {
            if (!File.Exists(path)) throw new UserFacingException($"The file {path} was not found.");
            Excel.Workbook wb = null;
            bool screen = _app.ScreenUpdating, events = _app.EnableEvents, alerts = _app.DisplayAlerts;
            var security = _app.AutomationSecurity;
            try
            {
                _app.ScreenUpdating = false;
                _app.EnableEvents = false;
                _app.DisplayAlerts = false;
                _app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable; // never run macros in consolidated files
                wb = _app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false, Notify: false);
                var ws = (Excel.Worksheet)wb.Worksheets[1];
                try { return ReadSheetTable(ws, Path.GetFileName(path)); }
                finally { Marshal.ReleaseComObject(ws); }
            }
            catch (COMException ex)
            {
                _log.Warn("Could not read " + path, ex);
                throw new UserFacingException($"{Path.GetFileName(path)} could not be opened: {ex.Message}");
            }
            finally
            {
                if (wb != null) { try { wb.Close(false); } catch { } Marshal.ReleaseComObject(wb); }
                _app.AutomationSecurity = security;
                _app.DisplayAlerts = alerts;
                _app.EnableEvents = events;
                _app.ScreenUpdating = screen;
            }
        }

        // ---- Writing combined data ------------------------------------------------------------------

        public OperationResult WriteCombined(Excel.Workbook wb, CombinedTable table, string title)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            using var com = new ComScope();
            Excel.Worksheet ws = null;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    var sheets = com.Track(wb.Worksheets);
                    ws = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                    ws.Name = SheetNames.Unique(wb, title);
                    int cols = table.Headers.Length;
                    var header = new object[1, cols];
                    for (int c = 0; c < cols; c++) header[0, c] = ExcelText.ForValue2(table.Headers[c]);
                    var hr = com.Track(ws.Range[ExcelAddress.Range(1, 1, 1, cols)]);
                    hr.Value2 = header;
                    var hf = com.Track(hr.Font); hf.Bold = true; hf.Color = 0xFFFFFF;
                    com.Track(hr.Interior).Color = Green;

                    for (int c = 0; c < cols; c++)
                        if (!string.IsNullOrEmpty(table.NumberFormats[c]))
                            com.Track(ws.Range[ExcelAddress.Range(2, c + 1, Math.Max(2, table.RowCount + 1), c + 1)]).NumberFormat = table.NumberFormats[c];

                    const int chunk = 50_000;
                    for (int start = 0; start < table.RowCount; start += chunk)
                    {
                        int count = Math.Min(chunk, table.RowCount - start);
                        var block = new object[count, cols];
                        for (int r = 0; r < count; r++)
                            for (int c = 0; c < cols; c++)
                            {
                                var v = table.Rows[start + r, c];
                                block[r, c] = v is int ? null : v is string s ? ExcelText.ForValue2(s) : v; // error values are not copied
                            }
                        var range = ws.Range[ExcelAddress.Range(start + 2, 1, start + count + 1, cols)];
                        try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
                    }
                    com.Track(com.Track(ws.Range[ExcelAddress.Range(1, 1, Math.Min(table.RowCount + 1, 2000), cols)]).Columns).AutoFit();
                    ws.Activate();
                    FreezeHeader(ws, 2, com);
                    var result = OperationResult.Ok($"Combined {table.RowCount:N0} row(s) into the new sheet \"{ws.Name}\". Values were copied; formulas in the sources were not.", ws.Name, "A1");
                    result.Warnings.AddRange(table.Warnings);
                    return result;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing combined data failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the combined data: " + ex.Message);
                    throw;
                }
            }
        }

        private void FreezeHeader(Excel.Worksheet ws, int firstDataRow, ComScope com)
        {
            var window = _app.ActiveWindow;
            if (window == null) return;
            try
            {
                window.FreezePanes = false;
                window.ScrollRow = 1;
                window.SplitColumn = 0;
                window.SplitRow = firstDataRow - 1;
                window.FreezePanes = true;
            }
            catch (COMException) { }
        }

        // ---- Formatting template ----------------------------------------------------------------------

        public OperationResult FormatAsTable(Excel.Workbook wb, DataRegion region, IReadOnlyDictionary<int, string> formats)
        {
            if (!region.HasHeader) return OperationResult.Fail("The data needs a header row to become an Excel Table.");
            using var com = new ComScope();
            var ws = com.Track((Excel.Worksheet)wb.Worksheets[region.SheetName]);
            if (ws.ProtectContents) return OperationResult.Fail($"{ws.Name} is protected. Unprotect it first.");
            using (new ExcelStateScope(_app))
            {
                Excel.ListObject table;
                var range = com.Track(ws.Range[region.Address]);
                if (!string.IsNullOrEmpty(region.TableName)) table = com.Track(ws.ListObjects[region.TableName]);
                else
                {
                    object mergeState = range.MergeCells;
                    if (mergeState is bool merged && merged || mergeState is DBNull)
                        return OperationResult.Fail("The range contains merged cells. Unmerge them (Home > Merge & Center) before formatting it as a table.");
                    table = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, range, Type.Missing, Excel.XlYesNoGuess.xlYes));
                    table.Name = UniqueTableName(wb, ws.Name);
                }
                try { table.TableStyle = "TableStyleMedium7"; } catch (COMException) { }
                table.ShowTableStyleRowStripes = true;
                foreach (var kv in formats)
                {
                    int col = region.FirstColumn + kv.Key;
                    com.Track(ws.Range[ExcelAddress.Range(region.FirstDataRow, col, Math.Max(region.FirstDataRow, region.LastRow), col)]).NumberFormat = kv.Value;
                }
                com.Track(com.Track(ws.Range[ExcelAddress.Range(region.FirstRow, region.FirstColumn, Math.Min(region.LastRow, region.FirstRow + 2000), region.LastColumn)]).Columns).AutoFit();
                ws.Activate();
                if (region.FirstRow == 1) FreezeHeader(ws, 2, com);
                return OperationResult.Ok($"Formatted {region} as the Excel Table \"{table.Name}\" with {formats.Count} column format(s). Filters, banding and structured references are now available.", ws.Name, region.Address);
            }
        }

        private static string UniqueTableName(Excel.Workbook wb, string sheet)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                foreach (Excel.ListObject lo in ws.ListObjects) { names.Add(lo.Name); Marshal.ReleaseComObject(lo); }
                Marshal.ReleaseComObject(ws);
            }
            string baseName = "tbl" + new string(sheet.Where(char.IsLetterOrDigit).Take(30).ToArray());
            if (baseName.Length == 3) baseName = "tblData";
            if (!names.Contains(baseName)) return baseName;
            for (int i = 2; ; i++) if (!names.Contains(baseName + i)) return baseName + i;
        }

        /// <summary>Replaces formula cells with their results, writing text safely so "00123" stays text.</summary>
        private static void FormulasToValues(Excel.Worksheet ws, ComScope com)
        {
            Excel.Range formulas;
            try { formulas = com.Track(com.Track(ws.UsedRange).SpecialCells(Excel.XlCellType.xlCellTypeFormulas)); }
            catch (COMException) { return; } // no formulas
            foreach (Excel.Range area in formulas.Areas)
            {
                try
                {
                    object v = area.Value2;
                    if (v is object[,] a)
                    {
                        for (int r = a.GetLowerBound(0); r <= a.GetUpperBound(0); r++)
                            for (int c = a.GetLowerBound(1); c <= a.GetUpperBound(1); c++)
                                a[r, c] = a[r, c] is int ? null : ExcelText.ForValue2(a[r, c]);
                        area.Value2 = a;
                    }
                    else area.Value2 = v is int ? null : ExcelText.ForValue2(v);
                }
                finally { Marshal.ReleaseComObject(area); }
            }
        }

        // ---- Export ---------------------------------------------------------------------------------------

        public OperationResult Export(ExportFormat format, string path)
        {
            if (!(_app.ActiveSheet is Excel.Worksheet ws)) return OperationResult.Fail("Select a worksheet to export.");
            using var com = new ComScope();
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                switch (format)
                {
                    case ExportFormat.Pdf:
                    {
                        try
                        {
                            _app.PrintCommunication = false;
                            var setup = com.Track(ws.PageSetup);
                            setup.Orientation = Excel.XlPageOrientation.xlLandscape;
                            setup.Zoom = false;
                            setup.FitToPagesWide = 1;
                            setup.FitToPagesTall = false;
                        }
                        catch (COMException) { }
                        finally { try { _app.PrintCommunication = true; } catch { } }
                        ws.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, path, Excel.XlFixedFormatQuality.xlQualityStandard, true, false, Type.Missing, Type.Missing, false);
                        return OperationResult.Ok($"Exported \"{ws.Name}\" to {path}.");
                    }
                    case ExportFormat.Workbook:
                    case ExportFormat.Csv:
                    {
                        var source = (Excel.Workbook)ws.Parent;
                        ws.Copy(); // into a new workbook, which becomes active
                        var copy = com.Track(_app.ActiveWorkbook);
                        try
                        {
                            if (ReferenceEquals(copy, source) || copy.FullName == source.FullName) return OperationResult.Fail("Could not copy the sheet to a new workbook.");
                            var copied = com.Track((Excel.Worksheet)copy.Worksheets[1]);
                            // Formulas become values so the exported file does not link back to this workbook.
                            FormulasToValues(copied, com);
                            var fileFormat = format == ExportFormat.Workbook ? Excel.XlFileFormat.xlOpenXMLWorkbook : (Excel.XlFileFormat)62; // xlCSVUTF8
                            try { copy.SaveAs(path, fileFormat); }
                            catch (COMException) when (format == ExportFormat.Csv) { copy.SaveAs(path, Excel.XlFileFormat.xlCSV); }
                        }
                        finally { copy.Close(false); }
                        return OperationResult.Ok($"Exported \"{ws.Name}\" to {path}{(format == ExportFormat.Workbook ? " (formulas saved as values)" : string.Empty)}.");
                    }
                    default:
                        return OperationResult.Fail("Unsupported export format.");
                }
            }
        }
    }
}
