using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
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
    /// Applies the standard format to sheets: font, header style, number formats by column type (amounts, counts,
    /// dates; identifiers and text unchanged), borders, column widths, frozen header, filter buttons and gridlines.
    /// Cell values are never changed. Files in a folder are formatted as copies unless overwriting was confirmed.
    /// </summary>
    internal sealed class StandardFormatter
    {
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public StandardFormatter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        /// <summary>Formats sheets of the active workbook (by name); the active sheet is restored afterwards.</summary>
        public List<SheetFormatLine> FormatSheets(IList<string> names, StandardFormat f)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            var lines = new List<SheetFormatLine>();
            using var com = new ComScope();
            var active = _app.ActiveSheet as Excel.Worksheet;
            if (active != null) com.Track(active);
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                foreach (var name in names)
                {
                    var ws = SheetLookup.Find(wb, name);
                    if (ws == null) { lines.Add(new SheetFormatLine { Workbook = wb.Name, Sheet = name, Note = "not found" }); continue; }
                    com.Track(ws);
                    lines.Add(FormatSheet(wb, ws, f, com));
                }
                try { active?.Activate(); } catch (COMException) { }
            }
            return lines;
        }

        /// <summary>Opens a workbook file, formats all its sheets and saves it (to <paramref name="output"/>, or over the original when null).</summary>
        public List<SheetFormatLine> FormatFile(string path, string output, StandardFormat f)
        {
            var lines = new List<SheetFormatLine>();
            using var com = new ComScope();
            Excel.Workbook wb = null;
            var previous = _app.ActiveWorkbook;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    var books = com.Track(_app.Workbooks);
                    wb = books.Open(path, UpdateLinks: 0, ReadOnly: output != null, AddToMru: false);
                    if (wb.ReadOnly && output == null) throw new UserFacingException("the file is read-only or open elsewhere");
                    foreach (Excel.Worksheet ws in wb.Worksheets)
                    {
                        com.Track(ws);
                        if (ws.Visible != Excel.XlSheetVisibility.xlSheetVisible) continue;
                        var line = FormatSheet(wb, ws, f, com);
                        line.Workbook = Path.GetFileName(path);
                        lines.Add(line);
                    }
                    if (output != null)
                    {
                        Directory.CreateDirectory(Path.GetDirectoryName(output));
                        if (File.Exists(output)) File.Delete(output);
                        wb.SaveCopyAs(output);
                    }
                    else wb.Save();
                }
                catch (Exception ex) when (ex is COMException || ex is UserFacingException || ex is IOException || ex is UnauthorizedAccessException)
                {
                    _log.Warn("Formatting " + path + " failed.", ex);
                    lines.Clear();
                    lines.Add(new SheetFormatLine { Workbook = Path.GetFileName(path), Sheet = "-", Note = "not formatted: " + ex.Message });
                }
                finally
                {
                    if (wb != null) { try { wb.Close(false); } catch (COMException) { } Marshal.ReleaseComObject(wb); }
                    try { previous?.Activate(); } catch (COMException) { }
                }
            }
            return lines;
        }

        private SheetFormatLine FormatSheet(Excel.Workbook wb, Excel.Worksheet ws, StandardFormat f, ComScope com)
        {
            var line = new SheetFormatLine { Workbook = wb.Name, Sheet = ws.Name };
            try
            {
                if (ws.ProtectContents) { line.Note = "protected, skipped"; return line; }
                var used = com.Track(ws.UsedRange);
                if (!(used.Value2 is object[,] values)) { line.Note = "empty or a single cell, skipped"; return line; }
                int header = SheetStandardizer.HeaderRow(values);
                if (header < 0) { line.Note = "no header row found, skipped"; return line; }
                int r0 = values.GetLowerBound(0), r1 = values.GetUpperBound(0), c0 = values.GetLowerBound(1), c1 = values.GetUpperBound(1);
                bool Blank(object v) => v == null || v is string s && s.Trim().Length == 0;
                int last = r1;
                while (last > header && Enumerable.Range(c0, c1 - c0 + 1).All(c => Blank(values[last, c]))) last--;
                var cols = Enumerable.Range(c0, c1 - c0 + 1).Where(c => Enumerable.Range(header, last - header + 1).Any(r => !Blank(values[r, c]))).ToList();
                if (cols.Count == 0) { line.Note = "no data, skipped"; return line; }
                int top = used.Row + (header - r0), bottom = used.Row + (last - r0);
                int left = used.Column + (cols.First() - c0), right = used.Column + (cols.Last() - c0);
                var region = com.Track(ws.Range[ExcelAddress.Range(top, left, bottom, right)]);
                line.Range = region.Address[false, false];
                Excel.ListObject table = null;
                try { table = com.Track((Excel.Range)ws.Cells[top, left]).ListObject; if (table != null) com.Track(table); } catch (COMException) { }

                // Font for everything on the sheet that is used (titles included).
                if (!string.IsNullOrWhiteSpace(f.FontName) || f.FontSize > 0)
                {
                    var font = com.Track(used.Font);
                    if (!string.IsNullOrWhiteSpace(f.FontName)) font.Name = f.FontName;
                    if (f.FontSize > 0) font.Size = f.FontSize;
                }

                // Header.
                var head = com.Track(ws.Range[ExcelAddress.Range(top, left, top, right)]);
                if (f.HeaderStyle)
                {
                    var hf = com.Track(head.Font);
                    hf.Bold = true;
                    if (table == null)
                    {
                        if (f.HeaderFill >= 0) com.Track(head.Interior).Color = f.HeaderFill;
                        hf.Color = f.HeaderFill >= 0 ? f.HeaderFontColor : 0;
                    }
                    head.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                    if (f.WrapHeader) head.WrapText = true;
                }

                // Number formats by column type (data rows only; values are not touched).
                if (f.NumberFormats && bottom > top)
                    foreach (int c in cols)
                    {
                        var sample = new List<object>();
                        for (int r = header + 1; r <= last && sample.Count < 500; r++) sample.Add(values[r, c]);
                        int col = used.Column + (c - c0);
                        string current = null;
                        try { current = com.Track((Excel.Range)ws.Cells[top + 1, col]).NumberFormat as string; } catch (COMException) { }
                        var kind = SheetStandardizer.Classify(Convert.ToString(values[header, c], CultureInfo.CurrentCulture), sample, current);
                        var format = SheetStandardizer.FormatFor(kind, f);
                        if (format == null) continue;
                        try { com.Track(ws.Range[ExcelAddress.Range(top + 1, col, bottom, col)]).NumberFormat = format; } catch (COMException) { continue; }
                        if (kind == ColumnKind.Date) line.Dates++; else line.Amounts++;
                    }

                if (f.Borders) FormatOperations.ApplyBorders(region, f.BorderStyle, com);

                if (f.AutoWidth)
                {
                    var fit = com.Track(ws.Range[ExcelAddress.Range(top, left, Math.Min(bottom, top + 2000), right)]);
                    com.Track(fit.Columns).AutoFit();
                    double max = Math.Max(5, Math.Min(255, f.MaxWidth));
                    for (int c = left; c <= right; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        if (column.ColumnWidth is double w && w > max)
                        {
                            column.ColumnWidth = max;
                            com.Track(ws.Range[ExcelAddress.Range(top, c, bottom, c)]).WrapText = true;
                        }
                    }
                    if (f.HeaderStyle && f.WrapHeader) com.Track(head.EntireRow).AutoFit();
                }

                if (f.AutoFilter && table == null && !ws.AutoFilterMode && bottom > top)
                {
                    try { region.AutoFilter(1, Type.Missing, Excel.XlAutoFilterOperator.xlAnd, Type.Missing, true); } catch (COMException ex) { _log.Warn("AutoFilter failed on " + ws.Name, ex); }
                }

                if (f.FreezeHeader || f.HideGridlines)
                {
                    try
                    {
                        ((Excel._Worksheet)ws).Activate();
                        var window = _app.ActiveWindow;
                        if (window != null)
                        {
                            if (f.FreezeHeader && top <= 30)
                            {
                                window.FreezePanes = false;
                                window.ScrollRow = 1;
                                window.SplitColumn = 0;
                                window.SplitRow = top;
                                window.FreezePanes = true;
                            }
                            if (f.HideGridlines) window.DisplayGridlines = false;
                        }
                    }
                    catch (COMException ex) { _log.Warn("Freeze panes / gridlines failed on " + ws.Name, ex); }
                }
                line.Ok = true;
                line.Note = table != null ? "Excel Table: its own header style kept" : null;
            }
            catch (COMException ex)
            {
                _log.Warn("Formatting " + ws.Name + " failed.", ex);
                line.Note = "failed: " + ex.Message;
            }
            return line;
        }
    }
}
