using System;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Reports;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// Writes a laid-out report to a new worksheet: one COM call per block for the content, then
    /// formatting. Calculation is suspended while writing and the user's settings are restored.
    /// If anything fails the new sheet is deleted, so source data and other sheets are never changed.
    /// </summary>
    internal sealed class ReportWriter
    {
        private const int Green = 0x417C10;       // #107C41 as BGR
        private const int LightGreen = 0xECF3E7;  // #E7F3EC
        private const int Grey = 0x736859;
        private const int Border = 0xE8E4E1;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public ReportWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Write(Excel.Workbook wb, ReportDocument doc, bool live)
        {
            if (wb.ProtectStructure)
                return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added. Unprotect it under Review > Protect Workbook.");

            var layout = ReportLayoutEngine.Layout(doc, live);
            Excel.Worksheet sheet = null;
            using var com = new ComScope();
            var calc = _app.Calculation;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    var sheets = com.Track(wb.Worksheets);
                    var last = com.Track((Excel.Worksheet)sheets[sheets.Count]);
                    sheet = com.Track((Excel.Worksheet)sheets.Add(After: last));
                    sheet.Name = SheetNames.Unique(wb, doc.Title);

                    foreach (var block in layout.Blocks)
                    {
                        var range = com.Track(sheet.Range[block.Address]);
                        range.Formula = block.Content;
                        foreach (var kv in block.Formats.Where(f => f.Value != CellFormat.Text))
                        {
                            var colRange = com.Track((Excel.Range)com.Track(range.Columns).Item[kv.Key + 1]);
                            colRange.NumberFormat = ReportLayout.NumberFormat(kv.Value);
                        }
                        Style(range, block, com);
                    }

                    // Positive/negative colouring for variance and growth columns.
                    foreach (var block in layout.Blocks.Where(b => b.SignColumns.Count > 0))
                    {
                        var range = com.Track(sheet.Range[block.Address]);
                        foreach (int c in block.SignColumns)
                        {
                            var col = com.Track((Excel.Range)com.Track(range.Columns).Item[c + 1]);
                            var conds = com.Track(col.FormatConditions);
                            var neg = com.Track((Excel.FormatCondition)conds.Add(Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlLess, "=0"));
                            com.Track(neg.Font).Color = 0x1823B4; // #B42318
                            var pos = com.Track((Excel.FormatCondition)conds.Add(Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlGreater, "=0"));
                            com.Track(pos.Font).Color = Green;
                        }
                    }

                    // Fit widths to table and KPI cells only, so long titles and notes do not stretch column A.
                    foreach (var block in layout.Blocks.Where(b => b.Kind == BlockKind.TableHeader || b.Kind == BlockKind.TableBody ||
                                                                   b.Kind == BlockKind.TableTotal || b.Kind == BlockKind.KpiValues))
                        com.Track(com.Track(sheet.Range[block.Address]).Columns).AutoFit();
                    for (int c = 1; c <= layout.LastColumn; c++)
                    {
                        var column = com.Track((Excel.Range)com.Track(sheet.Columns).Item[c]);
                        double w = (double)column.ColumnWidth;
                        if (w > 45) column.ColumnWidth = 45;
                        else if (w < 11) column.ColumnWidth = 11;
                    }
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }
                }
                catch (Exception ex)
                {
                    _log.Error("Report creation failed: " + doc.Title, ex);
                    try { _app.Calculation = calc; } catch { }
                    if (sheet != null) { try { sheet.Delete(); } catch (Exception dx) { _log.Warn("Could not remove the partial report sheet.", dx); } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not create the report: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }

            if (live) com.Track(sheet.UsedRange).Calculate();
            sheet.Activate();
            com.Track(sheet.Range["A1"]).Select();
            string how = live ? $"{doc.FormulaCount:N0} live formulas" : "values only";
            _log.Info($"Report '{doc.Title}' created on {sheet.Name} ({how}).");
            return OperationResult.Ok($"Created \"{doc.Title}\" on the new sheet \"{sheet.Name}\" ({how}).", sheet.Name, "A1");
        }

        private static void Style(Excel.Range range, LayoutBlock block, ComScope com)
        {
            var font = com.Track(range.Font);
            switch (block.Kind)
            {
                case BlockKind.Title:
                    font.Size = 16; font.Bold = true; font.Color = Green;
                    break;
                case BlockKind.Subtitle:
                case BlockKind.Note:
                    font.Size = 9; font.Color = Grey;
                    break;
                case BlockKind.TableNote:
                    font.Size = 9; font.Italic = true; font.Color = Grey;
                    break;
                case BlockKind.KpiLabels:
                    font.Size = 9; font.Bold = true; font.Color = Grey;
                    break;
                case BlockKind.KpiValues:
                    font.Size = 14; font.Bold = true;
                    range.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                    break;
                case BlockKind.TableTitle:
                    font.Size = 12; font.Bold = true; font.Color = Green;
                    break;
                case BlockKind.TableHeader:
                    font.Bold = true; font.Color = 0xFFFFFF;
                    com.Track(range.Interior).Color = Green;
                    range.WrapText = true;
                    range.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                    break;
                case BlockKind.TableBody:
                {
                    var bottom = com.Track(com.Track(range.Borders)[Excel.XlBordersIndex.xlInsideHorizontal]);
                    bottom.LineStyle = Excel.XlLineStyle.xlContinuous; bottom.Color = Border;
                    var edge = com.Track(com.Track(range.Borders)[Excel.XlBordersIndex.xlEdgeBottom]);
                    edge.LineStyle = Excel.XlLineStyle.xlContinuous; edge.Color = Border;
                    break;
                }
                case BlockKind.TableTotal:
                {
                    font.Bold = true;
                    com.Track(range.Interior).Color = LightGreen;
                    var top = com.Track(com.Track(range.Borders)[Excel.XlBordersIndex.xlEdgeTop]);
                    top.LineStyle = Excel.XlLineStyle.xlContinuous; top.Color = Green;
                    break;
                }
            }
        }
    }

    internal static class SheetNames
    {
        public static string Unique(Excel.Workbook wb, string wanted)
        {
            var existing = new System.Collections.Generic.HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var s in wb.Sheets)
            {
                try
                {
                    if (s is Excel.Worksheet w) existing.Add(w.Name);
                    else if (s is Excel.Chart c) existing.Add(c.Name);
                }
                finally { Marshal.ReleaseComObject(s); }
            }
            string baseName = Core.Utilities.TextUtil.SafeSheetName(wanted);
            if (!existing.Contains(baseName)) return baseName;
            for (int i = 2; i < 1000; i++)
            {
                string suffix = $" ({i})";
                string candidate = (baseName.Length + suffix.Length > 31 ? baseName.Substring(0, 31 - suffix.Length) : baseName) + suffix;
                if (!existing.Contains(candidate)) return candidate;
            }
            return "Report " + Guid.NewGuid().ToString("N").Substring(0, 8);
        }
    }
}
