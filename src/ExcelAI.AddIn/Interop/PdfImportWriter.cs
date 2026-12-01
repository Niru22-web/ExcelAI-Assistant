using System;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>Writes a table read from a PDF to a new sheet: dates as dates, amounts as numbers, the page of each row, as an Excel Table.</summary>
    internal sealed class PdfImportWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public PdfImportWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Write(Excel.Workbook wb, PdfTable t)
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
                    ws.Name = SheetNames.Unique(wb, $"{TextUtil.Truncate(t.FileName, 24)} PDF");
                    ReconWriter.Set(ws, 1, 1, $"Imported from {t.FileName}.pdf ({t.PageCount} page(s)) on {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var f = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); f.Size = 9; f.Color = Muted;
                    int top = 3, cols = t.Headers.Count + 1, n = t.Rows.Count, last = top + Math.Max(1, n);
                    var headers = ReconWriter.UniqueHeaders(t.Headers.Concat(new[] { "Page" }).ToList());
                    var data = new object[n + 1, cols];
                    for (int c = 0; c < cols; c++) data[0, c] = ExcelText.ForValue2(headers[c]);
                    for (int r = 0; r < n; r++)
                    {
                        for (int c = 0; c < t.Headers.Count; c++) data[r + 1, c] = t.Rows[r][c] is string s ? ExcelText.ForValue2(s) : t.Rows[r][c];
                        data[r + 1, cols - 1] = t.RowPages[r];
                    }
                    for (int c = 0; c < t.Headers.Count; c++)
                    {
                        var col = com.Track(ws.Range[ExcelAddress.Range(top + 1, c + 1, last, c + 1)]);
                        col.NumberFormat = c == t.DateColumn ? "dd-mmm-yyyy" : t.NumberColumns.Contains(c) ? "#,##0.00" : "@";
                    }
                    com.Track(ws.Range[ExcelAddress.Range(top, 1, top + n, cols)]).Value2 = data;
                    if (n == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No rows found";
                    try
                    {
                        var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                        try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
                    }
                    catch (COMException ex) { _log.Warn("PDF table formatting failed.", ex); }
                    com.Track(com.Track(ws.Range[ExcelAddress.Range(top, 1, Math.Min(last, top + 2000), cols)]).Columns).AutoFit();
                    for (int c = 1; c <= cols; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 60) column.ColumnWidth = 60; else if (w < 8) column.ColumnWidth = 8;
                    }
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    var ok = OperationResult.Ok($"Imported {n:N0} row(s) and {t.Headers.Count} column(s) from {t.FileName}.pdf to the new sheet \"{ws.Name}\".", ws.Name, "A1");
                    ok.Warnings.AddRange(t.Warnings);
                    _log.Info(ok.Message);
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the PDF table failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the PDF table: " + ex.Message + " No changes were kept.");
                    throw;
                }
            }
        }
    }
}
