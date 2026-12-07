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
    /// Writes a forecast to a new sheet: summary, the methods compared with their accuracy, history and forecast with
    /// the low-high range and a line chart, and (for a forecast per group) a summary per group plus a filterable
    /// table of every group's forecast. The source sheet is only read.
    /// </summary>
    internal sealed class ForecastWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private const string Money = "#,##0.00;[Red]-#,##0.00", Pct = "0.0%";

        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public ForecastWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Write(Excel.Workbook wb, ForecastResult r)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var spec = r.Spec;
            var main = r.Main;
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
                    ws.Name = SheetNames.Unique(wb, "Forecast " + spec.ValueColumn);
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }

                    string per = ForecastResult.Plural(r.Period, 1), pers = ForecastResult.Plural(r.Period, spec.Horizon);
                    string L(DateTime d) => ForecastResult.Label(d, r.Period);
                    ReconWriter.Set(ws, 1, 1, $"Forecast of {spec.ValueColumn}: next {spec.Horizon} {pers}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    ReconWriter.Set(ws, 2, 1, $"{spec.SourceName}: {spec.ValueColumn} {(spec.Sum ? "added up" : "averaged")} per {per} by {spec.DateColumn}"
                        + (spec.GroupColumn != null ? $", per {spec.GroupColumn}" : string.Empty)
                        + $"  |  Low - high: about {spec.Confidence:P0} of outcomes are expected inside the range  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;

                    // ---- Summary ----
                    int n = main.Actual.Count, last = Math.Min(spec.Horizon, n);
                    double recent = main.Actual.Skip(n - last).Sum(), coming = main.ForecastTotal;
                    ReconWriter.Heading(ws, row++, "Summary", com);
                    var summary = new List<object[]>
                    {
                        new object[] { "Figure", "Value" },
                        new object[] { "Method used", main.ModelName + " - " + main.ModelDetail },
                        new object[] { "Accuracy on held-back history", main.Best != null && !double.IsNaN(main.Best.Wape) ? (object)main.Best.Accuracy : "-" },
                        new object[] { "History", $"{L(main.Periods[0])} to {L(main.Periods[n - 1])} ({n} {ForecastResult.Plural(r.Period, n)}, {r.RowsUsed:N0} rows)" },
                        new object[] { $"{(spec.Sum ? "Total" : "Average")} of the last {last} {ForecastResult.Plural(r.Period, last)}", spec.Sum ? recent : recent / last },
                        new object[] { $"{(spec.Sum ? "Forecast total" : "Forecast average")}, next {spec.Horizon} {pers}", spec.Sum ? coming : coming / spec.Horizon }
                    };
                    if (spec.Sum && recent != 0 && last == spec.Horizon) summary.Add(new object[] { "Change", (coming - recent) / Math.Abs(recent) });
                    int sumTop = row;
                    row = ReconWriter.Block(ws, row, summary, com, new string[] { null, null });
                    com.Track(ws.Range[ExcelAddress.Range(sumTop + 5, 2, sumTop + 6, 2)]).NumberFormat = Money;
                    com.Track((Excel.Range)ws.Cells[sumTop + 3, 2]).NumberFormat = Pct;
                    if (summary.Count > 7) com.Track((Excel.Range)ws.Cells[sumTop + 7, 2]).NumberFormat = "+0.0%;[Red]-0.0%";
                    com.Track(ws.Range[ExcelAddress.Range(sumTop + 1, 2, row - 1, 2)]).HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                    row++;

                    // ---- Methods compared ----
                    ReconWriter.Heading(ws, row++, "Methods compared (the most accurate on the held-back last periods is used)", com);
                    var methods = new List<object[]> { new object[] { "Method", "Accuracy", "Average error", "Result" } };
                    foreach (var s in main.Scores.OrderBy(x => x.Skipped != null).ThenBy(x => double.IsNaN(x.Mae) ? double.MaxValue : x.Mae))
                        methods.Add(new object[] { s.Name, s.Skipped != null || double.IsNaN(s.Wape) ? null : (object)s.Accuracy, s.Skipped != null || double.IsNaN(s.Mae) ? null : (object)s.Mae, s.Chosen ? "Used" : s.Skipped != null ? "Not tried: " + s.Skipped : string.Empty });
                    row = ReconWriter.Block(ws, row, methods, com, new[] { null, Pct, Money, null });
                    row++;

                    // ---- History and forecast (+ chart) ----
                    ReconWriter.Heading(ws, row++, $"{main.Name}: history and forecast", com);
                    int tableTop = row;
                    var table = new List<object[]> { new object[] { ForecastResult.Plural(r.Period, 1).ToUpperInvariant()[0] + ForecastResult.Plural(r.Period, 1).Substring(1), "Actual", "Forecast", "Low", "High" } };
                    for (int i = 0; i < n; i++)
                        table.Add(new object[] { L(main.Periods[i]), main.Actual[i], i == n - 1 ? (object)main.Actual[i] : null, null, null });
                    for (int k = 0; k < main.Forecast.Count; k++)
                        table.Add(new object[] { L(main.FuturePeriods[k]), null, main.Forecast[k], main.Low[k], main.High[k] });
                    row = ReconWriter.Block(ws, row, table, com, new[] { null, Money, Money, Money, Money });
                    var future = com.Track(ws.Range[ExcelAddress.Range(tableTop + 1 + n, 1, row - 1, 5)]);
                    com.Track(future.Interior).Color = 0xEAF6EE;
                    AddChart(ws, tableTop, row - 1, 7, $"{main.Name}: actual and forecast", com);
                    row++;

                    // ---- Per group ----
                    var groups = r.Series.Where(s => !s.IsTotal).ToList();
                    if (groups.Count > 0)
                    {
                        ReconWriter.Heading(ws, row++, $"Forecast per {spec.GroupColumn}", com);
                        var gsum = new List<object[]> { new object[] { spec.GroupColumn, "Method", "Accuracy", $"Last {last} {ForecastResult.Plural(r.Period, last)}", $"Next {spec.Horizon} {pers}", "Change" } };
                        foreach (var g in groups)
                        {
                            if (g.Error != null) { gsum.Add(new object[] { g.Name, "Not forecast: too little history", null, g.Actual.Sum(), null, null }); continue; }
                            int gn = g.Actual.Count, gl = Math.Min(last, gn);
                            double gr = g.Actual.Skip(gn - gl).Sum(), gc = g.ForecastTotal;
                            if (!spec.Sum) { gr /= gl; gc /= spec.Horizon; }
                            gsum.Add(new object[] { g.Name, g.ModelName, g.Best != null && !double.IsNaN(g.Best.Wape) ? (object)g.Best.Accuracy : null, gr, gc, gr == 0 ? null : (object)((gc - gr) / Math.Abs(gr)) });
                        }
                        row = ReconWriter.Block(ws, row, gsum, com, new[] { null, null, Pct, Money, Money, "+0.0%;[Red]-0.0%" });
                        row++;

                        ReconWriter.Heading(ws, row++, $"Every {spec.GroupColumn}'s forecast (filter the table)", com);
                        var detail = new List<object[]>();
                        foreach (var g in groups.Where(x => x.Error == null))
                            for (int k = 0; k < g.Forecast.Count; k++)
                                detail.Add(new object[] { g.Name, L(g.FuturePeriods[k]), g.Forecast[k], g.Low[k], g.High[k] });
                        WriteTable(ws, row, new[] { spec.GroupColumn, Capital(per), "Forecast", "Low", "High" }, detail, com);
                        row += detail.Count + 2;
                    }

                    com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(row, 3000), 6)]).Columns).AutoFit();
                    for (int c = 1; c <= 6; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 45) column.ColumnWidth = 45; else if (w < 11) column.ColumnWidth = 11;
                    }
                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    string status = $"{main.ModelName}; next {spec.Horizon} {pers}: {(spec.Sum ? "total" : "average")} {(spec.Sum ? coming : coming / spec.Horizon).ToString("N2", CultureInfo.CurrentCulture)}"
                                    + (groups.Count > 0 ? $", {groups.Count(g => g.Error == null)} {spec.GroupColumn} value(s) forecast one by one." : ".");
                    var ok = OperationResult.Ok($"Created \"{ws.Name}\": {status}", ws.Name, "A1");
                    ok.Warnings.AddRange(r.Warnings);
                    _log.Info($"Forecast written to {ws.Name}: {status}");
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the forecast failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the forecast: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        private static string Capital(string s) => string.IsNullOrEmpty(s) ? s : char.ToUpperInvariant(s[0]) + s.Substring(1);

        /// <summary>A line chart of actual, forecast, low and high (low and high dashed).</summary>
        private void AddChart(Excel.Worksheet ws, int top, int bottom, int col, string title, ComScope com)
        {
            try
            {
                var range = com.Track(ws.Range[ExcelAddress.Range(top, 1, bottom, 5)]);
                var anchor = com.Track((Excel.Range)ws.Cells[top, col]);
                var objects = com.Track((Excel.ChartObjects)ws.ChartObjects());
                var obj = com.Track(objects.Add(Convert.ToDouble(anchor.Left), Convert.ToDouble(anchor.Top), 560, 300));
                var chart = com.Track(obj.Chart);
                chart.ChartType = Excel.XlChartType.xlLine;
                chart.SetSourceData(range, Excel.XlRowCol.xlColumns);
                chart.HasTitle = true;
                com.Track(chart.ChartTitle).Text = title;
                chart.HasLegend = true;
                com.Track(chart.Legend).Position = Excel.XlLegendPosition.xlLegendPositionBottom;
                int[] colors = { 0x7F7F7F, Green, 0xB4B4B4, 0xB4B4B4 };
                for (int i = 1; i <= 4; i++)
                {
                    var s = com.Track((Excel.Series)chart.SeriesCollection(i));
                    var border = com.Track(s.Border);
                    border.Color = colors[i - 1];
                    border.Weight = i == 2 ? Excel.XlBorderWeight.xlThick : Excel.XlBorderWeight.xlThin;
                    if (i >= 3) border.LineStyle = Excel.XlLineStyle.xlDash;
                }
            }
            catch (COMException ex) { _log.Warn("The forecast chart could not be created.", ex); }
        }

        private void WriteTable(Excel.Worksheet ws, int top, string[] headers, List<object[]> rows, ComScope com)
        {
            headers = ReconWriter.UniqueHeaders(headers.ToList()).ToArray();
            int cols = headers.Length;
            int written = Math.Min(rows.Count, ExcelAddress.MaxRows - top);
            int last = top + Math.Max(1, written);
            var head = new object[1, cols];
            for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 3, last, cols)]).NumberFormat = Money;
            if (written > 0)
            {
                var block = new object[written, cols];
                for (int i = 0; i < written; i++) for (int c = 0; c < cols; c++) block[i, c] = rows[i][c] is string s ? ExcelText.ForValue2(s) : rows[i][c];
                com.Track(ws.Range[ExcelAddress.Range(top + 1, 1, top + written, cols)]).Value2 = block;
            }
            try
            {
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
            }
            catch (COMException ex) { _log.Warn("Forecast table formatting failed.", ex); }
        }
    }
}
