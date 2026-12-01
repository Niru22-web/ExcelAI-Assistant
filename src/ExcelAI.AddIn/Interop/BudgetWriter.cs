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
    /// Writes budget vs actual to a new sheet: totals, status summary, the variance table per group with a
    /// budget-vs-actual chart of the largest lines, and (when both sides have months) the month-wise totals and a
    /// filterable month-by-group table. The source sheets are only read.
    /// </summary>
    internal sealed class BudgetWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private const int RedFill = 0xCEC7FF, RedText = 0x06009C, GreenFill = 0xCEEFC6, GreenText = 0x006100, AmberFill = 0x9CEBFF, AmberText = 0x005C9C;
        private const string Money = "#,##0.00;[Red]-#,##0.00", Pct = "0.0%;[Red]-0.0%";

        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public BudgetWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public static double BudgetIn(BudgetLine l, int ym) =>
            (l.BudgetByMonth.TryGetValue(ym, out var full) ? full : 0) + (ym > 12 && l.BudgetByMonth.TryGetValue(ym % 100, out var m) ? m : 0);

        public OperationResult Write(Excel.Workbook wb, BudgetResult r)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var spec = r.Spec;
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
                    ws.Name = SheetNames.Unique(wb, "Budget vs Actual");
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }

                    bool expense = spec.Nature == BudgetNature.Expense;
                    ReconWriter.Set(ws, 1, 1, $"Budget vs actual: {r.PeriodText}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    ReconWriter.Set(ws, 2, 1, $"Actual: {spec.ActualName} ({spec.ActualAmount})  |  Budget: {spec.BudgetName}  |  By {string.Join(" / ", spec.Groups.Select(g => g.A))}  |  "
                        + $"Variance = actual - budget; {(expense ? "a positive variance is over budget" : "a negative variance is below target")}  |  On track within {spec.ThresholdPercent.ToString("0.##", CultureInfo.InvariantCulture)}%  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;

                    // ---- Totals and status summary ----
                    ReconWriter.Heading(ws, row++, "Summary", com);
                    var tot = new List<object[]>
                    {
                        new object[] { "Figure", "Value" },
                        new object[] { "Budget", r.TotalBudget },
                        new object[] { "Actual", r.TotalActual },
                        new object[] { "Variance (actual - budget)", r.TotalVariance },
                        new object[] { "Variance %", r.TotalBudget == 0 ? null : (object)(r.TotalVariance / Math.Abs(r.TotalBudget)) },
                        new object[] { expense ? "Budget used" : "Target achieved", r.TotalBudget == 0 ? null : (object)(r.TotalActual / r.TotalBudget) }
                    };
                    int totTop = row;
                    row = ReconWriter.Block(ws, row, tot, com, new string[] { null, Money });
                    com.Track(ws.Range[ExcelAddress.Range(totTop + 4, 2, totTop + 5, 2)]).NumberFormat = Pct;
                    row++;
                    var statuses = new List<object[]> { new object[] { "Status", "Lines", "Budget", "Actual", "Variance" } };
                    foreach (var g in r.Lines.GroupBy(l => l.Status).OrderByDescending(g => g.Any(l => l.Unfavourable)).ThenByDescending(g => g.Count()))
                        statuses.Add(new object[] { g.Key, g.Count(), g.Sum(l => l.Budget), g.Sum(l => l.Actual), g.Sum(l => l.Variance) });
                    int stTop = row + 1;
                    row = ReconWriter.Block(ws, row, statuses, com, new[] { null, "#,##0", Money, Money, Money });
                    ColorStatus(ws, ExcelAddress.Range(stTop, 1, row - 1, 1), expense, com);
                    row++;

                    // ---- Variance per group ----
                    ReconWriter.Heading(ws, row++, $"{string.Join(" / ", spec.Groups.Select(g => g.A))}-wise (unfavourable first, largest variance first)", com);
                    int keys = spec.Groups.Count;
                    var header = spec.Groups.Select(g => (object)g.A).ToList();
                    header.AddRange(new object[] { "Budget", "Actual", "Variance", "Variance %", expense ? "Budget used" : "Achieved", "Status" });
                    var table = new List<object[]> { header.ToArray() };
                    foreach (var l in r.Lines)
                    {
                        var line = l.Keys.Select(k => (object)ExcelText.ForValue2(k)).ToList();
                        line.AddRange(new object[] { l.Budget, l.Actual, l.Variance, l.VariancePercent, l.Utilisation, l.Status });
                        table.Add(line.ToArray());
                    }
                    var total = Enumerable.Repeat((object)null, keys).ToList();
                    total[0] = "Total";
                    total.AddRange(new object[] { r.TotalBudget, r.TotalActual, r.TotalVariance, r.TotalBudget == 0 ? null : (object)(r.TotalVariance / Math.Abs(r.TotalBudget)), r.TotalBudget == 0 ? null : (object)(r.TotalActual / r.TotalBudget), null });
                    table.Add(total.ToArray());
                    var formats = Enumerable.Repeat((string)null, keys).Concat(new[] { Money, Money, Money, Pct, "0.0%", null }).ToArray();
                    int tableTop = row;
                    row = ReconWriter.Block(ws, row, table, com, formats);
                    int cols = keys + 6;
                    Bold(ws, row - 1, cols, com);
                    if (r.Lines.Count > 0) ColorStatus(ws, ExcelAddress.Range(tableTop + 1, cols, row - 2, cols), expense, com);
                    AddChart(ws, r, tableTop, cols + 2, com);
                    row++;

                    // ---- Month-wise ----
                    if (r.HasMonths)
                    {
                        ReconWriter.Heading(ws, row++, "Month-wise", com);
                        var months = new List<object[]> { new object[] { "Month", "Budget", "Actual", "Variance", "Budget to date", "Actual to date", "Variance to date" } };
                        double cb = 0, ca = 0;
                        foreach (var m in r.Months)
                        {
                            cb += m.Budget; ca += m.Actual;
                            months.Add(new object[] { m.Label, m.Budget, m.Actual, m.Variance, cb, ca, ca - cb });
                        }
                        row = ReconWriter.Block(ws, row, months, com, new[] { null, Money, Money, Money, Money, Money, Money });
                        row++;

                        ReconWriter.Heading(ws, row++, $"Month by {string.Join(" / ", spec.Groups.Select(g => g.A))} (filter the table)", com);
                        WriteDetail(ws, row, r, com);
                    }
                    else
                    {
                        com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(row, 2000), cols)]).Columns).AutoFit();
                        for (int c = 1; c <= cols; c++)
                        {
                            var column = com.Track((Excel.Range)ws.Columns[c]);
                            double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                            if (w > 40) column.ColumnWidth = 40; else if (w < 10) column.ColumnWidth = 10;
                        }
                    }

                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    int bad = r.Lines.Count(l => l.Unfavourable);
                    string status = $"Budget {r.TotalBudget.ToString("N2", CultureInfo.CurrentCulture)}, actual {r.TotalActual.ToString("N2", CultureInfo.CurrentCulture)}, variance {r.TotalVariance.ToString("N2", CultureInfo.CurrentCulture)}; {bad:N0} of {r.Lines.Count:N0} line(s) {(expense ? "over budget or without a budget" : "below target")}.";
                    var ok = OperationResult.Ok($"Created \"{ws.Name}\" for {r.PeriodText}. {status}", ws.Name, "A1");
                    ok.Warnings.AddRange(r.Warnings);
                    _log.Info($"Budget vs actual written to {ws.Name}: {status}");
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing budget vs actual failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the budget comparison: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        /// <summary>A clustered column chart of budget and actual for the 10 largest lines, with its data block beside the table.</summary>
        private void AddChart(Excel.Worksheet ws, BudgetResult r, int top, int col, ComScope com)
        {
            var lines = r.Lines.OrderByDescending(l => Math.Max(Math.Abs(l.Budget), Math.Abs(l.Actual))).Take(10).ToList();
            if (lines.Count < 2) return;
            try
            {
                var data = new object[lines.Count + 1, 3];
                data[0, 0] = "Line"; data[0, 1] = "Budget"; data[0, 2] = "Actual";
                for (int i = 0; i < lines.Count; i++) { data[i + 1, 0] = ExcelText.ForValue2(lines[i].Label); data[i + 1, 1] = lines[i].Budget; data[i + 1, 2] = lines[i].Actual; }
                // The chart data sits far to the right, out of the way of the tables.
                int dataCol = col + 12;
                var range = com.Track(ws.Range[ExcelAddress.Range(top, dataCol, top + lines.Count, dataCol + 2)]);
                range.Value2 = data;
                var font = com.Track(range.Font); font.Color = Muted; font.Size = 8;
                var anchor = com.Track((Excel.Range)ws.Cells[top, col]);
                var objects = com.Track((Excel.ChartObjects)ws.ChartObjects());
                var obj = com.Track(objects.Add(Convert.ToDouble(anchor.Left), Convert.ToDouble(anchor.Top), 520, 280));
                var chart = com.Track(obj.Chart);
                chart.ChartType = Excel.XlChartType.xlColumnClustered;
                chart.SetSourceData(range, Excel.XlRowCol.xlColumns);
                chart.HasTitle = true;
                com.Track(chart.ChartTitle).Text = "Budget vs actual (largest lines)";
                chart.HasLegend = true;
                com.Track(chart.Legend).Position = Excel.XlLegendPosition.xlLegendPositionBottom;
            }
            catch (COMException ex) { _log.Warn("The budget chart could not be created.", ex); }
        }

        private void WriteDetail(Excel.Worksheet ws, int top, BudgetResult r, ComScope com)
        {
            var spec = r.Spec;
            var headers = spec.Groups.Select(g => g.A).ToList();
            headers.AddRange(new[] { "Month", "Budget", "Actual", "Variance" });
            headers = ReconWriter.UniqueHeaders(headers);
            int keys = spec.Groups.Count, cols = headers.Count;
            var rows = new List<object[]>();
            foreach (var l in r.Lines)
                foreach (var m in r.Months)
                {
                    double b = BudgetIn(l, m.Month), a = l.ActualByMonth.TryGetValue(m.Month, out var x) ? x : 0;
                    if (b == 0 && a == 0) continue;
                    var line = l.Keys.Select(k => (object)ExcelText.ForValue2(k)).ToList();
                    line.AddRange(new object[] { new DateTime(m.Month / 100, m.Month % 100, 1).ToOADate(), b, a, a - b });
                    rows.Add(line.ToArray());
                }
            int written = Math.Min(rows.Count, ExcelAddress.MaxRows - top);
            int last = top + Math.Max(1, written);
            var head = new object[1, cols];
            for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;
            com.Track(ws.Range[ExcelAddress.Range(top + 1, keys + 1, last, keys + 1)]).NumberFormat = "mmm-yy";
            com.Track(ws.Range[ExcelAddress.Range(top + 1, keys + 2, last, cols)]).NumberFormat = Money;
            if (written > 0)
            {
                var block = new object[written, cols];
                for (int i = 0; i < written; i++) for (int c = 0; c < cols; c++) block[i, c] = rows[i][c];
                com.Track(ws.Range[ExcelAddress.Range(top + 1, 1, top + written, cols)]).Value2 = block;
            }
            else com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No amounts";
            try
            {
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
            }
            catch (COMException ex) { _log.Warn("Budget detail table formatting failed.", ex); }
            com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(last, top + 2000), cols + 6)]).Columns).AutoFit();
            for (int c = 1; c <= cols + 6; c++)
            {
                var column = com.Track((Excel.Range)ws.Columns[c]);
                double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                if (w > 40) column.ColumnWidth = 40; else if (w < 10) column.ColumnWidth = 10;
            }
        }

        private void ColorStatus(Excel.Worksheet ws, string address, bool expense, ComScope com)
        {
            foreach (var bad in expense ? new[] { "Over budget", "No budget" } : new[] { "Below target", "No income yet" }) Highlight(ws, address, bad, RedFill, RedText, com);
            foreach (var good in expense ? new[] { "Under budget" } : new[] { "Above target" }) Highlight(ws, address, good, GreenFill, GreenText, com);
            Highlight(ws, address, expense ? "Not spent" : "Not in target", AmberFill, AmberText, com);
        }

        private static void Bold(Excel.Worksheet ws, int row, int cols, ComScope com)
        {
            var range = com.Track(ws.Range[ExcelAddress.Range(row, 1, row, cols)]);
            com.Track(range.Font).Bold = true;
            com.Track(range.Interior).Color = 0xF2F2F2;
        }

        private void Highlight(Excel.Worksheet ws, string address, string value, int fill, int text, ComScope com)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                var fc = (Excel.FormatCondition)conditions.Add(Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlEqual, ReconWriter.Quote(value));
                com.Track(fc);
                com.Track(fc.Interior).Color = fill;
                com.Track(fc.Font).Color = text;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
        }
    }
}
