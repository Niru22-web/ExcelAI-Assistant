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
    /// Builds an interactive dashboard on a new worksheet:
    ///   KPI cards (GETPIVOTDATA formulas), PivotCharts for trend / category / share / top N,
    ///   a formatted summary PivotTable with data bars, and slicers plus a date timeline.
    /// All PivotTables share one PivotCache so every slicer filters every card, chart and table.
    /// Helper PivotTables live in hidden columns on the same sheet (no extra worksheets).
    /// </summary>
    internal sealed class DashboardBuilder
    {
        private const int Green = 0x417C10;          // #107C41 (BGR)
        private const int DarkGreen = 0x305C0B;      // #0B5C30
        private const int LightGreen = 0xECF3E7;     // #E7F3EC
        private const int Grey = 0x736859;
        private const int CanvasColumns = 16;
        private const int CalcColumn = 40;           // AN: start of the hidden calculation area
        private const int ChartRows = 16;

        private readonly Excel.Application _app;
        private readonly ILogger _log;
        private readonly List<string> _warnings = new List<string>();

        public DashboardBuilder(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Create(Excel.Workbook wb, DataRegion source, DashboardSpec spec)
        {
            if (wb.ProtectStructure)
                return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added. Unprotect it under Review > Protect Workbook.");

            Excel.Worksheet sheet = null;
            string stage = "new sheet";
            var slicerCaches = new List<Excel.SlicerCache>();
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
                    sheet.Name = SheetNames.Unique(wb, spec.Title);
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; window.Zoom = 90; } catch (COMException) { } }
                    for (int c = 1; c <= CanvasColumns; c++) com.Track((Excel.Range)com.Track(sheet.Columns).Item[c]).ColumnWidth = 10.5;

                    // Title
                    var title = com.Track((Excel.Range)sheet.Cells[1, 1]);
                    title.Value2 = spec.Title;
                    var tf = com.Track(title.Font); tf.Size = 20; tf.Bold = true; tf.Color = Green;
                    var sub = com.Track((Excel.Range)sheet.Cells[2, 1]);
                    sub.Value2 = $"Source: '{source.SheetName}'!{source.Address}  |  Use the slicers{(spec.UseTimeline && spec.Date != null ? " and timeline" : string.Empty)} to filter every card and chart  |  Refresh: Data > Refresh All  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}";
                    var sf = com.Track(sub.Font); sf.Size = 9; sf.Color = Grey;

                    // Pivot cache shared by everything
                    stage = "PivotCache";
                    var dataSheet = com.Track((Excel.Worksheet)wb.Worksheets[source.SheetName]);
                    var info = ReadInfo(dataSheet, source, spec, com);
                    object sourceData = !string.IsNullOrEmpty(source.TableName) ? (object)source.TableName : com.Track(dataSheet.Range[source.Address]);
                    var version = Excel.XlPivotTableVersionList.xlPivotTableVersion15;
                    var cache = com.Track(com.Track(wb.PivotCaches()).Create(Excel.XlPivotTableSourceType.xlDatabase, sourceData, version));
                    var calcHeader = com.Track((Excel.Range)sheet.Cells[1, CalcColumn]);
                    calcHeader.Value2 = "Calculation area for the dashboard. Do not edit; it is hidden and refreshed with the PivotTables.";

                    int col = CalcColumn;
                    var pivots = new List<Excel.PivotTable>();
                    string valueCaption = spec.Measure != null ? "Total " + spec.Measure : "Transactions";
                    var headers = new HashSet<string>(info.Headers, StringComparer.OrdinalIgnoreCase);
                    string Caption(string c) { while (headers.Contains(c)) c += " "; return c; }
                    valueCaption = Caption(valueCaption);

                    Excel.PivotTable NewPivot(string name, int width)
                    {
                        var pt = com.Track(cache.CreatePivotTable(com.Track((Excel.Range)sheet.Cells[3, col]), UniqueName(wb, name), true, version));
                        pt.ManualUpdate = true;
                        col += width + 2;
                        pivots.Add(pt);
                        return pt;
                    }
                    Excel.PivotField AddValue(Excel.PivotTable pt, string caption, Excel.XlConsolidationFunction fn, string field, string format)
                    {
                        var df = com.Track(pt.AddDataField(com.Track((Excel.PivotField)pt.PivotFields(field)), caption, fn));
                        try { df.NumberFormat = format; } catch (COMException) { }
                        return df;
                    }
                    void AddMainValue(Excel.PivotTable pt) =>
                        AddValue(pt, valueCaption, spec.Measure != null ? Excel.XlConsolidationFunction.xlSum : Excel.XlConsolidationFunction.xlCount,
                                 spec.Measure ?? spec.CountField, spec.Measure != null ? info.MeasureFormat : "#,##0");
                    void AddRow(Excel.PivotTable pt, string field)
                    {
                        var pf = com.Track((Excel.PivotField)pt.PivotFields(field));
                        pf.Orientation = Excel.XlPivotFieldOrientation.xlRowField;
                        pf.Position = 1;
                    }

                    // KPI pivot (no row fields): total, transactions, average
                    stage = "KPI PivotTable";
                    var kpiPt = NewPivot("dbKpi", 3);
                    string kTotal = null, kAvg = null, kCount = Caption("Transactions");
                    if (spec.Measure != null)
                    {
                        kTotal = valueCaption;
                        AddValue(kpiPt, kTotal, Excel.XlConsolidationFunction.xlSum, spec.Measure, info.MeasureFormat);
                        kAvg = Caption("Average " + spec.Measure);
                        AddValue(kpiPt, kAvg, Excel.XlConsolidationFunction.xlAverage, spec.Measure, "#,##0.00");
                    }
                    if (kTotal == null || !string.Equals(kCount, kTotal, StringComparison.OrdinalIgnoreCase))
                        AddValue(kpiPt, kCount, Excel.XlConsolidationFunction.xlCount, spec.CountField ?? spec.Measure, "#,##0");

                    Excel.PivotTable trendPt = null, catPt = null, distPt = null, topPt = null;
                    stage = "helper PivotTables";
                    if (spec.Date != null) { trendPt = NewPivot("dbTrend", 2); AddRow(trendPt, spec.Date); AddMainValue(trendPt); }
                    if (spec.Category != null) { catPt = NewPivot("dbCategory", 2); AddRow(catPt, spec.Category); AddMainValue(catPt); }
                    if (spec.Distribution != null) { distPt = NewPivot("dbShare", 2); AddRow(distPt, spec.Distribution); AddMainValue(distPt); }
                    if (spec.TopField != null) { topPt = NewPivot("dbTop", 2); AddRow(topPt, spec.TopField); AddMainValue(topPt); }
                    int calcEnd = col;

                    stage = "PivotTable refresh";
                    foreach (var pt in pivots) pt.ManualUpdate = false;

                    if (trendPt != null) GroupDates(trendPt, spec.Date, info.DateSpansYears, com);
                    Sort(catPt, spec.Category, valueCaption, 0, com);
                    Sort(distPt, spec.Distribution, valueCaption, 0, com);
                    Sort(topPt, spec.TopField, valueCaption, spec.TopN, com);

                    // ---- Layout of the visible canvas ----
                    stage = "KPI cards";
                    int row = 4;
                    var kpis = new List<(string label, string formula, string format)>();
                    string kpiRef = com.Track(com.Track(kpiPt.TableRange1).Cells[1, 1] as Excel.Range).Address[true, true];
                    if (kTotal != null) kpis.Add(("Total " + spec.Measure, $"=IFERROR(GETPIVOTDATA(\"{kTotal}\",{kpiRef}),0)", info.MeasureFormat));
                    kpis.Add(("Transactions", $"=IFERROR(GETPIVOTDATA(\"{kCount}\",{kpiRef}),0)", "#,##0"));
                    if (kAvg != null) kpis.Add(("Average " + spec.Measure, $"=IFERROR(GETPIVOTDATA(\"{kAvg}\",{kpiRef}),0)", "#,##0.00"));
                    if (catPt != null)
                    {
                        string letter = ExcelAddress.ColumnLetter((int)com.Track(catPt.TableRange1).Column);
                        kpis.Add((spec.Category + " count", $"=MAX(0,COUNTA(${letter}:${letter})-2)", "#,##0"));
                    }
                    for (int i = 0; i < kpis.Count && i < 4; i++) Card(sheet, row, 1 + i * 4, kpis[i].label, kpis[i].formula, kpis[i].format, com);
                    row = 9;

                    int timelineRow = row;
                    if (spec.UseTimeline && spec.Date != null) row += 7;

                    stage = "charts";
                    var charts = new List<(Excel.PivotTable pt, Excel.XlChartType type, string title)>();
                    string valueName = spec.Measure ?? "Transactions";
                    if (trendPt != null) charts.Add((trendPt, Excel.XlChartType.xlLineMarkers, $"{valueName} by month"));
                    if (catPt != null) charts.Add((catPt, spec.CategoryChart == ChartKind.Column ? Excel.XlChartType.xlColumnClustered : Excel.XlChartType.xlBarClustered, $"{valueName} by {spec.Category}"));
                    if (distPt != null) charts.Add((distPt, spec.DistributionChart == ChartKind.Pie ? Excel.XlChartType.xlPie : Excel.XlChartType.xlDoughnut, $"{valueName} share by {spec.Distribution}"));
                    if (topPt != null) charts.Add((topPt, Excel.XlChartType.xlBarClustered, $"Top {spec.TopN} {spec.TopField}"));
                    for (int i = 0; i < charts.Count; i++)
                    {
                        int r0 = row + (i / 2) * (ChartRows + 1);
                        int c0 = 1 + (i % 2) * 8;
                        try { Chart(sheet, charts[i].pt, charts[i].type, charts[i].title, r0, c0, r0 + ChartRows - 1, c0 + 7, com); }
                        catch (COMException ex) { _log.Warn("Dashboard chart failed: " + charts[i].title, ex); _warnings.Add($"The chart \"{charts[i].title}\" could not be added."); }
                    }
                    row += ((charts.Count + 1) / 2) * (ChartRows + 1) + 1;

                    // Visible summary table with share of total and data bars.
                    stage = "summary table";
                    if (spec.ShowSummaryTable && spec.Category != null)
                    {
                        var label = com.Track((Excel.Range)sheet.Cells[row, 1]);
                        label.Value2 = $"{spec.Category} summary";
                        var lf = com.Track(label.Font); lf.Size = 12; lf.Bold = true; lf.Color = Green;
                        var sumPt = com.Track(cache.CreatePivotTable(com.Track((Excel.Range)sheet.Cells[row + 1, 1]), UniqueName(wb, "dbSummary"), true, version));
                        sumPt.ManualUpdate = true;
                        AddRow(sumPt, spec.Category);
                        var main = AddValue(sumPt, valueCaption, spec.Measure != null ? Excel.XlConsolidationFunction.xlSum : Excel.XlConsolidationFunction.xlCount,
                                            spec.Measure ?? spec.CountField, spec.Measure != null ? info.MeasureFormat : "#,##0");
                        var pct = AddValue(sumPt, Caption("% of total"), spec.Measure != null ? Excel.XlConsolidationFunction.xlSum : Excel.XlConsolidationFunction.xlCount,
                                           spec.Measure ?? spec.CountField, "0.0%");
                        if (spec.Measure != null) AddValue(sumPt, Caption("Transactions"), Excel.XlConsolidationFunction.xlCount, spec.CountField ?? spec.Measure, "#,##0");
                        sumPt.ManualUpdate = false;
                        stage = "summary table: share of total";
                        try { pct.Calculation = Excel.XlPivotFieldCalculation.xlPercentOfTotal; pct.NumberFormat = "0.0%"; }
                        catch (COMException ex) { _log.Warn("Percent of total failed.", ex); _warnings.Add("The \"% of total\" column shows totals instead of percentages."); }
                        try { sumPt.TableStyle2 = "PivotStyleMedium7"; } catch (COMException) { }
                        try { sumPt.CompactLayoutRowHeader = spec.Category; } catch (COMException) { }
                        Sort(sumPt, spec.Category, valueCaption, 0, com);
                        try
                        {
                            var body = com.Track(main.DataRange);
                            var bar = com.Track((Excel.Databar)com.Track(body.FormatConditions).AddDatabar());
                            bar.ScopeType = Excel.XlPivotConditionScope.xlFieldsScope;
                            com.Track(bar.BarColor).Color = Green;
                        }
                        catch (COMException ex) { _log.Warn("Data bars failed.", ex); }
                        pivots.Add(sumPt);
                    }

                    // Slicers and timeline, connected to every PivotTable.
                    stage = "slicers";
                    int slicerTop = 4;
                    double slicerLeft = (double)com.Track((Excel.Range)sheet.Cells[4, CanvasColumns + 2]).Left;
                    var caches = com.Track(wb.SlicerCaches);
                    foreach (var field in spec.SlicerFields)
                    {
                        try
                        {
                            var sc = com.Track(caches.Add2(kpiPt, field, Type.Missing, Excel.XlSlicerCacheType.xlSlicer));
                            slicerCaches.Add(sc);
                            Connect(sc, pivots.Skip(1), com);
                            double top = (double)com.Track((Excel.Range)sheet.Cells[slicerTop, 1]).Top;
                            var slicer = com.Track(com.Track(sc.Slicers).Add(sheet, Type.Missing, Type.Missing, field, top, slicerLeft, 160, 190));
                            try { slicer.Style = "SlicerStyleLight6"; } catch (COMException) { }
                            slicerTop += 14;
                        }
                        catch (COMException ex) { _log.Warn("Slicer failed for " + field, ex); _warnings.Add($"A slicer for {field} could not be added."); }
                    }
                    if (spec.UseTimeline && spec.Date != null)
                    {
                        try
                        {
                            var tc = com.Track(caches.Add2(kpiPt, spec.Date, Type.Missing, Excel.XlSlicerCacheType.xlTimeline));
                            slicerCaches.Add(tc);
                            Connect(tc, pivots.Skip(1), com);
                            var tl = (Excel.Range)sheet.Cells[timelineRow, 1];
                            var tr = (Excel.Range)sheet.Cells[timelineRow, CanvasColumns];
                            double left = (double)tl.Left, width = (double)tr.Left + (double)tr.Width - left;
                            com.Track(com.Track(tc.Slicers).Add(sheet, Type.Missing, Type.Missing, spec.Date, (double)tl.Top, left, width, 100));
                            Marshal.ReleaseComObject(tl); Marshal.ReleaseComObject(tr);
                        }
                        catch (COMException ex)
                        {
                            _log.Warn("Timeline failed.", ex);
                            _warnings.Add($"A timeline for {spec.Date} could not be added (it needs a column of real dates without blanks).");
                        }
                    }

                    // Hide the calculation area; charts keep plotting hidden cells.
                    stage = "finishing";
                    com.Track(com.Track(sheet.Range[sheet.Cells[1, CalcColumn], sheet.Cells[1, calcEnd + 2]]).EntireColumn).Hidden = true;
                    _app.Calculation = calc;
                    com.Track(sheet.UsedRange).Calculate();
                    sheet.Activate();
                    com.Track((Excel.Range)sheet.Cells[1, 1]).Select();

                    var result = OperationResult.Ok($"Created the dashboard \"{spec.Title}\" on the new sheet \"{sheet.Name}\" ({charts.Count} chart(s), {spec.SlicerFields.Count} slicer(s)).", sheet.Name, "A1");
                    result.Warnings.AddRange(_warnings);
                    _log.Info(result.Message);
                    return result;
                }
                catch (Exception ex)
                {
                    _log.Error($"Dashboard creation failed at step \"{stage}\": {spec.Title}", ex);
                    foreach (var sc in slicerCaches) { try { sc.Delete(); } catch { } }
                    if (sheet != null) { try { sheet.Delete(); } catch (Exception dx) { _log.Warn("Could not remove the partial dashboard sheet.", dx); } }
                    if (ex is COMException) return OperationResult.Fail($"Excel could not create the dashboard (step: {stage}): {ex.Message} No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        private void Connect(Excel.SlicerCache sc, IEnumerable<Excel.PivotTable> pivots, ComScope com)
        {
            var list = com.Track(sc.PivotTables);
            foreach (var pt in pivots)
            {
                try { list.AddPivotTable(pt); }
                catch (COMException ex) { _log.Warn("Could not connect a slicer to " + pt.Name, ex); }
            }
        }

        private void GroupDates(Excel.PivotTable pt, string field, bool years, ComScope com)
        {
            try
            {
                var pf = com.Track((Excel.PivotField)pt.PivotFields(field));
                var first = com.Track((Excel.Range)com.Track(pf.DataRange).Cells[1, 1]);
                first.Group(true, true, Type.Missing, new object[] { false, false, false, false, true, false, years });
            }
            catch (COMException ex)
            {
                _log.Warn("Dashboard date grouping failed.", ex);
                _warnings.Add($"{field} could not be grouped by month (blanks, text or errors in the column); the trend shows individual dates.");
            }
        }

        private void Sort(Excel.PivotTable pt, string field, string dataCaption, int topN, ComScope com)
        {
            if (pt == null || field == null) return;
            try
            {
                var pf = com.Track((Excel.PivotField)pt.PivotFields(field));
                if (topN > 0) pf.AutoShow((int)Excel.Constants.xlAutomatic, (int)Excel.Constants.xlTop, topN, dataCaption);
                pf.AutoSort((int)Excel.XlSortOrder.xlDescending, dataCaption);
            }
            catch (COMException ex) { _log.Warn("Sorting failed for " + field, ex); }
        }

        private static void Card(Excel.Worksheet sheet, int row, int col, string label, string formula, string format, ComScope com)
        {
            var box = com.Track(sheet.Range[sheet.Cells[row, col], sheet.Cells[row + 3, col + 3]]);
            com.Track(box.Interior).Color = LightGreen;
            var borders = com.Track(box.Borders);
            foreach (var edge in new[] { Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBordersIndex.xlEdgeTop, Excel.XlBordersIndex.xlEdgeRight, Excel.XlBordersIndex.xlEdgeBottom })
            {
                var b = com.Track(borders[edge]);
                b.LineStyle = Excel.XlLineStyle.xlContinuous;
                b.Color = 0xD5E6DA;
            }
            var lab = com.Track(sheet.Range[sheet.Cells[row, col], sheet.Cells[row, col + 3]]);
            lab.Merge();
            lab.Value2 = label;
            lab.IndentLevel = 1;
            var lf = com.Track(lab.Font); lf.Size = 10; lf.Bold = true; lf.Color = Grey;
            var val = com.Track(sheet.Range[sheet.Cells[row + 1, col], sheet.Cells[row + 2, col + 3]]);
            val.Merge();
            val.Formula = formula;
            val.NumberFormat = format;
            val.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
            val.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            val.IndentLevel = 1;
            var vf = com.Track(val.Font); vf.Size = 20; vf.Bold = true; vf.Color = DarkGreen;
        }

        private static void Chart(Excel.Worksheet sheet, Excel.PivotTable pt, Excel.XlChartType type, string title, int r0, int c0, int r1, int c1, ComScope com)
        {
            var tl = com.Track((Excel.Range)sheet.Cells[r0, c0]);
            var br = com.Track((Excel.Range)sheet.Cells[r1, c1]);
            double left = (double)tl.Left, top = (double)tl.Top;
            double width = (double)br.Left + (double)br.Width - left - 6, height = (double)br.Top + (double)br.Height - top;
            var shape = com.Track(com.Track(sheet.Shapes).AddChart2(-1, type, left, top, width, height));
            var chart = com.Track(shape.Chart);
            chart.SetSourceData(com.Track(pt.TableRange1));
            chart.PlotVisibleOnly = false; // source lives in hidden columns
            chart.HasTitle = true;
            com.Track(chart.ChartTitle).Text = title;
            try { chart.ShowAllFieldButtons = false; } catch (COMException) { }
            bool pie = type == Excel.XlChartType.xlPie || type == Excel.XlChartType.xlDoughnut;
            chart.HasLegend = pie;
            if (pie)
            {
                com.Track(chart.Legend).Position = Excel.XlLegendPosition.xlLegendPositionRight;
                chart.ApplyDataLabels(Excel.XlDataLabelsType.xlDataLabelsShowPercent);
                return;
            }
            try
            {
                var series = com.Track((Excel.Series)chart.SeriesCollection(1));
                var format = com.Track(series.Format);
                if (type == Excel.XlChartType.xlLineMarkers)
                {
                    com.Track(com.Track(format.Line).ForeColor).RGB = Green;
                    series.MarkerBackgroundColor = Green;
                    series.MarkerForegroundColor = Green;
                }
                else com.Track(com.Track(format.Fill).ForeColor).RGB = Green;
                if (type == Excel.XlChartType.xlBarClustered)
                    com.Track((Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory)).ReversePlotOrder = true;
            }
            catch (COMException) { /* colouring is cosmetic */ }
        }

        private static string UniqueName(Excel.Workbook wb, string wanted)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                var pts = (Excel.PivotTables)ws.PivotTables();
                for (int i = 1; i <= pts.Count; i++) names.Add(pts.Item(i).Name);
                Marshal.ReleaseComObject(pts);
                Marshal.ReleaseComObject(ws);
            }
            if (!names.Contains(wanted)) return wanted;
            for (int i = 2; ; i++) if (!names.Contains(wanted + i)) return wanted + i;
        }

        private static ColumnInfo ReadInfo(Excel.Worksheet dataSheet, DataRegion source, DashboardSpec spec, ComScope com)
        {
            var headerRow = com.Track(dataSheet.Range[ExcelAddress.Range(source.FirstRow, source.FirstColumn, source.FirstRow, source.LastColumn)]);
            object v = headerRow.Value2;
            var headers = v is object[,] a ? a.Cast<object>().Select(x => Convert.ToString(x, CultureInfo.CurrentCulture)).ToList() : new List<string> { Convert.ToString(v, CultureInfo.CurrentCulture) };
            return new ColumnInfo { Headers = headers, MeasureFormat = spec.MeasureFormat ?? "#,##0.00", DateSpansYears = spec.DateSpansYears };
        }

        /// <summary>Facts about the source columns the builder needs (from the analysis, not from Excel).</summary>
        internal sealed class ColumnInfo
        {
            public IEnumerable<string> Headers { get; set; }
            public string MeasureFormat { get; set; } = "#,##0.00";
            public bool DateSpansYears { get; set; }
        }
    }
}
