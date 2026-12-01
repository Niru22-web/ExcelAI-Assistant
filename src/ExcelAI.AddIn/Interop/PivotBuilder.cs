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
    /// Creates native PivotTables (and optional PivotCharts) from a validated <see cref="PivotSpec"/>.
    /// Always writes to a brand-new worksheet; if anything fails the new sheet is removed again,
    /// so the workbook is never left half-modified and existing data is never touched.
    /// </summary>
    internal sealed class PivotBuilder
    {
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public PivotBuilder(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Create(Excel.Workbook wb, DataRegion source, PivotSpec spec)
        {
            if (wb.ProtectStructure)
                return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added. Unprotect it under Review > Protect Workbook.");

            var warnings = new List<string>();
            Excel.Worksheet newSheet = null;
            using var com = new ComScope();
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    var dataSheet = com.Track((Excel.Worksheet)wb.Worksheets[source.SheetName]);
                    object sourceData = !string.IsNullOrEmpty(source.TableName)
                        ? (object)source.TableName
                        : com.Track(dataSheet.Range[source.Address]);

                    var version = PivotVersion();
                    var cache = com.Track(com.Track(wb.PivotCaches()).Create(Excel.XlPivotTableSourceType.xlDatabase, sourceData, version));

                    var sheets = com.Track(wb.Worksheets);
                    var lastSheet = com.Track((Excel.Worksheet)sheets[sheets.Count]);
                    newSheet = com.Track((Excel.Worksheet)sheets.Add(After: lastSheet));
                    newSheet.Name = SheetNames.Unique(wb, spec.Name);

                    var destination = com.Track(newSheet.Range["A4"]);
                    var pt = com.Track(cache.CreatePivotTable(destination, UniquePivotName(wb, spec.Name), true, version));
                    pt.ManualUpdate = true;

                    int pos = 1;
                    foreach (var f in spec.Rows) Place(pt, f, Excel.XlPivotFieldOrientation.xlRowField, pos++, com);
                    pos = 1;
                    foreach (var f in spec.Columns) Place(pt, f, Excel.XlPivotFieldOrientation.xlColumnField, pos++, com);
                    pos = 1;
                    foreach (var f in spec.Filters) Place(pt, f, Excel.XlPivotFieldOrientation.xlPageField, pos++, com);

                    var headerNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var pfs = com.Track((Excel.PivotFields)pt.PivotFields());
                    for (int i = 1; i <= pfs.Count; i++) headerNames.Add(com.Track((Excel.PivotField)pfs.Item(i)).Name);

                    var dataFieldNames = new List<string>();
                    foreach (var v in spec.Values)
                    {
                        string caption = v.Caption;
                        while (headerNames.Contains(caption) || dataFieldNames.Contains(caption, StringComparer.OrdinalIgnoreCase)) caption += " ";
                        var field = com.Track((Excel.PivotField)pt.PivotFields(v.Field));
                        var df = com.Track(pt.AddDataField(field, caption, ToConsolidation(v.Aggregation)));
                        if (!string.IsNullOrEmpty(v.NumberFormat))
                        {
                            try { df.NumberFormat = v.NumberFormat; } catch (COMException) { /* locale may reject the format */ }
                        }
                        dataFieldNames.Add(caption);
                    }

                    pt.ManualUpdate = false;

                    if (spec.DateGrouping != DateGrouping.None && !string.IsNullOrEmpty(spec.DateField))
                    {
                        if (!TryGroupDates(pt, spec, com))
                            warnings.Add($"{spec.DateField} could not be grouped by {Describe(spec.DateGrouping)} because it contains blanks, text or errors; individual dates are shown. Fix the date column and refresh.");
                    }

                    if (spec.Rows.Count > 0 && dataFieldNames.Count > 0 && (spec.SortByValueDescending || spec.TopN > 0))
                    {
                        var rowField = com.Track((Excel.PivotField)pt.PivotFields(spec.Rows[0]));
                        bool top = spec.SortByValueDescending;
                        try
                        {
                            if (spec.TopN > 0)
                                rowField.AutoShow((int)Excel.Constants.xlAutomatic, top ? (int)Excel.Constants.xlTop : (int)Excel.Constants.xlBottom, spec.TopN, dataFieldNames[0]);
                            rowField.AutoSort(top ? (int)Excel.XlSortOrder.xlDescending : (int)Excel.XlSortOrder.xlAscending, dataFieldNames[0]);
                        }
                        catch (COMException ex)
                        {
                            _log.Warn("Sorting/Top N failed.", ex);
                            warnings.Add("Sorting by value could not be applied.");
                        }
                    }

                    Format(pt, spec);
                    WriteTitle(newSheet, spec, source, com);

                    if (spec.Chart != ChartKind.None)
                    {
                        try { AddChart(newSheet, pt, spec, com); }
                        catch (COMException ex)
                        {
                            _log.Warn("PivotChart creation failed.", ex);
                            warnings.Add("The PivotTable was created but the chart could not be added: " + ex.Message);
                        }
                    }

                    newSheet.Activate();
                    com.Track(newSheet.Range["A1"]).Select();
                    var result = OperationResult.Ok($"Created \"{spec.Name}\" on the new sheet \"{newSheet.Name}\".", newSheet.Name, "A4");
                    result.Warnings.AddRange(warnings);
                    _log.Info($"PivotTable created: {spec.Describe()} on {newSheet.Name}.");
                    return result;
                }
                catch (COMException ex)
                {
                    _log.Error("PivotTable creation failed: " + spec.Describe(), ex);
                    RemoveSheet(newSheet);
                    return OperationResult.Fail("Excel could not create the PivotTable: " + ex.Message + " No changes were kept.");
                }
                catch (Exception ex)
                {
                    _log.Error("PivotTable creation failed: " + spec.Describe(), ex);
                    RemoveSheet(newSheet);
                    throw;
                }
            }
        }

        private Excel.XlPivotTableVersionList PivotVersion()
        {
            double v = double.TryParse(_app.Version, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) ? x : 16;
            if (v >= 15) return Excel.XlPivotTableVersionList.xlPivotTableVersion15;
            if (v >= 14) return Excel.XlPivotTableVersionList.xlPivotTableVersion14;
            return Excel.XlPivotTableVersionList.xlPivotTableVersion12;
        }

        private static void Place(Excel.PivotTable pt, string field, Excel.XlPivotFieldOrientation orientation, int position, ComScope com)
        {
            var pf = com.Track((Excel.PivotField)pt.PivotFields(field));
            pf.Orientation = orientation;
            pf.Position = position;
        }

        private static Excel.XlConsolidationFunction ToConsolidation(Aggregation a) => a switch
        {
            Aggregation.Count => Excel.XlConsolidationFunction.xlCount,
            Aggregation.Average => Excel.XlConsolidationFunction.xlAverage,
            Aggregation.Min => Excel.XlConsolidationFunction.xlMin,
            Aggregation.Max => Excel.XlConsolidationFunction.xlMax,
            _ => Excel.XlConsolidationFunction.xlSum
        };

        private static string Describe(DateGrouping g) => g switch
        {
            DateGrouping.MonthsAndYears => "month and year",
            DateGrouping.Months => "month",
            DateGrouping.Quarters => "quarter",
            DateGrouping.Years => "year",
            _ => "date"
        };

        private bool TryGroupDates(Excel.PivotTable pt, PivotSpec spec, ComScope com)
        {
            try
            {
                var pf = com.Track((Excel.PivotField)pt.PivotFields(spec.DateField));
                var first = com.Track((Excel.Range)com.Track(pf.DataRange).Cells[1, 1]);
                // Periods: seconds, minutes, hours, days, months, quarters, years
                var periods = spec.DateGrouping switch
                {
                    DateGrouping.Months => new object[] { false, false, false, false, true, false, false },
                    DateGrouping.MonthsAndYears => new object[] { false, false, false, false, true, false, true },
                    DateGrouping.Quarters => new object[] { false, false, false, false, false, true, true },
                    _ => new object[] { false, false, false, false, false, false, true }
                };
                first.Group(true, true, Type.Missing, periods);
                return true;
            }
            catch (COMException ex)
            {
                _log.Warn("Date grouping failed for " + spec.DateField, ex);
                return false;
            }
        }

        private static void Format(Excel.PivotTable pt, PivotSpec spec)
        {
            try { pt.TableStyle2 = string.IsNullOrEmpty(spec.Style) ? "PivotStyleMedium7" : spec.Style; } catch (COMException) { }
            pt.ShowTableStyleRowStripes = true;
            pt.ShowTableStyleColumnHeaders = true;
            pt.ShowTableStyleRowHeaders = true;
            pt.RowGrand = true;
            pt.ColumnGrand = true;
            pt.HasAutoFormat = true; // autofit column widths on refresh
            try
            {
                if (spec.Rows.Count > 0) pt.CompactLayoutRowHeader = spec.Rows[0];
                if (spec.Columns.Count > 0) pt.CompactLayoutColumnHeader = spec.Columns[0];
            }
            catch (COMException) { }
        }

        private static void WriteTitle(Excel.Worksheet sheet, PivotSpec spec, DataRegion source, ComScope com)
        {
            var title = com.Track(sheet.Range["A1"]);
            title.Value2 = spec.Name;
            var font = com.Track(title.Font);
            font.Size = 14;
            font.Bold = true;
            font.Color = 0x417C10; // BGR for #107C41

            var sub = com.Track(sheet.Range["A2"]);
            sub.Value2 = $"Source: '{source.SheetName}'!{source.Address}{(string.IsNullOrEmpty(source.TableName) ? string.Empty : " (table " + source.TableName + ")")}  |  Created {DateTime.Now:dd-MMM-yyyy HH:mm}  |  Refresh: right-click the table > Refresh";
            var subFont = com.Track(sub.Font);
            subFont.Size = 9;
            subFont.Color = 0x736859; // muted grey
            var window = sheet.Application.ActiveWindow;
            if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }
        }

        private static void AddChart(Excel.Worksheet sheet, Excel.PivotTable pt, PivotSpec spec, ComScope com)
        {
            var table = com.Track(pt.TableRange2);
            double left = (double)table.Left + (double)table.Width + 24;
            double top = (double)com.Track(sheet.Range["A4"]).Top;
            var shapes = com.Track(sheet.Shapes);
            Excel.XlChartType type = spec.Chart switch
            {
                ChartKind.Bar => Excel.XlChartType.xlBarClustered,
                ChartKind.Line => Excel.XlChartType.xlLineMarkers,
                ChartKind.Pie => Excel.XlChartType.xlPie,
                ChartKind.Doughnut => Excel.XlChartType.xlDoughnut,
                _ => Excel.XlChartType.xlColumnClustered
            };
            var shape = com.Track(shapes.AddChart2(-1, type, left, top, 480, 300));
            var chart = com.Track(shape.Chart);
            chart.SetSourceData(com.Track(pt.TableRange1));
            chart.HasTitle = true;
            com.Track(chart.ChartTitle).Text = spec.Name;
            try { chart.ShowAllFieldButtons = false; } catch (COMException) { }
            if (spec.Chart == ChartKind.Pie || spec.Chart == ChartKind.Doughnut)
            {
                chart.HasLegend = true;
                chart.ApplyDataLabels(Excel.XlDataLabelsType.xlDataLabelsShowPercent);
            }
            else
            {
                chart.HasLegend = spec.Values.Count > 1 || spec.Columns.Count > 0;
                if (spec.Chart == ChartKind.Bar)
                {
                    // Largest value at the top for descending bar charts.
                    var axis = com.Track((Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory));
                    axis.ReversePlotOrder = true;
                }
            }
        }

        private void RemoveSheet(Excel.Worksheet sheet)
        {
            if (sheet == null) return;
            try { sheet.Delete(); }
            catch (Exception ex) { _log.Warn("Could not remove the partially created sheet.", ex); }
        }


        private static string UniquePivotName(Excel.Workbook wb, string wanted)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                var pts = (Excel.PivotTables)ws.PivotTables();
                for (int i = 1; i <= pts.Count; i++) names.Add(pts.Item(i).Name);
                Marshal.ReleaseComObject(pts);
                Marshal.ReleaseComObject(ws);
            }
            string baseName = "pt" + new string((wanted ?? "Pivot").Where(char.IsLetterOrDigit).Take(40).ToArray());
            if (!names.Contains(baseName)) return baseName;
            for (int i = 2; ; i++) if (!names.Contains(baseName + i)) return baseName + i;
        }
    }
}
