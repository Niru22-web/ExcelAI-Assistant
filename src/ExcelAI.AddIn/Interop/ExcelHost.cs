using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// COM implementation of <see cref="IExcelHost"/>. Reads use bulk Value2 transfers in row blocks;
    /// writes run inside <see cref="ExcelStateScope"/> so the user's settings are always restored.
    /// </summary>
    internal sealed class ExcelHost : IExcelHost, IDisposable
    {
        private readonly Excel.Application _app;
        private readonly ILogger _log;
        private ExcelCapabilities _capabilities;

        // Delegates are kept in fields so the COM event sinks are not garbage collected.
        private readonly Excel.AppEvents_SheetSelectionChangeEventHandler _onSelection;
        private readonly Excel.AppEvents_SheetActivateEventHandler _onSheetActivate;
        private readonly Excel.AppEvents_WorkbookActivateEventHandler _onWorkbookActivate;
        private readonly Excel.AppEvents_SheetChangeEventHandler _onSheetChange;
        private readonly AuditTracker _audit;

        public ExcelHost(Excel.Application app, ILogger log)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
            _log = log ?? NullLogger.Instance;
            _audit = new AuditTracker(_app, _log);
            _onSelection = (sh, target) => { _audit.OnSelection(sh, target); ContextChanged?.Invoke(this, EventArgs.Empty); };
            _onSheetActivate = sh => ContextChanged?.Invoke(this, EventArgs.Empty);
            _onWorkbookActivate = wb => ContextChanged?.Invoke(this, EventArgs.Empty);
            _onSheetChange = OnSheetChange;
            _app.SheetSelectionChange += _onSelection;
            _app.SheetActivate += _onSheetActivate;
            _app.WorkbookActivate += _onWorkbookActivate;
            _app.SheetChange += _onSheetChange;
        }

        public event EventHandler ContextChanged;
        public event EventHandler<string> SheetDataChanged;

        private void OnSheetChange(object sh, Excel.Range target)
        {
            _audit.OnChange(sh, target);
            try
            {
                if (sh is Excel.Worksheet ws)
                {
                    var wb = (Excel.Workbook)ws.Parent;
                    SheetDataChanged?.Invoke(this, wb.FullName + "|" + ws.Name);
                }
            }
            catch (Exception ex) { _log.Debug("SheetChange handler: " + ex.Message); }
        }

        public void Dispose()
        {
            try
            {
                _app.SheetSelectionChange -= _onSelection;
                _app.SheetActivate -= _onSheetActivate;
                _app.WorkbookActivate -= _onWorkbookActivate;
                _app.SheetChange -= _onSheetChange;
                _audit.Detach();
            }
            catch { /* Excel shutting down */ }
        }

        // ---- Context and capabilities ------------------------------------------------------------

        public WorkbookContext GetContext()
        {
            var ctx = new WorkbookContext();
            var wb = _app.ActiveWorkbook;
            if (wb == null) return ctx;
            ctx.HasWorkbook = true;
            ctx.WorkbookName = wb.Name;
            if (_app.ActiveSheet is Excel.Worksheet ws)
            {
                ctx.SheetName = ws.Name;
                ctx.SheetProtected = ws.ProtectContents;
                if (_app.Selection is Excel.Range sel)
                {
                    ctx.SelectionAddress = sel.Address[false, false];
                    ctx.SelectionCellCount = sel.CountLarge is double d ? (long)d : Convert.ToInt64(sel.CountLarge, CultureInfo.InvariantCulture);
                    try { ctx.TableName = sel.ListObject?.Name; } catch (COMException) { }
                }
                else ctx.SelectionAddress = "(not a cell selection)";
            }
            else
            {
                ctx.SheetName = "(chart sheet)";
                ctx.SelectionAddress = "-";
            }
            return ctx;
        }

        public ExcelCapabilities GetCapabilities()
        {
            if (_capabilities != null) return _capabilities;
            var caps = new ExcelCapabilities { Version = _app.Version, Build = _app.Build.ToString(CultureInfo.InvariantCulture), Is64Bit = Environment.Is64BitProcess };
            double version = double.TryParse(_app.Version, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : 16;
            bool probed = false;
            if (version >= 16)
            {
                try
                {
                    // Probe the calculation engine: unsupported functions evaluate to #NAME? (an Int32 error code).
                    if (Supports("REGEXTEST(\"a\",\"a\")")) caps.Level = ExcelVersionLevel.Microsoft365;
                    else if (Supports("VSTACK(1,2)")) caps.Level = ExcelVersionLevel.Excel2024;
                    else if (Supports("LET(x,1,x)")) caps.Level = ExcelVersionLevel.Excel2021;
                    else if (Supports("IFS(TRUE,1)")) caps.Level = ExcelVersionLevel.Excel2019;
                    else caps.Level = ExcelVersionLevel.Excel2016;
                    probed = true;
                }
                catch (Exception ex)
                {
                    _log.Debug("Capability probe failed (no workbook open?): " + ex.Message);
                    caps.Level = ExcelVersionLevel.Excel2016;
                }
            }
            else caps.Level = version >= 15 ? ExcelVersionLevel.Excel2013 : version >= 14 ? ExcelVersionLevel.Excel2010 : ExcelVersionLevel.Excel2007;

            if (probed || version < 16) _capabilities = caps;
            return caps;
        }

        private bool Supports(string expression)
        {
            object r = _app.Evaluate(expression);
            return !(r is int);
        }

        // ---- Data region detection ------------------------------------------------------------------

        public DataRegion ResolveDataRegion()
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook and select a cell inside your data first.");
            if (!(_app.ActiveSheet is Excel.Worksheet ws)) throw new UserFacingException("Select a worksheet (not a chart sheet) that contains your data.");
            if (!(_app.Selection is Excel.Range selection)) throw new UserFacingException("Select a cell inside your data. A shape or chart is currently selected.");

            using var com = new ComScope();
            Excel.Range block;
            string tableName = null;
            bool? tableHasHeader = null;

            if (com.Track(selection.Areas).Count > 1)
                throw new UserFacingException("Select one block of cells. Multiple separate areas are selected.");

            Excel.ListObject table = null;
            try { table = com.Track(selection.ListObject); } catch (COMException) { }
            if (table != null)
            {
                block = com.Track(table.Range);
                tableName = table.Name;
                tableHasHeader = table.ShowHeaders;
            }
            else if (CountCells(selection) == 1)
            {
                block = com.Track(selection.CurrentRegion);
                if (CountCells(block) == 1 && IsEmpty(block.Value2))
                    throw new UserFacingException("The selected cell is empty and not next to any data. Click a cell inside your data.");
            }
            else
            {
                var used = com.Track(ws.UsedRange);
                block = com.Track(_app.Intersect(selection, used)) ?? throw new UserFacingException("The selection does not contain any data.");
                block = TrimTrailingEmptyRows(block, com);
            }

            int rows = block.Rows.Count, cols = block.Columns.Count;
            if (cols > 2000) throw new UserFacingException($"The data block is {cols:N0} columns wide. Select the columns to analyze (at most 2,000).");
            if (rows < 2) throw new UserFacingException("The data block has only one row. Select a range with a header row and at least one data row.");

            var region = new DataRegion
            {
                WorkbookName = wb.Name,
                WorkbookFullName = wb.FullName,
                SheetName = ws.Name,
                FirstRow = block.Row,
                FirstColumn = block.Column,
                TotalRows = rows,
                ColumnCount = cols,
                TableName = tableName
            };
            region.HasHeader = tableHasHeader ?? DetectHeader(ws, region, com);
            return region;
        }

        private static long CountCells(Excel.Range r) => r.CountLarge is double d ? (long)d : Convert.ToInt64(r.CountLarge, CultureInfo.InvariantCulture);
        private static bool IsEmpty(object v) => v == null || v is string s && s.Length == 0;

        private Excel.Range TrimTrailingEmptyRows(Excel.Range block, ComScope com)
        {
            // Find the last row with any value inside the block, searching backwards from the top-left cell.
            var first = com.Track((Excel.Range)block.Cells[1, 1]);
            var last = com.Track(block.Find("*", first, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart,
                Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious, false));
            if (last == null) throw new UserFacingException("The selection does not contain any data.");
            int lastRow = last.Row - block.Row + 1;
            if (lastRow >= block.Rows.Count) return block;
            return com.Track(block.Resize[lastRow, block.Columns.Count]);
        }

        /// <summary>Header if the first row is mostly filled with text and is not just more of the same data.</summary>
        private static bool DetectHeader(Excel.Worksheet ws, DataRegion region, ComScope com)
        {
            var firstRow = com.Track(ws.Range[ExcelAddress.Range(region.FirstRow, region.FirstColumn, region.FirstRow, region.LastColumn)]);
            object raw = firstRow.Value2;
            var values = raw is object[,] arr ? Enumerable.Range(1, region.ColumnCount).Select(c => arr[1, c]).ToArray() : new[] { raw };
            int nonEmpty = values.Count(v => !IsEmpty(v));
            int text = values.Count(v => v is string s && s.Trim().Length > 0);
            if (nonEmpty == 0) return false;
            return text == nonEmpty && nonEmpty * 2 >= region.ColumnCount;
        }

        // ---- Bulk reading -----------------------------------------------------------------------------

        public async Task<DatasetSnapshot> ReadDatasetAsync(DataRegion region, int maxRows, IProgress<OperationProgress> progress, CancellationToken ct)
        {
            return await ReadCore(region, maxRows, progress, ct, yieldBetweenBlocks: true);
        }

        /// <summary>Synchronous variant used by the automation interface (no UI to keep responsive).</summary>
        public DatasetSnapshot ReadDataset(DataRegion region, int maxRows) =>
            ReadCore(region, maxRows, null, CancellationToken.None, yieldBetweenBlocks: false).GetAwaiter().GetResult();

        private async Task<DatasetSnapshot> ReadCore(DataRegion region, int maxRows, IProgress<OperationProgress> progress, CancellationToken ct, bool yieldBetweenBlocks)
        {
            using var com = new ComScope();
            var wb = com.Track(FindWorkbook(region));
            var ws = com.Track((Excel.Worksheet)wb.Worksheets[region.SheetName]);
            int cols = region.ColumnCount;
            int dataRows = Math.Max(0, region.DataRowCount);
            int toRead = Math.Min(dataRows, Math.Max(1, maxRows));
            bool truncated = toRead < dataRows;

            // Headers
            var headers = new string[cols];
            if (region.HasHeader)
            {
                var hr = com.Track(ws.Range[ExcelAddress.Range(region.FirstRow, region.FirstColumn, region.FirstRow, region.LastColumn)]);
                object hv = hr.Value2;
                for (int c = 0; c < cols; c++)
                {
                    object v = hv is object[,] ha ? ha[1, c + 1] : hv;
                    headers[c] = v == null ? string.Empty : Convert.ToString(v, CultureInfo.CurrentCulture).Trim();
                }
            }
            else
            {
                for (int c = 0; c < cols; c++) headers[c] = "Column " + ExcelAddress.ColumnLetter(region.FirstColumn + c);
            }

            // Number formats of the first data row decide whether numbers are dates.
            var formats = new string[cols];
            if (toRead > 0)
            {
                var fr = com.Track(ws.Range[ExcelAddress.Range(region.FirstDataRow, region.FirstColumn, region.FirstDataRow, region.LastColumn)]);
                for (int c = 0; c < cols; c++)
                {
                    var cell = (Excel.Range)fr.Cells[1, c + 1];
                    try { formats[c] = cell.NumberFormat as string; }
                    finally { Marshal.ReleaseComObject(cell); }
                }
            }

            var columns = new object[cols][];
            for (int c = 0; c < cols; c++) columns[c] = new object[toRead];

            // Read in blocks of roughly 500k cells so a single COM call never stalls Excel for long.
            int blockRows = Math.Max(500, 500_000 / Math.Max(1, cols));
            for (int start = 0; start < toRead; start += blockRows)
            {
                ct.ThrowIfCancellationRequested();
                int count = Math.Min(blockRows, toRead - start);
                int firstRow = region.FirstDataRow + start;
                var block = ws.Range[ExcelAddress.Range(firstRow, region.FirstColumn, firstRow + count - 1, region.LastColumn)];
                object value;
                try { value = block.Value2; }
                finally { Marshal.ReleaseComObject(block); }

                if (value is object[,] arr)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        var target = columns[c];
                        for (int r = 0; r < count; r++) target[start + r] = arr[r + 1, c + 1];
                    }
                }
                else columns[0][start] = value; // single cell

                progress?.Report(new OperationProgress($"Reading rows {start + count:N0} of {toRead:N0}", 100.0 * (start + count) / toRead));
                if (yieldBetweenBlocks) await Dispatcher.Yield(DispatcherPriority.Background);
            }

            return new DatasetSnapshot(region, headers, columns, formats, toRead, truncated);
        }

        private Excel.Workbook FindWorkbook(DataRegion region)
        {
            foreach (Excel.Workbook wb in _app.Workbooks)
            {
                if (string.Equals(wb.FullName, region.WorkbookFullName, StringComparison.OrdinalIgnoreCase)) return wb;
                Marshal.ReleaseComObject(wb);
            }
            throw new UserFacingException($"The workbook '{region.WorkbookName}' is no longer open. Analyze the data again.");
        }

        // ---- Cells and formulas ---------------------------------------------------------------------------

        public CellInfo GetActiveCell()
        {
            if (_app.ActiveWorkbook == null) throw new UserFacingException("Open a workbook first.");
            if (!(_app.ActiveSheet is Excel.Worksheet ws)) throw new UserFacingException("Select a cell on a worksheet.");
            var cell = _app.ActiveCell ?? throw new UserFacingException("Select a cell first.");
            var info = new CellInfo
            {
                SheetName = ws.Name,
                Address = cell.Address[false, false],
                HasFormula = cell.HasFormula is bool hf && hf,
                SheetProtected = ws.ProtectContents,
                IsLocked = !(cell.Locked is bool locked) || locked
            };
            object value = cell.Value2;
            if (info.HasFormula)
                info.Formula = LateBound.TryGet(cell, "Formula2", out var f2) && f2 is string s2 ? s2 : cell.Formula as string;
            info.IsEmpty = !info.HasFormula && IsEmpty(value);
            info.DisplayText = cell.Text as string;
            if (value is int err) info.ErrorText = ExcelErrors.ToText(err);
            return info;
        }

        public OperationResult InsertFormula(string formula, bool spills)
        {
            if (!(_app.ActiveSheet is Excel.Worksheet ws)) return OperationResult.Fail("Select a cell on a worksheet.");
            var cell = _app.ActiveCell;
            if (cell == null) return OperationResult.Fail("Select a cell first.");
            if (ws.ProtectContents && !(cell.Locked is bool l && !l))
                return OperationResult.Fail($"{ws.Name} is protected. Unprotect it before inserting formulas.");

            string address = cell.Address[false, false];
            using (new ExcelStateScope(_app))
            {
                // Formula2 keeps dynamic-array behaviour (no implicit @); older Excel falls back to Formula.
                if (!LateBound.TrySet(cell, "Formula2", formula))
                    cell.Formula = formula;
            }
            var result = OperationResult.Ok($"Inserted into {ws.Name}!{address}.", ws.Name, address);
            object v = cell.Value2;
            if (v is int err)
            {
                var text = ExcelErrors.ToText(err);
                result.Warnings.Add($"The formula currently returns {text}." +
                    (text == "#SPILL!" ? " Clear the cells below and to the right so the result can spill." : string.Empty));
            }
            else
            {
                result.Message += " Result: " + TextUtil.Truncate(cell.Text as string ?? Convert.ToString(v, CultureInfo.CurrentCulture), 60);
            }
            _log.Info($"Formula inserted at {ws.Name}!{address}.");
            return result;
        }

        // ---- PivotTables --------------------------------------------------------------------------------------

        public OperationResult CreatePivotTable(DataRegion source, PivotSpec spec)
        {
            var wb = FindWorkbook(source);
            return new PivotBuilder(_app, _log).Create(wb, source, spec);
        }

        public OperationResult CreateReport(DataRegion source, ReportDocument report, bool liveFormulas)
        {
            var wb = FindWorkbook(source);
            return new ReportWriter(_app, _log).Write(wb, report, liveFormulas);
        }

        public OperationResult CreateDashboard(DataRegion source, DashboardSpec spec)
        {
            var wb = FindWorkbook(source);
            return new DashboardBuilder(_app, _log).Create(wb, source, spec);
        }

        private DataOperations Ops => new DataOperations(_app, _log);

        public OperationResult ApplyCleaning(CleaningPlan plan) => Ops.ApplyCleaning(FindWorkbook(plan.Region), plan);

        public OperationResult SelectBlankCells(DataRegion region) => Ops.SelectBlankCells(FindWorkbook(region), region);

        public IReadOnlyList<string> GetSheetNames()
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return Ops.WorksheetNames(wb);
        }

        public SourceTable ReadSheetTable(string sheetName)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            var ws = (Excel.Worksheet)wb.Worksheets[sheetName];
            try { return Ops.ReadSheetTable(ws, sheetName); }
            finally { Marshal.ReleaseComObject(ws); }
        }

        public SourceTable ReadFileTable(string path) => Ops.ReadFileTable(path);

        public OperationResult WriteCombined(CombinedTable table, string sheetTitle)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return Ops.WriteCombined(wb, table, sheetTitle);
        }

        public OperationResult WriteReconciliation(ReconResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new ReconWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteAging(AgingResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new AgingWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteExtraction(ExtractResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new ExtractWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteBankReco(BankMatchResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new BankRecoWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteGstReco(GstResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new GstRecoWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteBudget(BudgetResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new BudgetWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteForecast(ForecastResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new ForecastWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WriteFilter(FilterResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new FilterWriter(_app, _log).Write(wb, result);
        }

        public List<SheetFormatLine> FormatSheets(IList<string> sheetNames, StandardFormat format) => new StandardFormatter(_app, _log).FormatSheets(sheetNames, format);

        public List<SheetFormatLine> FormatFile(string path, string outputPath, StandardFormat format) => new StandardFormatter(_app, _log).FormatFile(path, outputPath, format);

        public OperationResult WritePayroll(PayrollResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new PayrollWriter(_app, _log).Write(wb, result);
        }

        public OperationResult WritePdfTable(PdfTable table)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new PdfImportWriter(_app, _log).Write(wb, table);
        }

        public AuditStatus GetAudit(int max) => _audit.Status(_app.ActiveWorkbook, max);

        public OperationResult SetAudit(bool on) => _audit.SetTracking(_app.ActiveWorkbook, on);

        public OperationResult AuditReport() => _audit.Report(_app.ActiveWorkbook);

        public OperationResult ClearAudit() => _audit.Clear(_app.ActiveWorkbook);

        public OperationResult WriteLookup(object lookupResult)
        {
            var r = (Cleaning.LookupResult)lookupResult;
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            var ex = new ExtractResult
            {
                Spec = new ExtractSpec { Target = ExtractTarget.Columns, ReplaceExisting = r.Spec.ReplaceExisting },
                Source = r.Target, Fields = r.Fields, Values = r.Values, Found = r.Fields.Select(f => r.Matched).ToArray(), RowsWithText = r.RowsChecked
            };
            var op = new ExtractWriter(_app, _log).Write(wb, ex);
            if (!op.Success) return op;
            var ok = OperationResult.Ok($"Added {string.Join(", ", r.Fields.Select(f => f.Name))} from {r.Spec.SourceName} to {r.Spec.TargetName}" + (r.Spec.Formulas ? " as XLOOKUP formulas" : string.Empty)
                + $": {r.Matched:N0} of {r.RowsChecked:N0} row(s) matched.", op.SheetName, op.Address);
            ok.Warnings.AddRange(op.Warnings.Where(w => w.StartsWith("Replaced", StringComparison.Ordinal)));
            ok.Warnings.AddRange(r.Warnings);
            return ok;
        }

        public OperationResult WriteCompare(object compareResult)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new ReportSheetWriter(_app, _log).WriteCompare(wb, (Cleaning.CompareResult)compareResult);
        }

        public OperationResult WriteStock(object stockResult)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new ReportSheetWriter(_app, _log).WriteStock(wb, (Cleaning.StockResult)stockResult);
        }

        public RecoTargetState ReadRecoTarget(string sheetName)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new RuleRecoWriter(_app, _log).ReadTarget(wb, sheetName);
        }

        public OperationResult WriteRuleReco(RuleRecoResult result)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new RuleRecoWriter(_app, _log).Write(wb, result);
        }

        public HashSet<int> GetHiddenRows(string sheetName, int firstRow, int lastRow)
        {
            var hidden = new HashSet<int>();
            if (lastRow < firstRow) return hidden;
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            using var com = new ComScope();
            var ws = com.Track(SheetLookup.Find(wb, sheetName) ?? throw new UserFacingException($"The sheet \"{sheetName}\" was not found."));
            var column = com.Track(ws.Range[ExcelAddress.Range(firstRow, 1, lastRow, 1)]);
            Excel.Range visible = null;
            try { visible = com.Track(column.SpecialCells(Excel.XlCellType.xlCellTypeVisible)); }
            catch (COMException) { } // no visible cells
            var shown = new bool[lastRow - firstRow + 1];
            if (visible != null)
            {
                var areas = com.Track(visible.Areas);
                for (int i = 1; i <= areas.Count; i++)
                {
                    var area = com.Track(areas[i]);
                    int top = area.Row, count = area.Rows.Count;
                    for (int r = top; r < top + count; r++) if (r >= firstRow && r <= lastRow) shown[r - firstRow] = true;
                }
            }
            for (int i = 0; i < shown.Length; i++) if (!shown[i]) hidden.Add(firstRow + i);
            return hidden;
        }

        public ISplitWriter BeginSplit(SplitPlan plan)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            return new SplitWriter(_app, _log, wb, plan);
        }

        public string DescribeFormatTarget(FormatScope scope) => new FormatOperations(_app, _log).Describe(scope);

        public OperationResult AutoFormat(AutoFormatOptions options) => new FormatOperations(_app, _log).Apply(options);

        public OperationResult FormatAsTable(DataRegion region, IReadOnlyDictionary<int, string> columnFormats) =>
            Ops.FormatAsTable(FindWorkbook(region), region, columnFormats);

        public OperationResult ExportActiveSheet(ExportFormat format, string path) => Ops.Export(format, path);

        public IReadOnlyList<PivotInfo> GetPivotTables()
        {
            var list = new List<PivotInfo>();
            var wb = _app.ActiveWorkbook;
            if (wb == null) return list;
            using var com = new ComScope();
            foreach (var sheetObj in com.Track(wb.Worksheets))
            {
                var ws = com.Track((Excel.Worksheet)sheetObj);
                var pts = com.Track((Excel.PivotTables)ws.PivotTables());
                for (int i = 1; i <= pts.Count; i++)
                {
                    var pt = com.Track(pts.Item(i));
                    var info = new PivotInfo { WorkbookName = wb.Name, SheetName = ws.Name, Name = pt.Name };
                    try { info.SourceDescription = Convert.ToString(pt.SourceData, CultureInfo.InvariantCulture); } catch (COMException) { info.SourceDescription = "external or data model"; }
                    try { info.RefreshDate = pt.RefreshDate; } catch (COMException) { }
                    try { info.Location = com.Track(pt.TableRange2).Address[false, false]; } catch (COMException) { }
                    list.Add(info);
                }
            }
            return list;
        }

        public OperationResult RefreshPivotTable(PivotInfo pivot)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            using var com = new ComScope();
            var ws = com.Track((Excel.Worksheet)wb.Worksheets[pivot.SheetName]);
            if (ws.ProtectContents) return OperationResult.Fail($"{ws.Name} is protected, so its PivotTable cannot be refreshed.");
            var pt = com.Track((Excel.PivotTable)ws.PivotTables(pivot.Name));
            using (new ExcelStateScope(_app)) pt.RefreshTable();
            return OperationResult.Ok($"Refreshed {pivot.Name} on {pivot.SheetName}.");
        }

        public OperationResult RefreshAllPivotTables()
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            using var com = new ComScope();
            int refreshed = 0;
            var warnings = new List<string>();
            var seenCaches = new HashSet<int>();
            using (new ExcelStateScope(_app))
            {
                foreach (var sheetObj in com.Track(wb.Worksheets))
                {
                    var ws = com.Track((Excel.Worksheet)sheetObj);
                    var pts = com.Track((Excel.PivotTables)ws.PivotTables());
                    for (int i = 1; i <= pts.Count; i++)
                    {
                        var pt = com.Track(pts.Item(i));
                        if (ws.ProtectContents) { warnings.Add($"{pt.Name} on protected sheet {ws.Name} was skipped."); continue; }
                        try
                        {
                            int cacheIndex = pt.CacheIndex;
                            if (seenCaches.Add(cacheIndex)) com.Track(pt.PivotCache()).Refresh();
                            refreshed++;
                        }
                        catch (COMException ex) { warnings.Add($"{pt.Name} on {ws.Name} could not be refreshed: {ex.Message}"); }
                    }
                }
            }
            if (refreshed == 0 && warnings.Count == 0) return OperationResult.Ok("This workbook has no PivotTables to refresh.");
            var r = OperationResult.Ok($"Refreshed {refreshed} PivotTable(s) using {seenCaches.Count} data cache(s).");
            r.Warnings.AddRange(warnings);
            return r;
        }

        public void GoTo(string sheetName, string address)
        {
            var wb = _app.ActiveWorkbook ?? throw new UserFacingException("Open a workbook first.");
            using var com = new ComScope();
            var ws = com.Track((Excel.Worksheet)wb.Worksheets[sheetName]);
            ws.Activate();
            com.Track(ws.Range[address]).Select();
        }
    }
}
