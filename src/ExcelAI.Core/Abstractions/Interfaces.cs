using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using ExcelAI.Core.Models;

namespace ExcelAI.Core.Abstractions
{
    /// <summary>
    /// The only gateway between business logic/UI and Excel. Implemented with COM interop in ExcelAI.AddIn.
    /// All members must be called on Excel's main (UI) thread.
    /// </summary>
    public interface IExcelHost
    {
        /// <summary>Raised (on the UI thread) when the active workbook, sheet or selection changes.</summary>
        event EventHandler ContextChanged;

        /// <summary>Raised when cells change on a sheet; argument is "workbookFullName|sheetName".</summary>
        event EventHandler<string> SheetDataChanged;

        WorkbookContext GetContext();
        ExcelCapabilities GetCapabilities();

        /// <summary>Works out the data block to analyze from the current selection (selection, table or current region).</summary>
        DataRegion ResolveDataRegion();

        /// <summary>Reads the region in bulk blocks; yields to the UI between blocks and honours cancellation.</summary>
        Task<DatasetSnapshot> ReadDatasetAsync(DataRegion region, int maxRows, IProgress<OperationProgress> progress, CancellationToken cancellationToken);

        CellInfo GetActiveCell();

        /// <summary>Writes a formula to the active cell. Callers must confirm overwrites first.</summary>
        OperationResult InsertFormula(string formula, bool spills);

        /// <summary>Creates a native PivotTable (and optional PivotChart) on a new worksheet.</summary>
        OperationResult CreatePivotTable(DataRegion source, PivotSpec spec);

        /// <summary>Writes a report to a new worksheet, as live formulas or as values.</summary>
        OperationResult CreateReport(DataRegion source, ReportDocument report, bool liveFormulas);

        /// <summary>Builds an interactive dashboard (pivots, PivotCharts, KPI cards, slicers) on a new worksheet.</summary>
        OperationResult CreateDashboard(DataRegion source, DashboardSpec spec);

        /// <summary>Applies a confirmed cleaning plan to the source range (formula cells are never changed).</summary>
        OperationResult ApplyCleaning(CleaningPlan plan);

        /// <summary>Selects the empty cells inside the data rows of a region.</summary>
        OperationResult SelectBlankCells(DataRegion region);

        IReadOnlyList<string> GetSheetNames();

        /// <summary>Reads the table on a worksheet of the active workbook (header = first row with two or more values).</summary>
        SourceTable ReadSheetTable(string sheetName);

        /// <summary>Opens a workbook or CSV read-only and hidden, reads its first worksheet's table and closes it.</summary>
        SourceTable ReadFileTable(string path);

        /// <summary>Writes combined data to a new worksheet of the active workbook.</summary>
        OperationResult WriteCombined(CombinedTable table, string sheetTitle);

        /// <summary>Writes a reconciliation (summaries and record details) to a new worksheet of the active workbook.</summary>
        OperationResult WriteReconciliation(ReconResult result);

        /// <summary>Reads the sheet that collects rule-matched records (if it exists) and the record log kept in the workbook.</summary>
        RecoTargetState ReadRecoTarget(string sheetName);

        /// <summary>Appends the new rule-matched records to the target sheet (created when missing) and logs them.</summary>
        OperationResult WriteRuleReco(RuleRecoResult result);

        /// <summary>Worksheet rows (between the given rows) hidden by a filter or by hand.</summary>
        HashSet<int> GetHiddenRows(string sheetName, int firstRow, int lastRow);

        /// <summary>Starts a column split; the writer creates one sheet or file per group.</summary>
        ISplitWriter BeginSplit(SplitPlan plan);

        /// <summary>Writes an aging analysis (bucket summary, group-wise aging, records with days overdue) to a new worksheet.</summary>
        OperationResult WriteAging(AgingResult result);

        /// <summary>Writes extracted values as new columns next to the data, or to a new sheet with a copy of the data.</summary>
        OperationResult WriteExtraction(ExtractResult result);

        /// <summary>Writes an amount-and-date (bank) reconciliation to a new worksheet.</summary>
        OperationResult WriteBankReco(BankMatchResult result);

        /// <summary>Writes a GST reconciliation (books vs GSTR-2B) to a new worksheet.</summary>
        OperationResult WriteGstReco(GstResult result);

        /// <summary>Writes budget vs actual (variance per group, chart, month-wise) to a new worksheet.</summary>
        OperationResult WriteBudget(BudgetResult result);
        /// <summary>Writes a forecast (summary, methods compared, history and forecast with a chart, per-group tables) to a new sheet.</summary>
        OperationResult WriteForecast(ForecastResult result);

        /// <summary>Copies the records that meet a filter to a new sheet, or marks them Yes/No in a new column.</summary>
        OperationResult WriteFilter(FilterResult result);

        /// <summary>Applies the standard format to sheets of the active workbook.</summary>
        List<SheetFormatLine> FormatSheets(IList<string> sheetNames, StandardFormat format);

        /// <summary>Opens a workbook file, applies the standard format to its sheets and saves it to <paramref name="outputPath"/> (null = over the original).</summary>
        List<SheetFormatLine> FormatFile(string path, string outputPath, StandardFormat format);

        /// <summary>Writes the payroll register and the statutory summary to a new worksheet.</summary>
        OperationResult WritePayroll(PayrollResult result);

        /// <summary>Writes a table read from a PDF to a new worksheet.</summary>
        OperationResult WritePdfTable(PdfTable table);

        /// <summary>Audit trail of the active workbook: tracking on/off, number of changes and the latest entries.</summary>
        AuditStatus GetAudit(int max);

        /// <summary>Switches change tracking on or off for the active workbook (the log is a very hidden sheet in it).</summary>
        OperationResult SetAudit(bool on);

        /// <summary>Copies the audit log to a visible report sheet.</summary>
        OperationResult AuditReport();

        /// <summary>Deletes the recorded changes of the active workbook.</summary>
        OperationResult ClearAudit();

        /// <summary>Writes looked-up values (or formulas) as new columns next to the target data.</summary>
        OperationResult WriteLookup(object lookupResult);

        /// <summary>Writes a comparison of several sheets / files to a new worksheet.</summary>
        OperationResult WriteCompare(object compareResult);

        /// <summary>Writes a stock check (book vs physical) to a new worksheet.</summary>
        OperationResult WriteStock(object stockResult);

        /// <summary>Describes the cells auto formatting would change (for the preview).</summary>
        string DescribeFormatTarget(FormatScope scope);

        /// <summary>Fits column widths and row heights and applies borders to the selection or the whole active sheet.</summary>
        OperationResult AutoFormat(AutoFormatOptions options);

        /// <summary>Formats a data range as an Excel Table with column number formats (keys are 0-based column indexes).</summary>
        OperationResult FormatAsTable(DataRegion region, IReadOnlyDictionary<int, string> columnFormats);

        /// <summary>Exports the active worksheet.</summary>
        OperationResult ExportActiveSheet(ExportFormat format, string path);

        IReadOnlyList<PivotInfo> GetPivotTables();
        OperationResult RefreshPivotTable(PivotInfo pivot);
        OperationResult RefreshAllPivotTables();

        /// <summary>Selects a sheet/range so the user can see something the assistant found.</summary>
        void GoTo(string sheetName, string address);
    }

    /// <summary>Rule contract for the recommendation engine. Rules must be pure functions of the profile.</summary>
    public interface IRecommendationRule
    {
        string Id { get; }
        string DisplayName { get; }
        string Description { get; }
        IEnumerable<Recommendation> Evaluate(DatasetProfile profile, RecommendationContext context);
    }

    public sealed class RecommendationContext
    {
        public ExcelCapabilities Capabilities { get; set; } = ExcelCapabilities.ForLevel(ExcelVersionLevel.Excel2016);
        /// <summary>Sheet that will receive inserted formulas (to decide whether references need a sheet prefix).</summary>
        public string TargetSheet { get; set; }
    }

    public interface ISettingsStore
    {
        string Get(string key, string defaultValue = null);
        void Set(string key, string value);
        IReadOnlyDictionary<string, string> GetAll(string prefix);
    }

    public sealed class HistoryEntry
    {
        public long Id { get; set; }
        public DateTime Timestamp { get; set; }
        public string Kind { get; set; }
        public string Title { get; set; }
        public string Detail { get; set; }
        public string Workbook { get; set; }
        public string Sheet { get; set; }
        public bool Success { get; set; }
        public string Display => $"{Timestamp:dd MMM HH:mm}  {Title}";
    }

    /// <summary>Stores metadata about analyses and operations. Never stores workbook cell values.</summary>
    public interface IHistoryStore
    {
        void Add(HistoryEntry entry);
        IReadOnlyList<HistoryEntry> GetRecent(int count, string kind = null);
        void Clear();
    }

    public sealed class SavedFormula
    {
        public long Id { get; set; }
        public DateTime Timestamp { get; set; }
        public string Request { get; set; }
        public string Formula { get; set; }
        public string Title { get; set; }
    }

    public interface IFormulaLibraryStore
    {
        IReadOnlyList<FunctionInfo> GetFunctions();
        void SaveFormula(SavedFormula formula);
        IReadOnlyList<SavedFormula> GetSavedFormulas(int count);
    }
}
