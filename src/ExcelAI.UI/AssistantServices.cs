using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;
using ExcelAI.Pivot;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI
{
    /// <summary>
    /// Composition root for the assistant. Built once per Excel session by the add-in and shared by every task pane.
    /// </summary>
    public sealed class AssistantServices
    {
        public AssistantServices(IExcelHost host, ISettingsStore settings, IHistoryStore history, IFormulaLibraryStore formulaStore,
            ILogger log, IDialogService dialogs = null)
        {
            Host = host ?? throw new ArgumentNullException(nameof(host));
            Settings = settings ?? throw new ArgumentNullException(nameof(settings));
            History = history ?? throw new ArgumentNullException(nameof(history));
            FormulaStore = formulaStore;
            Log = log ?? NullLogger.Instance;
            Dialogs = dialogs ?? new MessageBoxDialogService();

            IReadOnlyList<FunctionInfo> functions = null;
            try { functions = formulaStore?.GetFunctions(); }
            catch (Exception ex) { Log.Warn("Formula library could not be read from the database; using the built-in copy.", ex); }
            Functions = functions != null && functions.Count > 0 ? new FunctionLibrary(functions) : FunctionLibrary.BuiltIn;

            Profiler = new DatasetProfiler();
            Recommendations = new RecommendationEngine(
                PivotRules.All().Concat(new IRecommendationRule[] { new FormulaRecommendationRule(), new Reports.ReportRecommendationRule(), new Dashboard.DashboardRecommendationRule() }), settings, log);
            Reports = new Reports.ReportBuilder();
            Generator = new FormulaGenerator();
            Validator = new FormulaValidator(Functions);
            Explainer = new FormulaExplainer(Functions);
            Cache = new AnalysisCache();
            Host.SheetDataChanged += (s, key) => Cache.InvalidateSheet(key);
        }

        public IExcelHost Host { get; }
        public ISettingsStore Settings { get; }
        public IHistoryStore History { get; }
        public IFormulaLibraryStore FormulaStore { get; }
        public ILogger Log { get; }
        public IDialogService Dialogs { get; }
        public FunctionLibrary Functions { get; }
        public DatasetProfiler Profiler { get; }
        public RecommendationEngine Recommendations { get; }
        public FormulaGenerator Generator { get; }
        public FormulaValidator Validator { get; }
        public FormulaExplainer Explainer { get; }
        public AnalysisCache Cache { get; }
        public Reports.ReportBuilder Reports { get; }

        public int MaxRowsToAnalyze
        {
            get
            {
                int fallback = Environment.Is64BitProcess ? 1_048_576 : 300_000;
                return int.TryParse(Settings.Get(SettingKeys.MaxRowsToAnalyze), out int n) && n > 0 ? n : fallback;
            }
        }

        /// <summary>Capabilities of the running Excel, unless the user forced a target version in Settings.</summary>
        public ExcelCapabilities Capabilities
        {
            get
            {
                var detected = Host.GetCapabilities();
                var overrideValue = Settings.Get(SettingKeys.VersionOverride);
                if (!string.IsNullOrEmpty(overrideValue) && Enum.TryParse(overrideValue, out ExcelVersionLevel level))
                    return new ExcelCapabilities { Level = level, Version = detected.Version, Build = detected.Build, Is64Bit = detected.Is64Bit };
                return detected;
            }
        }

        public void Record(string kind, string title, string detail, bool success, WorkbookContext ctx = null)
        {
            try
            {
                History.Add(new HistoryEntry
                {
                    Timestamp = DateTime.Now, Kind = kind, Title = title, Detail = detail, Success = success,
                    Workbook = ctx?.WorkbookName, Sheet = ctx?.SheetName
                });
            }
            catch (Exception ex) { Log.Warn("Could not write history.", ex); }
        }
    }
}
