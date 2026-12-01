using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Threading;
using ExcelAI.AddIn.Interop;
using ExcelAI.AddIn.Ribbon;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;
using ExcelAI.Storage;
using ExcelAI.UI;
using ExcelAI.UI.ViewModels;

namespace ExcelAI.AddIn
{
    public partial class ThisAddIn
    {
        private readonly AssistantRibbon _ribbon = new AssistantRibbon();
        private ExcelHost _host;
        private ILogger _log = NullLogger.Instance;

        internal AssistantServices Services { get; private set; }
        internal TaskPaneManager Panes { get; private set; }
        internal ExcelHost Host => _host;

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                _log = new FileLogger(AppPaths.LogDirectory);
                _log.Info($"Excel AI Assistant {GetType().Assembly.GetName().Version} starting in Excel {Application.Version} ({(Environment.Is64BitProcess ? "64" : "32")}-bit).");
                AppDomain.CurrentDomain.UnhandledException += (s, a) => _log.Error("Unhandled exception.", a.ExceptionObject as Exception);
                Dispatcher.CurrentDispatcher.UnhandledException += OnDispatcherException;

                CreateStores(out var settings, out var history, out var formulaStore);
                _host = new ExcelHost(Application, _log);
                Services = new AssistantServices(_host, settings, history, formulaStore, _log);
                var shell = new ShellViewModel(Services);
                Panes = new TaskPaneManager(this, shell, _log);
                Panes.VisibilityChanged += (s, a) => _ribbon.Invalidate();
                _ribbon.Panes = Panes;
                _ribbon.Log = _log;
            }
            catch (Exception ex)
            {
                // Never let a start-up failure take Excel down; the ribbon reports the problem when used.
                _log.Error("Start-up failed.", ex);
            }
        }

        /// <summary>SQLite stores, with in-memory fallbacks so the assistant still works if the database cannot be opened.</summary>
        private void CreateStores(out ISettingsStore settings, out IHistoryStore history, out IFormulaLibraryStore formulas)
        {
            try
            {
                var db = new SqliteDatabase(AppPaths.DatabasePath, _log);
                var s = new SqliteSettingsStore(db);
                var f = new SqliteFormulaLibraryStore(db);
                var builtIn = FunctionLibrary.LoadEmbedded();
                f.SeedBuiltIn(builtIn, $"{GetType().Assembly.GetName().Version}-{builtIn.Count}", s);
                settings = s;
                history = new SqliteHistoryStore(db);
                formulas = f;
            }
            catch (Exception ex)
            {
                _log.Error("The local database could not be opened; settings and history will not be saved this session.", ex);
                settings = new MemorySettingsStore();
                history = new MemoryHistoryStore();
                formulas = new MemoryFormulaStore();
            }
        }

        private void OnDispatcherException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            _log.Error("Unhandled UI exception.", e.Exception);
            Panes?.Shell.ShowBanner(BannerKind.Error, "Unexpected error: " + e.Exception.Message + " Details were written to the log file.");
            e.Handled = true; // keep Excel alive
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            _log.Info("Excel AI Assistant shutting down.");
            _host?.Dispose();
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject() => _ribbon;

        /// <summary>Exposes a small automation surface to scripts (used by the Excel integration tests).</summary>
        protected override object RequestComAddInAutomationService() => new AutomationService(this);

        #region VSTO generated code

        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }

        #endregion
    }

    internal sealed class MemorySettingsStore : ISettingsStore
    {
        private readonly Dictionary<string, string> _values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public string Get(string key, string defaultValue = null) => _values.TryGetValue(key, out var v) && v != null ? v : defaultValue;
        public void Set(string key, string value) => _values[key] = value;
        public IReadOnlyDictionary<string, string> GetAll(string prefix) =>
            _values.Where(kv => kv.Key.StartsWith(prefix ?? string.Empty, StringComparison.OrdinalIgnoreCase)).ToDictionary(kv => kv.Key, kv => kv.Value);
    }

    internal sealed class MemoryHistoryStore : IHistoryStore
    {
        private readonly List<HistoryEntry> _items = new List<HistoryEntry>();
        public void Add(HistoryEntry entry) => _items.Insert(0, entry);
        public IReadOnlyList<HistoryEntry> GetRecent(int count, string kind = null) => _items.Where(i => kind == null || i.Kind == kind).Take(count).ToList();
        public void Clear() => _items.Clear();
    }

    internal sealed class MemoryFormulaStore : IFormulaLibraryStore
    {
        private readonly List<SavedFormula> _saved = new List<SavedFormula>();
        public IReadOnlyList<FunctionInfo> GetFunctions() => FunctionLibrary.LoadEmbedded();
        public void SaveFormula(SavedFormula formula) => _saved.Insert(0, formula);
        public IReadOnlyList<SavedFormula> GetSavedFormulas(int count) => _saved.Take(count).ToList();
    }
}
