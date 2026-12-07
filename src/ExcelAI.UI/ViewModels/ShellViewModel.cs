using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public enum Page { Home, Data, Chat, Formulas, PivotTables, Reports, Dashboard, Clean, Reconcile, Split, Aging, Extract, Budget, Forecast, Filter, Format, Payroll, Email, Pdf, Lookup, Compare, Stock, Audit, Automate, Sop, Settings }

    public enum BannerKind { Info, Success, Warning, Error }

    /// <summary>Root view model: navigation, the shared analysis workspace, busy/progress state and messages.</summary>
    public sealed class ShellViewModel : ObservableObject
    {
        private readonly DispatcherTimer _contextTimer;
        private Page _page = Page.Home;
        private bool _isBusy;
        private string _busyText;
        private double _progress;
        private bool _progressKnown;
        private CancellationTokenSource _cts;
        private string _bannerText;
        private BannerKind _bannerKind;
        private WorkbookContext _context = new WorkbookContext();
        private DatasetProfile _profile;
        private IReadOnlyList<Recommendation> _recommendations = Array.Empty<Recommendation>();

        public ShellViewModel(AssistantServices services)
        {
            Services = services;
            Home = new HomeViewModel(this);
            Data = new AnalysisViewModel(this);
            Formulas = new FormulaViewModel(this);
            PivotTables = new PivotViewModel(this);
            Reports = new ReportsViewModel(this);
            Dashboard = new DashboardViewModel(this);
            Clean = new CleaningViewModel(this);
            Reconcile = new ReconcileViewModel(this);
            Split = new SplitViewModel(this);
            Aging = new AgingViewModel(this);
            Extract = new ExtractViewModel(this);
            Budget = new BudgetViewModel(this);
            Forecast = new ForecastViewModel(this);
            Filter = new FilterViewModel(this);
            Format = new FormatSheetsViewModel(this);
            Payroll = new PayrollViewModel(this);
            Lookup = new LookupViewModel(this);
            Compare = new CompareViewModel(this);
            Stock = new StockViewModel(this);
            Audit = new AuditViewModel(this);
            Sop = new SopViewModel(this);
            Email = new EmailViewModel(this);
            Pdf = new PdfImportViewModel(this);
            Automate = new AutomateViewModel(this);
            Chat = new ChatViewModel(this);
            Settings = new SettingsViewModel(this);

            NavigateCommand = new RelayCommand(p => { if (p is Page pg) Navigate(pg); else if (Enum.TryParse(p?.ToString(), out Page parsed)) Navigate(parsed); });
            CancelCommand = new RelayCommand(() => _cts?.Cancel(), () => IsBusy && _cts != null);
            DismissBannerCommand = new RelayCommand(() => BannerText = null);

            // Selection changes arrive in bursts; refresh the context label at most every 300 ms.
            _contextTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(300) };
            _contextTimer.Tick += (s, e) => { _contextTimer.Stop(); RefreshContext(); };
            services.Host.ContextChanged += (s, e) => { _contextTimer.Stop(); _contextTimer.Start(); };
            AnalysisChanged += (s, e) => { if (_page == Page.Home) Home.Refresh(); };
            Home.Refresh();
        }

        public AssistantServices Services { get; }

        // ---- Sheets of other files ---------------------------------------------------------------------------
        public const string FileSuffix = " (file)";
        private readonly System.Collections.Generic.Dictionary<string, string> _files = new System.Collections.Generic.Dictionary<string, string>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>Asks for an Excel / CSV file and returns the name it is listed under ("Books.xlsx (file)"), or null.</summary>
        public string AddFile()
        {
            var picked = Services.Dialogs.OpenFiles("Choose an Excel or CSV file (its first sheet is read)", "Excel and CSV files (*.xlsx;*.xlsm;*.xls;*.csv)|*.xlsx;*.xlsm;*.xls;*.csv");
            if (picked == null || picked.Length == 0) return null;
            string name = System.IO.Path.GetFileName(picked[0]) + FileSuffix;
            _files[name] = picked[0];
            return name;
        }

        /// <summary>The files added in this session, listed after the workbook's sheets.</summary>
        public System.Collections.Generic.IEnumerable<string> FileNames => _files.Keys;

        public bool IsFile(string name) => name != null && _files.ContainsKey(name);

        /// <summary>Reads a sheet of the active workbook, or the first sheet of an added file.</summary>
        public Core.Models.SourceTable ReadTable(string name)
        {
            if (name != null && _files.TryGetValue(name, out var path))
            {
                var t = Services.Host.ReadFileTable(path);
                t.Name = name.EndsWith(FileSuffix, System.StringComparison.Ordinal) ? name.Substring(0, name.Length - FileSuffix.Length) : name;
                return t;
            }
            return Services.Host.ReadSheetTable(name);
        }
        public HomeViewModel Home { get; }
        public AnalysisViewModel Data { get; }
        public FormulaViewModel Formulas { get; }
        public PivotViewModel PivotTables { get; }
        public ReportsViewModel Reports { get; }
        public DashboardViewModel Dashboard { get; }
        public CleaningViewModel Clean { get; }
        public ReconcileViewModel Reconcile { get; }
        public SplitViewModel Split { get; }
        public AgingViewModel Aging { get; }
        public ExtractViewModel Extract { get; }
        public BudgetViewModel Budget { get; }
        public ForecastViewModel Forecast { get; }
        public FilterViewModel Filter { get; }
        public FormatSheetsViewModel Format { get; }
        public PayrollViewModel Payroll { get; }
        public LookupViewModel Lookup { get; }
        public CompareViewModel Compare { get; }
        public StockViewModel Stock { get; }
        public AuditViewModel Audit { get; }
        public SopViewModel Sop { get; }
        public EmailViewModel Email { get; }
        public PdfImportViewModel Pdf { get; }
        public AutomateViewModel Automate { get; }
        public ChatViewModel Chat { get; }
        public SettingsViewModel Settings { get; }

        public ICommand NavigateCommand { get; }
        public ICommand CancelCommand { get; }
        public ICommand DismissBannerCommand { get; }

        public Page CurrentPage
        {
            get => _page;
            set
            {
                if (Set(ref _page, value))
                {
                    OnPropertyChanged(nameof(CurrentViewModel));
                    OnPropertyChanged(nameof(PageTitle));
                    if (value == Page.Home) Home.Refresh();
                    if (value == Page.PivotTables) PivotTables.RefreshExisting();
                    if (value == Page.Settings) Settings.Load();
                    if (value == Page.Automate) Automate.LoadSheets();
                    if (value == Page.Reconcile) Reconcile.LoadSheets();
                    if (value == Page.Split) Split.LoadSheets();
                    if (value == Page.Aging) Aging.LoadSheets();
                    if (value == Page.Extract) Extract.LoadSheets();
                    if (value == Page.Budget) Budget.LoadSheets();
                    if (value == Page.Forecast) Forecast.LoadSheets();
                    if (value == Page.Filter) Filter.LoadSheets();
                    if (value == Page.Format) Format.LoadSheets();
                    if (value == Page.Payroll) Payroll.LoadSheets();
                    if (value == Page.Lookup) Lookup.LoadSheets();
                    if (value == Page.Compare) Compare.LoadSheets();
                    if (value == Page.Stock) Stock.LoadSheets();
                    if (value == Page.Audit) Audit.Refresh();
                    if (value == Page.Email) Email.LoadSheets();
                }
            }
        }

        public object CurrentViewModel => _page switch
        {
            Page.Home => Home,
            Page.Data => Data,
            Page.Formulas => Formulas,
            Page.PivotTables => PivotTables,
            Page.Reports => Reports,
            Page.Dashboard => Dashboard,
            Page.Clean => Clean,
            Page.Reconcile => Reconcile,
            Page.Split => Split,
            Page.Aging => Aging,
            Page.Extract => Extract,
            Page.Budget => Budget,
            Page.Forecast => Forecast,
            Page.Filter => Filter,
            Page.Format => Format,
            Page.Payroll => Payroll,
            Page.Lookup => Lookup,
            Page.Compare => Compare,
            Page.Stock => Stock,
            Page.Audit => Audit,
            Page.Sop => Sop,
            Page.Email => Email,
            Page.Pdf => Pdf,
            Page.Automate => Automate,
            Page.Chat => Chat,
            Page.Settings => Settings,
            _ => Home
        };

        public string PageTitle => _page switch
        {
            Page.Data => "Dataset analysis",
            Page.Formulas => "Formula assistant",
            Page.PivotTables => "PivotTable assistant",
            Page.Reports => "Report assistant",
            Page.Dashboard => "Dashboard builder",
            Page.Clean => "Data cleaning",
            Page.Reconcile => "Reconciliation",
            Page.Split => "Column split",
            Page.Aging => "Aging analysis",
            Page.Extract => "Text extraction",
            Page.Budget => "Budget vs actual",
            Page.Forecast => "Forecast",
            Page.Filter => "Filter records",
            Page.Format => "Format many sheets",
            Page.Payroll => "Payroll",
            Page.Lookup => "Lookup",
            Page.Compare => "Compare sources",
            Page.Stock => "Stock check",
            Page.Audit => "Audit trail",
            Page.Sop => "SOP - how to use each tool",
            Page.Email => "Email reports",
            Page.Pdf => "PDF import",
            Page.Automate => "Automation",
            Page.Chat => "AI chat",
            Page.Settings => "Settings and history",
            _ => "Home"
        };

        public string ModeText
        {
            get
            {
                var ai = ExcelAI.LocalAI.AiSettings.Load(Services.Settings);
                return ai.Mode == ExcelAI.LocalAI.AiMode.Rules ? "Offline  |  Rule-based engine" : $"Offline  |  Local AI: {ai.Model}";
            }
        }

        public void RefreshMode() => OnPropertyChanged(nameof(ModeText));

        public void Navigate(Page page) => CurrentPage = page;

        // ---- Shared workspace -----------------------------------------------------------------

        public WorkbookContext Context { get => _context; private set => Set(ref _context, value); }

        public DatasetProfile Profile
        {
            get => _profile;
            private set { if (Set(ref _profile, value)) OnPropertyChanged(nameof(HasProfile)); }
        }

        public bool HasProfile => _profile != null;

        public IReadOnlyList<Recommendation> Recommendations { get => _recommendations; private set => Set(ref _recommendations, value); }

        public event EventHandler AnalysisChanged;

        /// <summary>Column data of the analyzed range (kept for report building; cleared with the analysis).</summary>
        public DatasetSnapshot Snapshot { get; private set; }

        public void SetAnalysis(DatasetProfile profile, IReadOnlyList<Recommendation> recommendations, DatasetSnapshot snapshot)
        {
            Snapshot = snapshot;
            Profile = profile;
            Recommendations = recommendations ?? Array.Empty<Recommendation>();
            AnalysisChanged?.Invoke(this, EventArgs.Empty);
        }

        public void RefreshContext()
        {
            try { Context = Services.Host.GetContext(); }
            catch (COMException ex) { Services.Log.Debug("Context refresh skipped: " + ex.Message); }
            catch (Exception ex) { Services.Log.Warn("Context refresh failed.", ex); }
        }

        // ---- Busy state and operation runner --------------------------------------------------

        public bool IsBusy { get => _isBusy; private set => Set(ref _isBusy, value); }
        public string BusyText { get => _busyText; private set => Set(ref _busyText, value); }
        public double Progress { get => _progress; private set => Set(ref _progress, value); }
        public bool ProgressKnown { get => _progressKnown; private set => Set(ref _progressKnown, value); }

        public string BannerText { get => _bannerText; set { if (Set(ref _bannerText, value)) OnPropertyChanged(nameof(HasBanner)); } }
        public BannerKind BannerKind { get => _bannerKind; private set => Set(ref _bannerKind, value); }
        public bool HasBanner => !string.IsNullOrEmpty(_bannerText);

        public void ShowBanner(BannerKind kind, string text)
        {
            BannerKind = kind;
            BannerText = text;
        }

        /// <summary>
        /// Runs an operation with a busy indicator, progress, cancellation and uniform error handling.
        /// Returns false when the operation failed or was cancelled.
        /// </summary>
        public async Task<bool> RunAsync(string text, Func<CancellationToken, IProgress<OperationProgress>, Task> work)
        {
            if (IsBusy) return false;
            _cts = new CancellationTokenSource();
            IsBusy = true;
            BusyText = text;
            Progress = 0;
            ProgressKnown = false;
            BannerText = null;
            var progress = new Progress<OperationProgress>(p =>
            {
                BusyText = p.Stage;
                Progress = p.Percent;
                ProgressKnown = true;
            });
            try
            {
                await work(_cts.Token, progress);
                return true;
            }
            catch (OperationCanceledException)
            {
                ShowBanner(BannerKind.Info, "Operation cancelled. Nothing was changed.");
                return false;
            }
            catch (UserFacingException ex)
            {
                ShowBanner(BannerKind.Warning, ex.Message);
                return false;
            }
            catch (COMException ex)
            {
                Services.Log.Error($"Excel rejected the operation '{text}'.", ex);
                ShowBanner(BannerKind.Error, IsBusyCom(ex)
                    ? "Excel is busy (for example a cell is being edited). Press Esc or Enter in the sheet and try again."
                    : "Excel could not complete the operation: " + ex.Message);
                return false;
            }
            catch (OutOfMemoryException ex)
            {
                Services.Log.Error("Out of memory during " + text, ex);
                ShowBanner(BannerKind.Error, "Not enough memory for this dataset. Lower 'Maximum rows to analyze' in Settings or select fewer columns.");
                return false;
            }
            catch (Exception ex)
            {
                Services.Log.Error($"Operation '{text}' failed.", ex);
                ShowBanner(BannerKind.Error, "Something went wrong: " + ex.Message + " Details were written to the log file.");
                return false;
            }
            finally
            {
                IsBusy = false;
                BusyText = null;
                _cts.Dispose();
                _cts = null;
                CommandManager.InvalidateRequerySuggested();
            }
        }

        private static bool IsBusyCom(COMException ex) =>
            ex.HResult == unchecked((int)0x800AC472) || ex.HResult == unchecked((int)0x8001010A) || ex.HResult == unchecked((int)0x80010001);

        /// <summary>Ensures there is an analysis of the current selection, running one if needed.</summary>
        public async Task<bool> EnsureAnalysisAsync()
        {
            if (Profile != null) return true;
            return await Data.AnalyzeAsync(force: false, navigate: false);
        }
    }
}
