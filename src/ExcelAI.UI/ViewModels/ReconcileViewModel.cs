using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    /// <summary>
    /// One line of the mapping grid: a column of sheet A, a column of sheet B, or a pair of both (names may differ).
    /// Key and Compare need a pair; Show works for a column of either sheet.
    /// </summary>
    public sealed class ReconColumnRow : ObservableObject
    {
        private readonly Action _changed;
        private readonly Action<ReconColumnRow> _mappingChanged;
        private bool _isKey, _isCompare, _isShow;
        private string _columnA, _columnB, _detail;

        public ReconColumnRow(string columnA, string columnB, IReadOnlyList<string> optionsA, IReadOnlyList<string> optionsB, Action changed, Action<ReconColumnRow> mappingChanged)
        {
            _columnA = columnA ?? ReconcileViewModel.NoColumnA;
            _columnB = columnB ?? ReconcileViewModel.NoColumn;
            OptionsA = optionsA;
            OptionsB = optionsB;
            _changed = changed;
            _mappingChanged = mappingChanged;
        }

        public IReadOnlyList<string> OptionsA { get; }
        public IReadOnlyList<string> OptionsB { get; }
        public bool HasA => _columnA != ReconcileViewModel.NoColumnA;
        public bool HasB => _columnB != ReconcileViewModel.NoColumn;
        /// <summary>Both sheets have the column, so it can be a key or compared.</summary>
        public bool HasPair => HasA && HasB;
        /// <summary>Data type, e.g. "number" (of sheet A's column, or of sheet B's when the column is only in B).</summary>
        public string Detail { get => _detail; set => Set(ref _detail, value); }

        public bool IsKey
        {
            get => _isKey;
            set { if (Set(ref _isKey, value)) { if (value && _isCompare) { _isCompare = false; OnPropertyChanged(nameof(IsCompare)); } _changed?.Invoke(); } }
        }

        public bool IsCompare
        {
            get => _isCompare;
            set { if (Set(ref _isCompare, value)) { if (value && _isKey) { _isKey = false; OnPropertyChanged(nameof(IsKey)); } _changed?.Invoke(); } }
        }

        /// <summary>Shown next to each record on the output sheet (e.g. Description), not compared.</summary>
        public bool IsShow
        {
            get => _isShow;
            set { if (Set(ref _isShow, value)) _changed?.Invoke(); }
        }

        /// <summary>Column of sheet A; null from a re-templated ComboBox is ignored (shared view model across panes).</summary>
        public string ColumnA
        {
            get => _columnA;
            set { if (value != null && Set(ref _columnA, value)) Remapped(); }
        }

        /// <summary>Column of sheet B; null from a re-templated ComboBox is ignored.</summary>
        public string ColumnB
        {
            get => _columnB;
            set { if (value != null && Set(ref _columnB, value)) Remapped(); }
        }

        private void Remapped()
        {
            OnPropertyChanged(nameof(HasA));
            OnPropertyChanged(nameof(HasB));
            OnPropertyChanged(nameof(HasPair));
            if (!HasPair && (_isKey || _isCompare)) { _isKey = _isCompare = false; OnPropertyChanged(nameof(IsKey)); OnPropertyChanged(nameof(IsCompare)); }
            _mappingChanged?.Invoke(this);
            _changed?.Invoke();
        }

        /// <summary>Sets a side without notifying the view model (used while it tidies the grid).</summary>
        internal void Clear(bool sideA)
        {
            if (sideA) { _columnA = ReconcileViewModel.NoColumnA; OnPropertyChanged(nameof(ColumnA)); }
            else { _columnB = ReconcileViewModel.NoColumn; OnPropertyChanged(nameof(ColumnB)); }
            OnPropertyChanged(nameof(HasA));
            OnPropertyChanged(nameof(HasB));
            OnPropertyChanged(nameof(HasPair));
            if (!HasPair && (_isKey || _isCompare)) { _isKey = _isCompare = false; OnPropertyChanged(nameof(IsKey)); OnPropertyChanged(nameof(IsCompare)); }
        }

        internal void Init(bool key, bool compare, bool show) { _isKey = key; _isCompare = compare; _isShow = show; }
    }

    /// <summary>Column-wise result line shown in the preview.</summary>
    public sealed class ReconColumnLine
    {
        public string Column { get; set; }
        public string Type { get; set; }
        public string Matched { get; set; }
        public string Mismatched { get; set; }
        public string TotalA { get; set; }
        public string TotalB { get; set; }
        public string Difference { get; set; }
        public bool HasProblem { get; set; }
    }

    /// <summary>Group/description-wise result line shown in the preview.</summary>
    public sealed class ReconGroupLine
    {
        public string Group { get; set; }
        public string Matched { get; set; }
        public string Mismatched { get; set; }
        public string OnlyA { get; set; }
        public string OnlyB { get; set; }
        public string Difference { get; set; }
        public bool HasProblem { get; set; }
    }

    /// <summary>
    /// Reconciles two sheets of the active workbook: the user picks the sheets, the key column(s) that identify a
    /// record, the columns to compare (each paired with a column of the other sheet) and an optional group-wise
    /// summary column. The preview shows record counts and the column-wise result; the full reconciliation is
    /// written to a new sheet. The two source sheets are only read.
    /// </summary>
    public sealed class ReconcileViewModel : ObservableObject
    {
        public const string NoColumn = "(not in sheet B)";
        public const string NoColumnA = "(not in sheet A)";

        private readonly ShellViewModel _shell;
        private string _sheetA, _sheetB, _tolerance = "0.01", _loadedText;
        private bool _ignoreCase = true, _trimSpaces = true, _numbersAsText = true, _blankAsZero = true, _datesByDay = true;
        private string _sign = SignSame;
        private bool _outRecords = true, _outColumns = true, _outGroups = true, _outMatched = true, _outMismatched = true, _outOnlyA = true, _outOnlyB = true;

        public const string SignSame = "Same sign (A = B)";
        public const string SignOpposite = "Opposite signs (A = -B, e.g. debit / credit)";
        public const string SignIgnore = "Ignore sign (|A| = |B|)";
        public IReadOnlyList<string> SignModes { get; } = new[] { SignSame, SignOpposite, SignIgnore };
        private ReconResult _result;
        private string _resultText;
        private int _loadVersion;

        public ReconcileViewModel(ShellViewModel shell)
        {
            _shell = shell;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            SwapCommand = new AsyncCommand(SwapAsync, () => !shell.IsBusy && _sheetA != null && _sheetB != null);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && CanReconcile);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && (ShowBank ? Bank.HasResult : ShowGst ? Gst.HasResult : _result != null));
            AddFileACommand = new RelayCommand(() => { var f = _shell.AddFile(); if (f != null) { LoadSheets(); SheetA = f; } }, () => !shell.IsBusy);
            AddFileBCommand = new RelayCommand(() => { var f = _shell.AddFile(); if (f != null) { LoadSheets(); SheetB = f; } }, () => !shell.IsBusy);
            SelectAllCompareCommand = new RelayCommand(() => { foreach (var c in Columns.Where(c => c.HasPair && !c.IsKey)) c.IsCompare = true; });
            ClearCompareCommand = new RelayCommand(() => { foreach (var c in Columns) c.IsCompare = false; });
            Rules = new RuleRecoViewModel(shell);
            Rules.Changed += () => { Invalidate(); OnPropertyChanged(nameof(MethodText)); OnPropertyChanged(nameof(SelectionText)); CommandManager.InvalidateRequerySuggested(); };
            var s = shell.Services.Settings;
            Bank = new BankMatchViewModel(shell, SignModes);
            Bank.Changed += () => { Invalidate(); OnPropertyChanged(nameof(MethodText)); CommandManager.InvalidateRequerySuggested(); };
            Gst = new GstMatchViewModel(shell);
            Gst.Changed += () => { Invalidate(); OnPropertyChanged(nameof(MethodText)); CommandManager.InvalidateRequerySuggested(); };
            _method = s.Get("reconcile.method", s.Get("reconcile.byAmount", "0") == "1" ? MethodAmount : MethodKey);
            if (_method != MethodAmount && _method != MethodGst) _method = MethodKey;
            _useSheetB = s.Get("reconcile.useSheetB", "1") != "0";
            _useRules = s.Get("reconcile.useRules", "0") == "1";
        }

        private bool _useSheetB, _useRules;
        private const string MethodKey = "key", MethodAmount = "amount", MethodGst = "gst";
        private string _method = MethodKey;
        private bool _byAmount => _method == MethodAmount;

        /// <summary>The "GST" matching method (purchase register vs GSTR-2B).</summary>
        public GstMatchViewModel Gst { get; }

        /// <summary>The "amount and date" matching method (bank statement vs ledger without a common key).</summary>
        public BankMatchViewModel Bank { get; }

        /// <summary>How the second sheet is matched: key columns, amount and date (bank), or GST invoices.</summary>
        private void SetMethod(string method)
        {
            if (_method == method) return;
            _method = method;
            _shell.Services.Settings.Set("reconcile.method", method);
            Invalidate();
            foreach (var p in new[] { nameof(ByKey), nameof(ByAmount), nameof(ByGst), nameof(ShowKeyMapping), nameof(ShowBank), nameof(ShowGst), nameof(MethodText) }) OnPropertyChanged(p);
            if (_tableA != null && _tableB != null) _ = LoadColumnsAsync();   // the headers of a GSTR-2B download are read differently
            CommandManager.InvalidateRequerySuggested();
        }
        public bool ByKey { get => _method == MethodKey; set { if (value) SetMethod(MethodKey); } }
        public bool ByAmount { get => _method == MethodAmount; set { if (value) SetMethod(MethodAmount); } }
        public bool ByGst { get => _method == MethodGst; set { if (value) SetMethod(MethodGst); } }
        public bool ShowKeyMapping => _useSheetB && _method == MethodKey;
        public bool ShowBank => _useSheetB && _method == MethodAmount;
        public bool ShowGst => _useSheetB && _method == MethodGst;
        /// <summary>Item rules (Description/Item patterns, Entry By) that pick the records of sheet A.</summary>
        public RuleRecoViewModel Rules { get; }

        /// <summary>Criterion: match the records with a second sheet on key columns and compare values.</summary>
        public bool UseSheetB
        {
            get => _useSheetB;
            set
            {
                if (!Set(ref _useSheetB, value)) return;
                _shell.Services.Settings.Set("reconcile.useSheetB", value ? "1" : "0");
                if (value && _sheetB == null)
                {
                    _sheetB = Sheets.FirstOrDefault(n => !string.Equals(n, _sheetA, StringComparison.OrdinalIgnoreCase) && !string.Equals(n, Rules.TargetSheet, StringComparison.OrdinalIgnoreCase));
                    OnPropertyChanged(nameof(SheetB));
                    OnPropertyChanged(nameof(OnlyBText));
                }
                Rules.ClearResult();
                OnPropertyChanged(nameof(RulesOnly));
                OnPropertyChanged(nameof(MethodText));
                OnPropertyChanged(nameof(ShowKeyMapping));
                OnPropertyChanged(nameof(ShowBank));
                OnPropertyChanged(nameof(ShowGst));
                _ = LoadColumnsAsync();
            }
        }

        /// <summary>Criterion: pick records by item rules.</summary>
        public bool UseRules
        {
            get => _useRules;
            set
            {
                if (!Set(ref _useRules, value)) return;
                _shell.Services.Settings.Set("reconcile.useRules", value ? "1" : "0");
                Invalidate();
                Rules.ClearResult();
                OnPropertyChanged(nameof(RulesOnly));
                OnPropertyChanged(nameof(MethodText));
                OnPropertyChanged(nameof(SelectionText));
                CommandManager.InvalidateRequerySuggested();
            }
        }

        /// <summary>Item rules without a second sheet: the picked records go to the Reco sheet.</summary>
        public bool RulesOnly => _useRules && !_useSheetB;

        private bool CanReconcile =>
            (_useSheetB || _useRules) && _tableA != null &&
            (!_useSheetB || _tableB != null && (_method == MethodAmount ? Bank.IsReady : _method == MethodGst ? Gst.IsReady : Columns.Any(c => c.IsKey && c.HasPair))) &&
            (!_useRules || Rules.IsReady);

        /// <summary>One line saying what Reconcile does with the ticked criteria.</summary>
        public string MethodText
        {
            get
            {
                string a = _sheetA ?? "sheet A", b = _sheetB ?? "sheet B";
                if (_useSheetB && _method == MethodGst)
                    return (_useRules ? $"Invoices of {a} picked by the item rules" : $"The invoices of {a}" + (a.IndexOf("purchase", StringComparison.OrdinalIgnoreCase) >= 0 ? string.Empty : " (purchase register)"))
                           + $" are matched with {b}" + (b.IndexOf("2B", StringComparison.OrdinalIgnoreCase) >= 0 ? string.Empty : " (GSTR-2B)")
                           + " on supplier GSTIN and invoice number, and taxable value and tax are compared. The result goes to a new GST reconciliation sheet.";
                if (_useSheetB && _byAmount)
                    return (_useRules ? $"Records of {a} picked by the item rules" : $"All entries of {a}")
                           + $" are matched with {b} by reference, amount and date (no common key needed, e.g. bank statement vs ledger). The result goes to a new bank reconciliation sheet.";
                if (_useSheetB && _useRules) return $"Records of {a} picked by the item rules are matched with {b} on the key columns ({b} is filtered by the same rules when it has the item column). The result goes to a new reconciliation sheet.";
                if (_useSheetB) return $"All records of {a} are matched with {b} on the key columns. The result goes to a new reconciliation sheet.";
                if (_useRules) return $"Records of {a} picked by the item rules are added to the {Rules.TargetSheet} sheet (only new ones; rows already there are not changed).";
                return "Tick at least one matching criterion below.";
            }
        }

        public ShellViewModel Shell => _shell;
        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<ReconColumnRow> Columns { get; } = new ObservableCollection<ReconColumnRow>();
        private SourceTable _tableA, _tableB;
        public ObservableCollection<string> SummaryLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<ReconColumnLine> ColumnLines { get; } = new ObservableCollection<ReconColumnLine>();
        public ObservableCollection<ReconGroupLine> GroupLines { get; } = new ObservableCollection<ReconGroupLine>();
        public string GroupTitle { get; private set; }
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();

        public ICommand LoadSheetsCommand { get; }
        public ICommand SwapCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand CreateCommand { get; }
        public ICommand SelectAllCompareCommand { get; }
        /// <summary>Use the first sheet of another Excel / CSV file as sheet A or B.</summary>
        public ICommand AddFileACommand { get; }
        public ICommand AddFileBCommand { get; }
        public ICommand ClearCompareCommand { get; }

        public string SheetA { get => _sheetA; set { if (value != null && Set(ref _sheetA, value)) { OnPropertyChanged(nameof(OnlyAText)); OnPropertyChanged(nameof(MethodText)); _ = LoadColumnsAsync(); } } }
        public string SheetB { get => _sheetB; set { if (value != null && Set(ref _sheetB, value)) { OnPropertyChanged(nameof(OnlyBText)); OnPropertyChanged(nameof(MethodText)); if (_useSheetB) _ = LoadColumnsAsync(); } } }
        public string Tolerance { get => _tolerance; set { if (Set(ref _tolerance, value)) Invalidate(); } }
        public bool IgnoreCase { get => _ignoreCase; set { if (Set(ref _ignoreCase, value)) Invalidate(); } }
        public bool TrimSpaces { get => _trimSpaces; set { if (Set(ref _trimSpaces, value)) Invalidate(); } }
        public bool NumbersAsText { get => _numbersAsText; set { if (Set(ref _numbersAsText, value)) Invalidate(); } }
        public bool BlankAsZero { get => _blankAsZero; set { if (Set(ref _blankAsZero, value)) Invalidate(); } }
        public bool DatesByDay { get => _datesByDay; set { if (Set(ref _datesByDay, value)) Invalidate(); } }
        public string Sign { get => _sign; set { if (value != null && Set(ref _sign, value)) Invalidate(); } }

        // What goes on the sheet (does not change the result, so the preview stays).
        public bool OutRecords { get => _outRecords; set => Set(ref _outRecords, value); }
        public bool OutColumns { get => _outColumns; set => Set(ref _outColumns, value); }
        public bool OutGroups { get => _outGroups; set => Set(ref _outGroups, value); }
        public bool OutMatched { get => _outMatched; set => Set(ref _outMatched, value); }
        public bool OutMismatched { get => _outMismatched; set => Set(ref _outMismatched, value); }
        public bool OutOnlyA { get => _outOnlyA; set => Set(ref _outOnlyA, value); }
        public bool OutOnlyB { get => _outOnlyB; set => Set(ref _outOnlyB, value); }
        public string OnlyAText => "Only in " + (_sheetA ?? "A");
        public string OnlyBText => "Only in " + (_sheetB ?? "B");

        public bool HasColumns => Columns.Count > 0;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string SelectionText
        {
            get
            {
                var keys = Columns.Where(c => c.IsKey && c.HasPair).Select(c => c.ColumnA).ToList();
                var cmp = Columns.Where(c => c.IsCompare && c.HasPair).Select(c => c.ColumnA).ToList();
                if (keys.Count == 0) return "Tick at least one Key column (paired with a column of sheet B).";
                string picked = _useRules ? $"Only records picked by the item rules ({Rules.ActiveRules.Count} active). " : string.Empty;
                var shown = Columns.Where(c => c.IsShow && !c.IsKey && !c.IsCompare && (c.HasA || c.HasB)).Select(c => c.HasA ? c.ColumnA : c.ColumnB + " (B)").ToList();
                return picked + $"Match records on {string.Join(" + ", keys)}; compare {(cmp.Count == 0 ? "nothing (only check which records exist in both)" : string.Join(", ", cmp))}"
                    + (shown.Count > 0 ? $"; show {string.Join(", ", shown)}." : ".");
            }
        }

        public void LoadSheets()
        {
            string a = _sheetA, b = _sheetB;
            Sheets.Clear();
            try
            {
                foreach (var name in _shell.Services.Host.GetSheetNames())
                    if (!string.Equals(name, "ExcelAI Reco Log", StringComparison.OrdinalIgnoreCase) && !name.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase)) Sheets.Add(name);
                foreach (var file in _shell.FileNames) Sheets.Add(file);   // sheets of other files added with "Add a file..."
            }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            Rules.LoadSheets(Sheets);
            // Keep the previous choice when it still exists; otherwise suggest the first two sheets (not the Reco target).
            var candidates = Sheets.Where(n => !string.Equals(n, Rules.TargetSheet, StringComparison.OrdinalIgnoreCase)).ToList();
            _sheetA = Sheets.Contains(a) ? a : candidates.FirstOrDefault() ?? Sheets.FirstOrDefault();
            _sheetB = Sheets.Contains(b) ? b : candidates.FirstOrDefault(n => n != _sheetA);
            OnPropertyChanged(nameof(SheetA));
            OnPropertyChanged(nameof(SheetB));
            OnPropertyChanged(nameof(OnlyAText));
            OnPropertyChanged(nameof(OnlyBText));
            OnPropertyChanged(nameof(MethodText));
            if (_sheetA != null && (a != _sheetA || b != _sheetB || _tableA == null || _useSheetB && Columns.Count == 0)) _ = LoadColumnsAsync();
        }

        private async Task SwapAsync()
        {
            (_sheetA, _sheetB) = (_sheetB, _sheetA);
            OnPropertyChanged(nameof(SheetA));
            OnPropertyChanged(nameof(SheetB));
            OnPropertyChanged(nameof(OnlyAText));
            OnPropertyChanged(nameof(OnlyBText));
            await LoadColumnsAsync();
        }

        /// <summary>Reads both sheets' headers and pre-fills the mapping: same-named columns paired, an identifier as key, numeric columns compared.</summary>
        private async Task LoadColumnsAsync()
        {
            int version = ++_loadVersion;
            await Dispatcher.Yield(DispatcherPriority.Background); // both combo boxes may change in one go
            if (version != _loadVersion) return;
            Invalidate();
            Columns.Clear();
            _tableA = _tableB = null;
            LoadedText = null;
            OnPropertyChanged(nameof(HasColumns));
            if (_sheetA == null) { Rules.SetTable(null); return; }
            if (!_useSheetB)
            {
                SourceTable only = null;
                await _shell.RunAsync($"Reading {_sheetA}...", (ct, progress) =>
                {
                    only = _shell.ReadTable(_sheetA);
                    return Task.CompletedTask;
                });
                if (version != _loadVersion) return;
                _tableA = only;
                Rules.SetTable(only);
                if (only != null) LoadedText = $"{_sheetA}: {only.RowCount:N0} rows, {only.Headers.Length} columns.";
                CommandManager.InvalidateRequerySuggested();
                return;
            }
            if (_sheetB == null) { LoadedText = "Choose sheet B."; return; }
            if (string.Equals(_sheetA, _sheetB, StringComparison.OrdinalIgnoreCase))
            {
                LoadedText = "Choose two different sheets.";
                return;
            }
            SourceTable a = null, b = null;
            await _shell.RunAsync("Reading the column headers...", (ct, progress) =>
            {
                a = _shell.ReadTable(_sheetA);
                b = _shell.ReadTable(_sheetB);
                return Task.CompletedTask;
            });
            if (a == null || b == null || version != _loadVersion) return;
            Rules.SetTable(a);
            Bank.SetTables(a, b);
            if (_method == MethodGst) Gst.SetTables(GstReconciler.FixHeaders(a), GstReconciler.FixHeaders(b));

            var spec = Options();
            var pairs = Reconciler.SuggestPairs(a.Headers, b.Headers);
            string key = Reconciler.SuggestKey(a, pairs);
            _optionsA = new List<string> { NoColumnA };
            _optionsA.AddRange(a.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase));
            _optionsB = new List<string> { NoColumn };
            _optionsB.AddRange(b.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase));
            _tableA = a;
            _tableB = b;
            foreach (var p in pairs)
            {
                if (string.IsNullOrWhiteSpace(p.A)) continue;
                var row = NewRow(p.A, p.B);
                bool numeric = Reconciler.IsNumericColumn(a, p.A, spec);
                bool isKey = p.B != null && string.Equals(p.A, key, StringComparison.OrdinalIgnoreCase);
                bool compare = !isKey && p.B != null && numeric;
                row.Init(isKey, compare, !isKey && !compare && IsDescription(p.A));
                Columns.Add(row);
            }
            // Columns of sheet B with no same-named column in A get their own line, so every column of both sheets is listed.
            AddMissingRows();
            int paired = Columns.Count(c => c.HasPair);
            int onlyB = Columns.Count(c => !c.HasA);
            LoadedText = $"{_sheetA}: {a.RowCount:N0} rows, {a.Headers.Length} columns.  {_sheetB}: {b.RowCount:N0} rows, {b.Headers.Length} columns."
                + (_method != MethodKey ? string.Empty : $"  {paired} column(s) paired by name"
                + (paired < a.Headers.Length || onlyB > 0 ? "; pair the others by choosing the matching column in either list (names may differ)." : "."));
            OnPropertyChanged(nameof(HasColumns));
            OnPropertyChanged(nameof(SelectionText));
            CommandManager.InvalidateRequerySuggested();
        }

        private static readonly string[] DescriptionWords = { "description", "desc", "narration", "particulars", "remarks", "remark", "details", "item", "comment", "comments", "memo" };

        private static bool IsDescription(string header) =>
            (header ?? string.Empty).ToLowerInvariant().Split(new[] { ' ', '_', '-', '.', '(', ')' }, StringSplitOptions.RemoveEmptyEntries).Any(w => DescriptionWords.Contains(w));

        private List<string> _optionsA = new List<string> { NoColumnA }, _optionsB = new List<string> { NoColumn };
        private bool _tidying;

        private ReconColumnRow NewRow(string columnA, string columnB)
        {
            var row = new ReconColumnRow(columnA, columnB, _optionsA, _optionsB, OnMappingChanged, OnRemapped);
            row.Detail = DetailOf(row);
            return row;
        }

        private string DetailOf(ReconColumnRow row)
        {
            var spec = Options();
            if (row.HasA && _tableA != null && Array.Exists(_tableA.Headers, h => string.Equals(h, row.ColumnA, StringComparison.OrdinalIgnoreCase)))
                return Reconciler.IsNumericColumn(_tableA, row.ColumnA, spec) ? "number" : Reconciler.IsDateColumn(_tableA, row.ColumnA) ? "date" : "text";
            if (row.HasB && _tableB != null && Array.Exists(_tableB.Headers, h => string.Equals(h, row.ColumnB, StringComparison.OrdinalIgnoreCase)))
                return Reconciler.IsNumericColumn(_tableB, row.ColumnB, spec) ? "number" : Reconciler.IsDateColumn(_tableB, row.ColumnB) ? "date" : "text";
            return null;
        }

        /// <summary>
        /// A column was picked in one of the lists: each column belongs to one line only (it is taken off any other line),
        /// lines left without a column are dropped, and columns no longer on any line come back as lines of their own.
        /// </summary>
        private void OnRemapped(ReconColumnRow changed)
        {
            if (_tidying) return;
            _tidying = true;
            try
            {
                foreach (var other in Columns.Where(c => c != changed).ToList())
                {
                    if (changed.HasA && other.HasA && string.Equals(other.ColumnA, changed.ColumnA, StringComparison.OrdinalIgnoreCase)) other.Clear(true);
                    if (changed.HasB && other.HasB && string.Equals(other.ColumnB, changed.ColumnB, StringComparison.OrdinalIgnoreCase)) other.Clear(false);
                    if (!other.HasA && !other.HasB) Columns.Remove(other);
                    else other.Detail = DetailOf(other);
                }
                changed.Detail = DetailOf(changed);
                AddMissingRows();
                // A line with neither column is removed once the combo box has finished updating.
                if (!changed.HasA && !changed.HasB)
                    Dispatcher.CurrentDispatcher.BeginInvoke(new Action(() => { if (!changed.HasA && !changed.HasB) Columns.Remove(changed); }), DispatcherPriority.Background);
            }
            finally { _tidying = false; }
        }

        private void AddMissingRows()
        {
            foreach (var h in _optionsA.Skip(1))
                if (!Columns.Any(c => c.HasA && string.Equals(c.ColumnA, h, StringComparison.OrdinalIgnoreCase))) Columns.Add(NewRow(h, null));
            foreach (var h in _optionsB.Skip(1))
                if (!Columns.Any(c => c.HasB && string.Equals(c.ColumnB, h, StringComparison.OrdinalIgnoreCase))) Columns.Add(NewRow(null, h));
        }

        private void OnMappingChanged()
        {
            OnPropertyChanged(nameof(SelectionText));
            Invalidate();
            CommandManager.InvalidateRequerySuggested();
        }

        private ReconSpec Options()
        {
            double tol = double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.CurrentCulture, out var t) || double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.InvariantCulture, out t) ? Math.Abs(t) : 0.01;
            return new ReconSpec
            {
                NameA = _sheetA ?? "A", NameB = _sheetB ?? "B",
                Tolerance = tol, IgnoreCase = _ignoreCase, TrimSpaces = _trimSpaces, NumbersStoredAsText = _numbersAsText, BlankAsZero = _blankAsZero,
                DatesByDay = _datesByDay,
                Signs = _sign == SignOpposite ? ReconSignMode.Opposite : _sign == SignIgnore ? ReconSignMode.IgnoreSign : ReconSignMode.Same
            };
        }

        public ReconSpec BuildSpec()
        {
            var spec = Options();
            foreach (var c in Columns.Where(c => c.HasPair))
            {
                if (c.IsKey) spec.Keys.Add(new ColumnPair(c.ColumnA, c.ColumnB));
                else if (c.IsCompare) spec.Compare.Add(new ColumnPair(c.ColumnA, c.ColumnB));
            }
            foreach (var c in Columns.Where(c => c.IsShow && !c.IsKey && !c.IsCompare && (c.HasA || c.HasB)))
                spec.Show.Add(new ColumnPair { A = c.HasA ? c.ColumnA : null, B = c.HasB ? c.ColumnB : null });
            spec.Output = BuildOutput();
            return spec;
        }

        public ReconOutput BuildOutput()
        {
            var o = new ReconOutput { RecordSummary = _outRecords, ColumnSummary = _outColumns, GroupSummary = _outGroups };
            o.DetailStatuses.Clear();
            if (_outMismatched) o.DetailStatuses.Add(ReconStatus.Mismatched);
            if (_outOnlyA) o.DetailStatuses.Add(ReconStatus.OnlyInA);
            if (_outOnlyB) o.DetailStatuses.Add(ReconStatus.OnlyInB);
            if (_outMatched) o.DetailStatuses.Add(ReconStatus.Matched);
            return o;
        }

        private void Invalidate()
        {
            Bank?.Clear();
            Gst?.Clear();
            if (_result == null && SummaryLines.Count == 0) return;
            _result = null;
            SummaryLines.Clear();
            ColumnLines.Clear();
            GroupLines.Clear();
            Warnings.Clear();
            ResultText = null;
            OnPropertyChanged(nameof(HasResult));
        }

        private async Task PreviewAsync()
        {
            if (!_useSheetB)
            {
                // Item rules only: the picked records go to the Reco sheet.
                Invalidate();
                var sheet = _sheetA;
                await _shell.RunAsync("Applying the item rules...", async (ct, progress) =>
                {
                    var table = _shell.ReadTable(sheet);
                    await Rules.PreviewAsync(table, ct);
                });
                return;
            }
            Rules.ClearResult();
            if (_method == MethodAmount) { await BankPreviewAsync(); return; }
            if (_method == MethodGst) { await GstPreviewAsync(); return; }
            var spec = BuildSpec();
            if (Columns.Any(c => c.IsKey && !c.HasPair))
            {
                _shell.ShowBanner(BannerKind.Warning, "Every key column needs a column in both sheets. Pick the matching column, or untick Key.");
                return;
            }
            bool useRules = _useRules;
            var rules = useRules ? Rules.AllRules : null;
            string itemA = Rules.ItemColumn, entryA = Rules.EntryByColumnOrNull;
            string itemB = Columns.FirstOrDefault(c => c.HasPair && string.Equals(c.ColumnA, itemA, StringComparison.OrdinalIgnoreCase))?.ColumnB;
            string entryB = entryA == null ? null : Columns.FirstOrDefault(c => c.HasPair && string.Equals(c.ColumnA, entryA, StringComparison.OrdinalIgnoreCase))?.ColumnB;
            await _shell.RunAsync("Reading both sheets...", async (ct, progress) =>
            {
                var a = _shell.ReadTable(spec.NameA);
                await Dispatcher.Yield(DispatcherPriority.Background);
                var b = _shell.ReadTable(spec.NameB);
                var notes = new List<string>();
                int[] perA = null, perB = null;
                if (useRules)
                {
                    perA = new int[rules.Count];
                    perB = itemB != null ? new int[rules.Count] : null;
                    notes.Add(RuleMatcher.PickForReconcile(ref a, ref b, spec, itemA, entryA, itemB, entryB, rules, perA, perB));
                }
                progress.Report(new OperationProgress($"Reconciling {a.RowCount:N0} and {b.RowCount:N0} rows...", 50));
                var result = await Task.Run(() => Reconciler.Reconcile(a, b, spec, ct), ct);
                result.Warnings.InsertRange(0, notes);
                Show(result); // inside the operation: still on the UI thread
                if (useRules) Rules.ShowCounts(perA, perB, spec.NameA, spec.NameB);
            });
        }

        /// <summary>Amount-and-date matching of the two sheets (item rules, when ticked, first pick the records of A).</summary>
        private async Task BankPreviewAsync()
        {
            var spec = Bank.BuildSpec(_sheetA, _sheetB);
            if (spec == null) return;
            bool useRules = _useRules;
            var rules = useRules ? Rules.ActiveRules : null;
            string itemA = Rules.ItemColumn, entryA = Rules.EntryByColumnOrNull;
            await _shell.RunAsync("Matching amounts and dates...", async (ct, progress) =>
            {
                var a = _shell.ReadTable(spec.NameA);
                var b = _shell.ReadTable(spec.NameB);
                await Dispatcher.Yield(DispatcherPriority.Background);
                var notes = new List<string>();
                if (useRules)
                {
                    int all = a.RowCount;
                    a = Reconciler.Subset(a, RuleMatcher.RowsMatching(a, itemA, entryA, rules));
                    notes.Add($"Item rules picked {a.RowCount:N0} of {all:N0} row(s) of {spec.NameA}; all of {spec.NameB} is searched.");
                }
                var r = BankMatcher.Match(a, b, spec, ct);
                Bank.Show(r, notes);
            });
        }

        /// <summary>GST reconciliation of the purchase register (A) with GSTR-2B (B).</summary>
        private async Task GstPreviewAsync()
        {
            var spec = Gst.BuildSpec(_sheetA, _sheetB);
            if (spec == null) return;
            bool useRules = _useRules;
            var rules = useRules ? Rules.ActiveRules : null;
            string itemA = Rules.ItemColumn, entryA = Rules.EntryByColumnOrNull;
            await _shell.RunAsync("Reconciling GST invoices...", async (ct, progress) =>
            {
                var a = GstReconciler.FixHeaders(_shell.ReadTable(spec.NameA));
                var b = GstReconciler.FixHeaders(_shell.ReadTable(spec.NameB));
                await Dispatcher.Yield(DispatcherPriority.Background);
                var notes = new List<string>();
                if (useRules)
                {
                    int all = a.RowCount;
                    a = Reconciler.Subset(a, RuleMatcher.RowsMatching(a, itemA, entryA, rules));
                    notes.Add($"Item rules picked {a.RowCount:N0} of {all:N0} row(s) of {spec.NameA}; all of {spec.NameB} is compared.");
                }
                var r = GstReconciler.Reconcile(a, b, spec, ct);
                Gst.Show(r, notes);
            });
        }

        private void Show(ReconResult r)
        {
            Invalidate();
            _result = r;
            var spec = r.Spec;
            SummaryLines.Add($"Matched: {r.Matched:N0}");
            SummaryLines.Add($"Mismatched: {r.Mismatched:N0}");
            SummaryLines.Add($"Only in {spec.NameA}: {r.OnlyInA:N0}");
            SummaryLines.Add($"Only in {spec.NameB}: {r.OnlyInB:N0}");
            foreach (var c in r.Columns)
            {
                ColumnLines.Add(new ReconColumnLine
                {
                    Column = c.Column.Label,
                    Type = c.TypeName,
                    Matched = c.Matched.ToString("N0", CultureInfo.CurrentCulture),
                    Mismatched = c.Mismatched.ToString("N0", CultureInfo.CurrentCulture),
                    TotalA = c.Numeric ? c.TotalA.ToString("N2", CultureInfo.CurrentCulture) : string.Empty,
                    TotalB = c.Numeric ? c.TotalB.ToString("N2", CultureInfo.CurrentCulture) : string.Empty,
                    Difference = c.Numeric ? c.Difference.ToString("N2", CultureInfo.CurrentCulture) : string.Empty,
                    HasProblem = c.Mismatched > 0 || c.Numeric && Math.Abs(c.Difference) > spec.Tolerance
                });
            }
            GroupTitle = spec.GroupBy == null ? null : $"{spec.GroupBy.A}-wise";
            OnPropertyChanged(nameof(GroupTitle));
            int firstNumeric = r.NumericColumns.Count > 0 ? 0 : -1;
            foreach (var g in r.Groups.Take(200))
            {
                GroupLines.Add(new ReconGroupLine
                {
                    Group = g.Group,
                    Matched = g.Matched.ToString("N0", CultureInfo.CurrentCulture),
                    Mismatched = g.Mismatched.ToString("N0", CultureInfo.CurrentCulture),
                    OnlyA = g.OnlyInA.ToString("N0", CultureInfo.CurrentCulture),
                    OnlyB = g.OnlyInB.ToString("N0", CultureInfo.CurrentCulture),
                    Difference = firstNumeric >= 0 ? g.Differences[firstNumeric].ToString("N2", CultureInfo.CurrentCulture) : string.Empty,
                    HasProblem = g.Mismatched + g.OnlyInA + g.OnlyInB > 0 || firstNumeric >= 0 && Math.Abs(g.Differences[firstNumeric]) > spec.Tolerance
                });
            }
            foreach (var w in r.Warnings) Warnings.Add(w);
            ResultText = r.FullyReconciled
                ? $"Fully reconciled: all {r.Matched:N0} record(s) match on {string.Join(" + ", spec.Keys.Select(k => k.A))}."
                : $"{r.Rows.Count - r.Matched:N0} of {r.Rows.Count:N0} record(s) need attention.";
            OnPropertyChanged(nameof(HasResult));
            CommandManager.InvalidateRequerySuggested();
        }

        private async Task CreateAsync()
        {
            if (ShowGst)
            {
                var gst = Gst.Result;
                if (gst == null) return;
                await _shell.RunAsync("Writing the GST reconciliation...", (ct, progress) =>
                {
                    var op = _shell.Services.Host.WriteGstReco(gst);
                    _shell.Services.Record("reconcile", (op.Success ? "GST reconciliation " : "Failed: GST reconciliation ") + $"{gst.Spec.NameA} vs {gst.Spec.NameB}", op.Message, op.Success, _shell.Context);
                    var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                    _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(3)) : string.Empty));
                    return Task.CompletedTask;
                });
                return;
            }
            if (_byAmount && _useSheetB)
            {
                var bank = Bank.Result;
                if (bank == null) return;
                await _shell.RunAsync("Writing the bank reconciliation...", (ct, progress) =>
                {
                    var op = _shell.Services.Host.WriteBankReco(bank);
                    _shell.Services.Record("reconcile", (op.Success ? "Bank reconciliation " : "Failed: bank reconciliation ") + $"{bank.Spec.NameA} vs {bank.Spec.NameB}", op.Message, op.Success, _shell.Context);
                    var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                    _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(3)) : string.Empty));
                    return Task.CompletedTask;
                });
                return;
            }
            var result = _result;
            if (result == null) return;
            result.Spec.Output = BuildOutput();
            var output = result.Spec.Output;
            if (!output.RecordSummary && !output.ColumnSummary && !output.GroupSummary && !output.Details)
            {
                _shell.ShowBanner(BannerKind.Warning, "Tick at least one item under 'Show on the sheet'.");
                return;
            }
            await _shell.RunAsync("Writing the reconciliation sheet...", (ct, progress) =>
            {
                var r = _shell.Services.Host.WriteReconciliation(result);
                _shell.Services.Record("reconcile", (r.Success ? "Reconciled " : "Failed: reconcile ") + $"{result.Spec.NameA} vs {result.Spec.NameB}", r.Message, r.Success, _shell.Context);
                var kind = !r.Success ? BannerKind.Error : r.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, r.Message + (r.Warnings.Count > 0 ? " " + string.Join(" ", r.Warnings.Take(4)) : string.Empty));
                LoadSheets(); // the new sheet appears in the lists
                return Task.CompletedTask;
            });
        }
    }
}
