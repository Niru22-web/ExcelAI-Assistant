using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    /// <summary>Stock check: book stock (closing qty, or opening + in - out) against the physical count, with valued differences.</summary>
    public sealed class StockViewModel : ObservableObject
    {
        public const string None = "(none)";
        private readonly ShellViewModel _shell;
        private string _bookSheet, _countSheet, _bookItem, _bookDesc = None, _bookQty = None, _opening = None, _inward = None, _outward = None, _rate = None,
            _countItem, _countQty, _tolerance = "0", _resultText, _bookInfo, _countInfo;
        private bool _useMovements;
        private SourceTable _book, _count;
        private StockResult _result;

        public StockViewModel(ShellViewModel shell)
        {
            _shell = shell;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            AddBookFileCommand = new RelayCommand(() => { var f = _shell.AddFile(); if (f != null) { LoadSheets(); BookSheet = f; } });
            AddCountFileCommand = new RelayCommand(() => { var f = _shell.AddFile(); if (f != null) { LoadSheets(); CountSheet = f; } });
            CheckCommand = new AsyncCommand(CheckAsync, () => !shell.IsBusy && CanRun);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _result != null);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> BookColumns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> BookOptional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> CountColumns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> StatusLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Problems { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand AddBookFileCommand { get; }
        public ICommand AddCountFileCommand { get; }
        public ICommand CheckCommand { get; }
        public ICommand CreateCommand { get; }

        public string BookSheet { get => _bookSheet; set { if (value != null && Set(ref _bookSheet, value)) _ = LoadBookAsync(); } }
        public string CountSheet { get => _countSheet; set { if (value != null && Set(ref _countSheet, value)) _ = LoadCountAsync(); } }
        public string BookInfo { get => _bookInfo; private set => Set(ref _bookInfo, value); }
        public string CountInfo { get => _countInfo; private set => Set(ref _countInfo, value); }
        public string BookItem { get => _bookItem; set { if (value != null && Set(ref _bookItem, value)) Changed(); } }
        public string BookDescription { get => _bookDesc; set { if (value != null && Set(ref _bookDesc, value)) Changed(); } }
        public bool UseMovements { get => _useMovements; set { if (Set(ref _useMovements, value)) { OnPropertyChanged(nameof(UseClosing)); Changed(); } } }
        public bool UseClosing { get => !_useMovements; set { if (value) UseMovements = false; } }
        public string BookQty { get => _bookQty; set { if (value != null && Set(ref _bookQty, value)) Changed(); } }
        public string Opening { get => _opening; set { if (value != null && Set(ref _opening, value)) Changed(); } }
        public string Inward { get => _inward; set { if (value != null && Set(ref _inward, value)) Changed(); } }
        public string Outward { get => _outward; set { if (value != null && Set(ref _outward, value)) Changed(); } }
        public string Rate { get => _rate; set { if (value != null && Set(ref _rate, value)) Changed(); } }
        public string CountItem { get => _countItem; set { if (value != null && Set(ref _countItem, value)) Changed(); } }
        public string CountQty { get => _countQty; set { if (value != null && Set(ref _countQty, value)) Changed(); } }
        public string Tolerance { get => _tolerance; set { if (Set(ref _tolerance, value)) Changed(); } }
        public bool HasTables => _book != null && _count != null;
        public bool CanRun => HasTables && !string.IsNullOrEmpty(_bookItem) && !string.IsNullOrEmpty(_countItem) && !string.IsNullOrEmpty(_countQty)
                              && (_useMovements ? _inward != None || _outward != None || _opening != None : _bookQty != None);
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }

        private void Changed()
        {
            if (_result != null) { _result = null; StatusLines.Clear(); Problems.Clear(); Warnings.Clear(); ResultText = null; OnPropertyChanged(nameof(HasResult)); }
            OnPropertyChanged(nameof(CanRun));
            CommandManager.InvalidateRequerySuggested();
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase) && !n.StartsWith("Stock check", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            var all = names.Concat(_shell.FileNames).ToList();
            for (int i = Sheets.Count - 1; i >= 0; i--) if (!all.Contains(Sheets[i])) Sheets.RemoveAt(i);
            foreach (var n in all) if (!Sheets.Contains(n)) Sheets.Add(n);
            if (_bookSheet == null && names.Count > 0)
                BookSheet = names.FirstOrDefault(n => Regex.IsMatch(n, "book|stock|ledger|inventory|register", RegexOptions.IgnoreCase)) ?? names[0];
            if (_countSheet == null && names.Count > 1)
                CountSheet = names.FirstOrDefault(n => n != _bookSheet && Regex.IsMatch(n, "physical|count|verification|actual", RegexOptions.IgnoreCase)) ?? names.First(n => n != _bookSheet);
        }

        private static string Find(IEnumerable<string> cols, string pattern) => cols.FirstOrDefault(h => Regex.IsMatch(h, pattern, RegexOptions.IgnoreCase));
        private const string ItemPattern = @"\b(item|sku|product|material|part|code)\b";
        private const string QtyPattern = @"qty|quantity|count|stock|units|nos|balance";

        private SourceTable Read(string name)
        {
            try { return _shell.ReadTable(name); }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return null; }
        }

        private async Task LoadBookAsync()
        {
            _book = null;
            await Dispatcher.Yield(DispatcherPriority.Background);
            _book = Read(_bookSheet);
            BookColumns.Clear(); BookOptional.Clear(); BookOptional.Add(None);
            if (_book != null)
            {
                var cols = _book.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                foreach (var h in cols) { BookColumns.Add(h); BookOptional.Add(h); }
                _bookItem = Find(cols, ItemPattern) ?? cols.FirstOrDefault();
                _bookDesc = Find(cols.Where(c => c != _bookItem), "desc|name|particular") ?? None;
                _opening = Find(cols, "^opening|op\\.? ?(qty|stock|bal)") ?? None;
                _inward = Find(cols, "inward|receipt|purchase|^in$|qty in|received") ?? None;
                _outward = Find(cols, "outward|issue|sale|^out$|qty out|consum") ?? None;
                _bookQty = Find(cols, "closing|book ?qty|balance") ?? Find(cols.Where(c => c != _opening && c != _inward && c != _outward), QtyPattern) ?? None;
                _rate = Find(cols, "rate|cost|price") ?? None;
                _useMovements = _bookQty == None && (_inward != None || _outward != None);
                BookInfo = $"{_book.RowCount:N0} rows";
            }
            else BookInfo = null;
            foreach (var p in new[] { nameof(BookItem), nameof(BookDescription), nameof(BookQty), nameof(Opening), nameof(Inward), nameof(Outward), nameof(Rate), nameof(UseMovements), nameof(UseClosing), nameof(HasTables) }) OnPropertyChanged(p);
            Changed();
        }

        private async Task LoadCountAsync()
        {
            _count = null;
            await Dispatcher.Yield(DispatcherPriority.Background);
            _count = Read(_countSheet);
            CountColumns.Clear();
            if (_count != null)
            {
                var cols = _count.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                foreach (var h in cols) CountColumns.Add(h);
                _countItem = (_bookItem != null ? Reconciler.SuggestPairs(new[] { _bookItem }, _count.Headers).FirstOrDefault()?.B : null) ?? Find(cols, ItemPattern) ?? cols.FirstOrDefault();
                _countQty = Find(cols, "physical|counted|actual") ?? Find(cols.Where(c => c != _countItem), QtyPattern) ?? cols.LastOrDefault();
                CountInfo = $"{_count.RowCount:N0} rows";
            }
            else CountInfo = null;
            OnPropertyChanged(nameof(CountItem)); OnPropertyChanged(nameof(CountQty)); OnPropertyChanged(nameof(HasTables));
            Changed();
        }

        private static string Opt(string v) => v == None ? null : v;

        private async Task CheckAsync()
        {
            await _shell.RunAsync("Checking stock...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                double tol = double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.CurrentCulture, out var t) || double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.InvariantCulture, out t) ? Math.Abs(t) : 0;
                StockResult r;
                try
                {
                    r = StockReconciler.Reconcile(_book, _count, new StockSpec
                    {
                        BookName = Clean(_bookSheet), CountName = Clean(_countSheet),
                        BookItem = _bookItem, BookDescription = Opt(_bookDesc),
                        BookQty = _useMovements ? null : Opt(_bookQty),
                        Opening = _useMovements ? Opt(_opening) : null, Inward = _useMovements ? Opt(_inward) : null, Outward = _useMovements ? Opt(_outward) : null,
                        Rate = Opt(_rate), CountItem = _countItem, CountQty = _countQty, Tolerance = tol
                    });
                }
                catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
                Changed();
                _result = r;
                foreach (var g in r.Lines.GroupBy(l => l.Status).OrderByDescending(g => g.Count())) StatusLines.Add($"{g.Key}: {g.Count():N0}");
                var c = CultureInfo.CurrentCulture;
                foreach (var l in r.Lines.Where(l => l.Status != "Matched").OrderByDescending(l => Math.Abs(l.DifferenceValue ?? l.Difference)).Take(40))
                    Problems.Add($"{l.Item}{(string.IsNullOrEmpty(l.Description) ? "" : " - " + l.Description)}: {l.Status}, book {Q(l.BookQty)}, counted {Q(l.CountQty)}"
                                 + (l.DifferenceValue.HasValue && l.Difference != 0 ? $", value {l.DifferenceValue.Value.ToString("#,##0.00", c)}" : string.Empty));
                foreach (var w in r.Warnings) Warnings.Add(w);
                double shortV = r.Lines.Where(l => l.Difference < 0).Sum(l => l.DifferenceValue ?? 0), excessV = r.Lines.Where(l => l.Difference > 0).Sum(l => l.DifferenceValue ?? 0);
                ResultText = $"{r.Lines.Count:N0} item(s); {r.Lines.Count(l => l.Status != "Matched"):N0} with a difference."
                             + (r.Lines.Any(l => l.Rate.HasValue) ? $" Shortage value {Math.Abs(shortV).ToString("#,##0.00", c)}, excess value {excessV.ToString("#,##0.00", c)}." : string.Empty);
                OnPropertyChanged(nameof(HasResult));
                CommandManager.InvalidateRequerySuggested();
            });
        }

        private static string Q(double? v) => v.HasValue ? v.Value.ToString("#,##0.###", CultureInfo.CurrentCulture) : "-";
        private static string Clean(string n) => n != null && n.EndsWith(ShellViewModel.FileSuffix, StringComparison.Ordinal) ? n.Substring(0, n.Length - ShellViewModel.FileSuffix.Length) : n;

        private async Task CreateAsync()
        {
            var r = _result;
            await _shell.RunAsync("Writing the stock check...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteStock(r);
                _shell.Services.Record("reconcile", $"Stock check {r.Spec.BookName} vs {r.Spec.CountName}", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(2)) : string.Empty));
                return Task.CompletedTask;
            });
        }
    }
}
