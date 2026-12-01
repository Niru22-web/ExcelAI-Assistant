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
    public sealed class BudgetLineRow
    {
        public string Name { get; set; }
        public string Budget { get; set; }
        public string Actual { get; set; }
        public string Variance { get; set; }
        public string Percent { get; set; }
        public string Status { get; set; }
        public bool Bad { get; set; }
    }

    public sealed class BudgetMonthRow
    {
        public string Month { get; set; }
        public string Budget { get; set; }
        public string Actual { get; set; }
        public string Variance { get; set; }
    }

    /// <summary>Budget vs actual: actual sheet vs budget sheet per group and period, with variance and status.</summary>
    public sealed class BudgetViewModel : ObservableObject
    {
        public const string None = "(none)";
        private const string KeyThreshold = "budget.threshold";
        private readonly ShellViewModel _shell;
        private string _actualSheet, _budgetSheet, _g1a, _g1b, _g2a = None, _g2b = None, _amount, _date = None, _budgetAmount, _budgetMonth;
        private string _from, _to, _threshold, _loadedText, _resultText, _totalsText, _monthText;
        private BudgetLayout _layout = BudgetLayout.SingleColumn;
        private BudgetNature _nature = BudgetNature.Expense;
        private SourceTable _actual, _budget;
        private BudgetResult _result;
        private int _loadVersion;
        private Dictionary<string, int> _monthKeys = new Dictionary<string, int>();

        public BudgetViewModel(ShellViewModel shell)
        {
            _shell = shell;
            _threshold = shell.Services.Settings.Get(KeyThreshold, "5");
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && IsReady);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _result != null);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> ActualColumns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> BudgetColumns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> ActualOptional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> BudgetOptional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> PeriodMonths { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> StatusLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<BudgetLineRow> Lines { get; } = new ObservableCollection<BudgetLineRow>();
        public ObservableCollection<BudgetMonthRow> Months { get; } = new ObservableCollection<BudgetMonthRow>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand CreateCommand { get; }

        public string ActualSheet { get => _actualSheet; set { if (value != null && Set(ref _actualSheet, value)) _ = LoadAsync(); } }
        public string BudgetSheet { get => _budgetSheet; set { if (value != null && Set(ref _budgetSheet, value)) _ = LoadAsync(); } }
        public string Group1A { get => _g1a; set => Field(ref _g1a, value); }
        public string Group1B { get => _g1b; set => Field(ref _g1b, value); }
        public string Group2A { get => _g2a; set => Field(ref _g2a, value); }
        public string Group2B { get => _g2b; set => Field(ref _g2b, value); }
        public string ActualAmount { get => _amount; set => Field(ref _amount, value); }
        public string ActualDate { get => _date; set { if (value != null && Set(ref _date, value)) { RefreshPeriod(); Changed(); } } }
        public string BudgetAmount { get => _budgetAmount; set => Field(ref _budgetAmount, value); }
        public string BudgetMonth { get => _budgetMonth; set { if (value != null && Set(ref _budgetMonth, value)) { RefreshPeriod(); Changed(); } } }
        public bool LayoutSingle { get => _layout == BudgetLayout.SingleColumn; set { if (value) SetLayout(BudgetLayout.SingleColumn); } }
        public bool LayoutMonths { get => _layout == BudgetLayout.MonthColumns; set { if (value) SetLayout(BudgetLayout.MonthColumns); } }
        public bool LayoutRows { get => _layout == BudgetLayout.MonthRows; set { if (value) SetLayout(BudgetLayout.MonthRows); } }
        public bool NeedsBudgetAmount => _layout != BudgetLayout.MonthColumns;
        public string MonthColumnsText { get => _monthText; private set => Set(ref _monthText, value); }
        public string FromMonth { get => _from; set => Field(ref _from, value); }
        public string ToMonth { get => _to; set => Field(ref _to, value); }
        public bool HasPeriod => PeriodMonths.Count > 1;
        public bool IsExpense { get => _nature == BudgetNature.Expense; set { if (value) SetNature(BudgetNature.Expense); } }
        public bool IsIncome { get => _nature == BudgetNature.Income; set { if (value) SetNature(BudgetNature.Income); } }
        public string Threshold { get => _threshold; set { if (Set(ref _threshold, value)) { _shell.Services.Settings.Set(KeyThreshold, value ?? string.Empty); Changed(); } } }
        public bool HasTables => _actual != null && _budget != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string TotalsText { get => _totalsText; private set => Set(ref _totalsText, value); }
        public bool HasMonths => Months.Count > 0;

        public bool IsReady => HasTables && !string.IsNullOrEmpty(_g1a) && !string.IsNullOrEmpty(_g1b) && !string.IsNullOrEmpty(_amount)
                               && (_layout == BudgetLayout.MonthColumns || !string.IsNullOrEmpty(_budgetAmount))
                               && (_layout != BudgetLayout.MonthRows || !string.IsNullOrEmpty(_budgetMonth) && _budgetMonth != None);

        private void Field(ref string field, string value)
        {
            if (value != null && Set(ref field, value)) Changed();
        }

        private void SetLayout(BudgetLayout layout)
        {
            if (_layout == layout) return;
            _layout = layout;
            foreach (var p in new[] { nameof(LayoutSingle), nameof(LayoutMonths), nameof(LayoutRows), nameof(NeedsBudgetAmount) }) OnPropertyChanged(p);
            RefreshPeriod();
            Changed();
        }

        private void SetNature(BudgetNature nature)
        {
            if (_nature == nature) return;
            _nature = nature;
            OnPropertyChanged(nameof(IsExpense)); OnPropertyChanged(nameof(IsIncome));
            Changed();
        }

        private void Changed()
        {
            ClearResult();
            OnPropertyChanged(nameof(IsReady));
            CommandManager.InvalidateRequerySuggested();
        }

        private void ClearResult()
        {
            if (_result == null && Lines.Count == 0) return;
            _result = null;
            StatusLines.Clear(); Lines.Clear(); Months.Clear(); Warnings.Clear();
            ResultText = TotalsText = null;
            OnPropertyChanged(nameof(HasResult)); OnPropertyChanged(nameof(HasMonths));
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            Sync(Sheets, names);
            bool changed = false;
            if (_actualSheet == null || !names.Contains(_actualSheet))
            {
                _actualSheet = names.FirstOrDefault(n => !IsBudgetName(n) && !n.StartsWith("Budget vs", StringComparison.OrdinalIgnoreCase)) ?? names.FirstOrDefault();
                changed = true;
            }
            if (_budgetSheet == null || !names.Contains(_budgetSheet))
            {
                _budgetSheet = names.FirstOrDefault(n => IsBudgetName(n) && n != _actualSheet) ?? names.FirstOrDefault(n => n != _actualSheet);
                changed = true;
            }
            OnPropertyChanged(nameof(ActualSheet)); OnPropertyChanged(nameof(BudgetSheet));
            if (changed || _actual == null) _ = LoadAsync();
        }

        private static bool IsBudgetName(string n) => System.Text.RegularExpressions.Regex.IsMatch(n ?? string.Empty, @"budget|plan|target|forecast", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                                                      && !n.StartsWith("Budget vs", StringComparison.OrdinalIgnoreCase);

        private static void Sync(ObservableCollection<string> list, List<string> wanted)
        {
            for (int i = list.Count - 1; i >= 0; i--) if (!wanted.Contains(list[i])) list.RemoveAt(i);
            for (int i = 0; i < wanted.Count; i++)
            {
                if (i < list.Count && list[i] == wanted[i]) continue;
                if (list.Contains(wanted[i])) list.Remove(wanted[i]);
                list.Insert(i, wanted[i]);
            }
        }

        private async Task LoadAsync()
        {
            int version = ++_loadVersion;
            await Dispatcher.Yield(DispatcherPriority.Background);   // both sheet boxes may change in one go
            if (version != _loadVersion) return;
            ClearResult();
            _actual = _budget = null;
            LoadedText = null;
            OnPropertyChanged(nameof(HasTables));
            if (_actualSheet == null || _budgetSheet == null) return;
            if (string.Equals(_actualSheet, _budgetSheet, StringComparison.OrdinalIgnoreCase)) { LoadedText = "Choose two different sheets."; return; }
            SourceTable a = null, b = null;
            string actualName = _actualSheet, budgetName = _budgetSheet;
            await _shell.RunAsync("Reading both sheets...", (ct, progress) =>
            {
                a = _shell.Services.Host.ReadSheetTable(actualName);
                b = _shell.Services.Host.ReadSheetTable(budgetName);
                return Task.CompletedTask;
            });
            if (a == null || b == null || version != _loadVersion) return;
            _actual = a; _budget = b;
            var ha = a.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var hb = b.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            Sync(ActualColumns, ha); Sync(BudgetColumns, hb);
            Sync(ActualOptional, new[] { None }.Concat(ha).ToList()); Sync(BudgetOptional, new[] { None }.Concat(hb).ToList());
            var s = BudgetAnalyzer.Suggest(a, b);
            _g1a = s.Groups.FirstOrDefault()?.A ?? ha.FirstOrDefault();
            _g1b = s.Groups.FirstOrDefault()?.B ?? hb.FirstOrDefault();
            _g2a = None; _g2b = None;
            _amount = s.ActualAmount ?? ha.FirstOrDefault();
            _date = s.ActualDate ?? None;
            _layout = s.Layout;
            _budgetAmount = s.BudgetAmount ?? hb.FirstOrDefault();
            _budgetMonth = s.BudgetMonth ?? None;
            _nature = s.Nature;
            foreach (var p in new[] { nameof(Group1A), nameof(Group1B), nameof(Group2A), nameof(Group2B), nameof(ActualAmount), nameof(ActualDate), nameof(BudgetAmount), nameof(BudgetMonth),
                                      nameof(LayoutSingle), nameof(LayoutMonths), nameof(LayoutRows), nameof(NeedsBudgetAmount), nameof(IsExpense), nameof(IsIncome), nameof(HasTables) })
                OnPropertyChanged(p);
            LoadedText = $"{a.Name}: {a.RowCount:N0} rows.  {b.Name}: {b.RowCount:N0} rows.";
            RefreshPeriod();
            Changed();
        }

        /// <summary>The months to choose the period from; by default the first month to the last month with actual amounts.</summary>
        private void RefreshPeriod()
        {
            if (!HasTables) return;
            var months = _budget.Headers.Where(h => BudgetAnalyzer.ParseMonth(h) > 0).ToList();
            MonthColumnsText = _layout == BudgetLayout.MonthColumns
                ? months.Count == 0 ? $"{_budget.Name} has no month columns (Apr, May... or Apr-26...)." : $"{months.Count} month column(s): {string.Join(", ", months.Take(12))}{(months.Count > 12 ? ", ..." : string.Empty)}"
                : null;
            string date = _date == None ? null : _date;
            var layout = new BudgetSpec { Layout = _layout, BudgetMonth = _budgetMonth == None ? null : _budgetMonth };
            var all = BudgetAnalyzer.AvailableMonths(_actual, date, _budget, layout);
            var actualOnly = BudgetAnalyzer.AvailableMonths(_actual, date, _budget, new BudgetSpec { Layout = BudgetLayout.SingleColumn });
            _monthKeys = all.ToDictionary(BudgetAnalyzer.MonthLabel, k => k);
            var labels = new List<string> { None };
            labels.AddRange(all.Select(BudgetAnalyzer.MonthLabel));
            Sync(PeriodMonths, labels);
            _from = all.Count > 0 ? BudgetAnalyzer.MonthLabel(all.First()) : None;
            _to = actualOnly.Count > 0 ? BudgetAnalyzer.MonthLabel(actualOnly.Last()) : all.Count > 0 ? BudgetAnalyzer.MonthLabel(all.Last()) : None;
            OnPropertyChanged(nameof(FromMonth)); OnPropertyChanged(nameof(ToMonth)); OnPropertyChanged(nameof(HasPeriod));
        }

        public BudgetSpec BuildSpec()
        {
            if (!double.TryParse(_threshold, NumberStyles.Float, CultureInfo.CurrentCulture, out double t) && !double.TryParse(_threshold, NumberStyles.Float, CultureInfo.InvariantCulture, out t) || t < 0 || t > 100)
            {
                _shell.ShowBanner(BannerKind.Warning, "Enter the on-track range as a percentage, e.g. 5.");
                return null;
            }
            var spec = new BudgetSpec
            {
                ActualName = _actual.Name, BudgetName = _budget.Name, ActualAmount = _amount, ActualDate = _date == None ? null : _date,
                Layout = _layout, BudgetAmount = _budgetAmount, BudgetMonth = _budgetMonth == None ? null : _budgetMonth, Nature = _nature, ThresholdPercent = t,
                FromMonth = _from != null && _monthKeys.TryGetValue(_from, out int f) ? f : 0,
                ToMonth = _to != null && _monthKeys.TryGetValue(_to, out int to) ? to : 0
            };
            spec.Groups.Add(new ColumnPair(_g1a, _g1b));
            if (_g2a != None && _g2b != None) spec.Groups.Add(new ColumnPair(_g2a, _g2b));
            return spec;
        }

        private async Task PreviewAsync()
        {
            var spec = BuildSpec();
            if (spec == null) return;
            await _shell.RunAsync("Comparing budget and actual...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                Show(BudgetAnalyzer.Analyze(_actual, _budget, spec, ct));
            });
        }

        private async Task CreateAsync()
        {
            var r = _result;
            if (r == null) return;
            await _shell.RunAsync("Writing the budget comparison...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteBudget(r);
                _shell.Services.Record("report", $"Budget vs actual {r.Spec.ActualName} / {r.Spec.BudgetName}", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(3)) : string.Empty));
                return Task.CompletedTask;
            });
        }

        private void Show(BudgetResult r)
        {
            ClearResult();
            _result = r;
            string M(double v) => v.ToString("N2", CultureInfo.CurrentCulture);
            string P(double? v) => v.HasValue ? v.Value.ToString("+0.0%;-0.0%;0.0%", CultureInfo.CurrentCulture) : "-";
            TotalsText = $"Budget {M(r.TotalBudget)}   Actual {M(r.TotalActual)}   Variance {M(r.TotalVariance)} ({P(r.TotalBudget == 0 ? (double?)null : r.TotalVariance / Math.Abs(r.TotalBudget))})";
            foreach (var g in r.Lines.GroupBy(l => l.Status).OrderByDescending(g => g.Any(l => l.Unfavourable)).ThenByDescending(g => g.Count()))
                StatusLines.Add($"{g.Key}: {g.Count():N0}");
            foreach (var l in r.Lines.Take(50))
                Lines.Add(new BudgetLineRow { Name = l.Label, Budget = M(l.Budget), Actual = M(l.Actual), Variance = M(l.Variance), Percent = P(l.VariancePercent), Status = l.Status, Bad = l.Unfavourable });
            foreach (var m in r.Months)
                Months.Add(new BudgetMonthRow { Month = m.Label, Budget = M(m.Budget), Actual = M(m.Actual), Variance = M(m.Variance) });
            foreach (var w in r.Warnings) Warnings.Add(w);
            if (r.Lines.Count > 50) Warnings.Add($"The pane lists the first 50 of {r.Lines.Count:N0} lines; the sheet lists all.");
            int bad = r.Lines.Count(l => l.Unfavourable);
            ResultText = $"{r.PeriodText}: {r.Lines.Count:N0} line(s), {bad:N0} {(r.Spec.Nature == BudgetNature.Expense ? "over budget or without a budget" : "below target")}.";
            OnPropertyChanged(nameof(HasResult)); OnPropertyChanged(nameof(HasMonths));
            CommandManager.InvalidateRequerySuggested();
        }
    }
}
