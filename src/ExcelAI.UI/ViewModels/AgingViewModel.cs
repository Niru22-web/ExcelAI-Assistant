using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class AgingStatusItem : ObservableObject
    {
        private bool _selected;
        private readonly Action _changed;
        public AgingStatusItem(string key, string value, int count, bool selected, Action changed) { Key = key; Value = value; Count = count; _selected = selected; _changed = changed; }
        public string Key { get; }
        public string Value { get; }
        public int Count { get; }
        public string CountText => Count.ToString("N0", CultureInfo.CurrentCulture);
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _changed(); } }
    }

    public sealed class AgingLine
    {
        public string Bucket { get; set; }
        public string Records { get; set; }
        public string Amount { get; set; }
        public string Share { get; set; }
        /// <summary>0 normal, 1 not due (green), 2 amber, 3 red.</summary>
        public int Level { get; set; }
    }

    public sealed class AgingGroupLine
    {
        public string Name { get; set; }
        public string Total { get; set; }
        public string Overdue { get; set; }
        public string Oldest { get; set; }
    }

    /// <summary>
    /// Aging analysis: days past due for every record (due date, or invoice date + credit days), bucket totals,
    /// party/center-wise aging and the records oldest first, written to a new sheet. The source is only read.
    /// </summary>
    public sealed class AgingViewModel : ObservableObject
    {
        public const string None = "(none)";
        private const string KeyBuckets = "aging.buckets", KeyCredit = "aging.credit", KeySkipZero = "aging.skipZero";
        private readonly ShellViewModel _shell;
        private string _sheet, _dateColumn, _amountColumn = None, _groupColumn = None, _statusColumn = None;
        private string _credit, _buckets, _asOf, _loadedText, _resultText, _keyText;
        private bool _dueDate = true, _skipZero, _visibleOnly;
        private SourceTable _table;
        private List<AgingStatusItem> _statuses = new List<AgingStatusItem>();
        private int _loadVersion;
        private AgingResult _result;

        public AgingViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _buckets = s.Get(KeyBuckets, "30, 60, 90, 180");
            _credit = s.Get(KeyCredit, "30");
            _skipZero = s.Get(KeySkipZero, "1") != "0";
            _asOf = DateTime.Today.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            TodayCommand = new RelayCommand(() => AsOf = DateTime.Today.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture));
            SelectAllStatusesCommand = new RelayCommand(() => { foreach (var i in _statuses) i.IsSelected = true; });
            OpenStatusesCommand = new RelayCommand(() => { foreach (var i in _statuses) i.IsSelected = !AgingAnalyzer.LooksClosed(i.Value); });
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && CanRun);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && CanRun);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> OptionalColumns { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<AgingStatusItem> Statuses { get; } = new ObservableCollection<AgingStatusItem>();
        public ObservableCollection<AgingLine> Lines { get; } = new ObservableCollection<AgingLine>();
        public ObservableCollection<AgingGroupLine> GroupLines { get; } = new ObservableCollection<AgingGroupLine>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();

        public ICommand LoadSheetsCommand { get; }
        public ICommand TodayCommand { get; }
        public ICommand SelectAllStatusesCommand { get; }
        public ICommand OpenStatusesCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand CreateCommand { get; }

        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public bool HasTable => _table != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }

        public string DateColumn { get => _dateColumn; set { if (value != null && Set(ref _dateColumn, value)) Changed(); } }
        public bool IsDueDate
        {
            get => _dueDate;
            set { if (Set(ref _dueDate, value)) { OnPropertyChanged(nameof(IsDocumentDate)); Changed(); } }
        }
        public bool IsDocumentDate { get => !_dueDate; set => IsDueDate = !value; }
        public string CreditDays { get => _credit; set { if (Set(ref _credit, value)) { _shell.Services.Settings.Set(KeyCredit, value ?? string.Empty); Changed(); } } }
        public string AmountColumn
        {
            get => _amountColumn;
            set { if (value != null && Set(ref _amountColumn, value)) { OnPropertyChanged(nameof(HasAmount)); Changed(); } }
        }
        public bool HasAmount => _amountColumn != None;
        public string GroupColumn { get => _groupColumn; set { if (value != null && Set(ref _groupColumn, value)) Changed(); } }
        public string StatusColumn
        {
            get => _statusColumn;
            set { if (value != null && Set(ref _statusColumn, value)) LoadStatuses(); }
        }
        public bool HasStatus => _statusColumn != None && _statuses.Count > 0;
        public string StatusText
        {
            get
            {
                int ticked = _statuses.Count(i => i.IsSelected);
                return ticked == _statuses.Count ? $"All {_statuses.Count:N0} statuses are aged." : $"{ticked:N0} of {_statuses.Count:N0} statuses are aged; unticked ones (e.g. Paid, Closed) are left out.";
            }
        }
        public string AsOf { get => _asOf; set { if (Set(ref _asOf, value)) Changed(); } }
        public string Buckets { get => _buckets; set { if (Set(ref _buckets, value)) Changed(); } }
        public bool SkipZero { get => _skipZero; set { if (Set(ref _skipZero, value)) { _shell.Services.Settings.Set(KeySkipZero, value ? "1" : "0"); Changed(); } } }
        public bool VisibleOnly { get => _visibleOnly; set { if (Set(ref _visibleOnly, value)) Changed(); } }

        public bool CanRun => _table != null && !string.IsNullOrEmpty(_dateColumn);
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string KeyText { get => _keyText; private set => Set(ref _keyText, value); }
        public string AmountHeader => _result?.HasAmount == true ? _result.Spec.AmountColumn : "Amount";
        public string GroupTitle => _result?.Spec.GroupColumn == null ? null : $"{_result.Spec.GroupColumn}-wise (largest first)";
        public bool HasGroups => GroupLines.Count > 0;

        /// <summary>Plain-language description of what will be calculated.</summary>
        public string MethodText
        {
            get
            {
                if (!CanRun) return null;
                string asOf = TryAsOf(out var d) ? d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture) : "the as-of date";
                string basis = _dueDate
                    ? $"Days overdue = {asOf} - {_dateColumn}"
                    : TryCredit(out int c) && c > 0 ? $"Due date = {_dateColumn} + {c} days; days overdue = {asOf} - due date" : $"Days outstanding = {asOf} - {_dateColumn}";
                string buckets = AgingAnalyzer.TryParseBounds(_buckets, out var b, out _) ? string.Join(", ", AgingAnalyzer.MakeBuckets(b).Select(x => x.Label)) : "check the bucket limits";
                return $"{basis}. Buckets: {buckets}.";
            }
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            for (int i = Sheets.Count - 1; i >= 0; i--) if (!names.Contains(Sheets[i])) Sheets.RemoveAt(i);
            for (int i = 0; i < names.Count; i++) if (!Sheets.Contains(names[i])) Sheets.Insert(Math.Min(i, Sheets.Count), names[i]);
            if (_sheet == null || !names.Contains(_sheet))
            {
                var active = _shell.Context?.SheetName;
                _sheet = names.Contains(active) && !active.StartsWith("Aging ", StringComparison.OrdinalIgnoreCase) ? active : names.FirstOrDefault(n => !n.StartsWith("Aging ", StringComparison.OrdinalIgnoreCase)) ?? names.FirstOrDefault();
                OnPropertyChanged(nameof(Sheet));
                if (_sheet != null) _ = LoadAsync();
            }
        }

        private async Task LoadAsync()
        {
            int version = ++_loadVersion;
            var sheet = _sheet;
            _table = null;
            ClearResult();
            await _shell.RunAsync($"Reading {sheet}...", (ct, progress) =>
            {
                var t = _shell.Services.Host.ReadSheetTable(sheet);
                if (version != _loadVersion) return Task.CompletedTask;
                _table = t;
                var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).ToList();
                Sync(Columns, headers);
                var optional = new List<string> { None };
                optional.AddRange(headers);
                Sync(OptionalColumns, optional);

                var (date, basis) = AgingAnalyzer.SuggestDate(t);
                _dateColumn = date ?? headers.FirstOrDefault();
                _dueDate = basis == AgingBasis.DueDate;
                _amountColumn = AgingAnalyzer.SuggestAmount(t) ?? None;
                _groupColumn = AgingAnalyzer.SuggestGroup(t) ?? None;
                _statusColumn = AgingAnalyzer.SuggestStatus(t) ?? None;
                foreach (var p in new[] { nameof(DateColumn), nameof(IsDueDate), nameof(IsDocumentDate), nameof(AmountColumn), nameof(HasAmount), nameof(GroupColumn), nameof(StatusColumn) })
                    OnPropertyChanged(p);
                LoadedText = $"{sheet}: {t.RowCount:N0} record(s), {headers.Count} column(s), header in row {t.HeaderRow}."
                             + (date == null ? " No date column was found; choose the column with the due or invoice date." : string.Empty);
                LoadStatuses();
                return Task.CompletedTask;
            });
            if (_table == null) { LoadedText = null; _statuses.Clear(); Statuses.Clear(); }
            OnPropertyChanged(nameof(HasTable));
            Changed();
        }

        /// <summary>Updates a combo box list in place (a cleared list blanks the selected item).</summary>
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

        private void LoadStatuses()
        {
            _statuses = _table == null || _statusColumn == None || !_table.Headers.Contains(_statusColumn)
                ? new List<AgingStatusItem>()
                : ColumnSplitter.DistinctValues(_table, _statusColumn)
                    .Select(v => new AgingStatusItem(v.Key, v.Key.Length == 0 ? ColumnSplitter.BlankLabel : v.Value, v.Count, !AgingAnalyzer.LooksClosed(v.Value), Changed)).ToList();
            if (_statuses.Count > 200) _statuses = new List<AgingStatusItem>(); // not a status column (too many values)
            Statuses.Clear();
            foreach (var i in _statuses) Statuses.Add(i);
            OnPropertyChanged(nameof(HasStatus));
            Changed();
        }

        private void Changed()
        {
            OnPropertyChanged(nameof(StatusText));
            OnPropertyChanged(nameof(MethodText));
            OnPropertyChanged(nameof(CanRun));
            if (_result != null) ClearResult();
            CommandManager.InvalidateRequerySuggested();
        }

        private void ClearResult()
        {
            _result = null;
            Lines.Clear();
            GroupLines.Clear();
            Warnings.Clear();
            ResultText = KeyText = null;
            OnPropertyChanged(nameof(HasResult));
            OnPropertyChanged(nameof(HasGroups));
        }

        private bool TryAsOf(out DateTime d)
        {
            var s = (_asOf ?? string.Empty).Trim();
            return DateTime.TryParseExact(s, new[] { "dd-MMM-yyyy", "d-MMM-yyyy", "dd-MM-yyyy", "d-M-yyyy", "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "dd MMM yyyy", "d MMM yyyy" },
                       CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out d)
                   || DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out d);
        }

        private bool TryCredit(out int days) => int.TryParse((_credit ?? string.Empty).Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out days) && days >= 0 && days <= 3650;

        /// <summary>Builds the settings; shows a banner and returns null when one is not valid.</summary>
        public AgingSpec BuildSpec()
        {
            if (!TryAsOf(out var asOf)) { _shell.ShowBanner(BannerKind.Warning, "Enter the as-of date like 31-Oct-2026."); return null; }
            if (!AgingAnalyzer.TryParseBounds(_buckets, out var bounds, out var error)) { _shell.ShowBanner(BannerKind.Warning, error); return null; }
            int credit = 0;
            if (!_dueDate && !TryCredit(out credit)) { _shell.ShowBanner(BannerKind.Warning, "Enter the credit period as whole days (0 to 3650)."); return null; }
            _shell.Services.Settings.Set(KeyBuckets, string.Join(", ", bounds));
            var spec = new AgingSpec
            {
                DateColumn = _dateColumn,
                Basis = _dueDate ? AgingBasis.DueDate : AgingBasis.DocumentDate,
                CreditDays = credit,
                AmountColumn = _amountColumn == None ? null : _amountColumn,
                GroupColumn = _groupColumn == None ? null : _groupColumn,
                Bounds = bounds,
                AsOf = asOf.Date,
                SkipZeroAmounts = _skipZero && _amountColumn != None
            };
            if (HasStatus && _statuses.Any(i => !i.IsSelected))
            {
                spec.StatusColumn = _statusColumn;
                spec.IncludeStatuses = new HashSet<string>(_statuses.Where(i => i.IsSelected).Select(i => i.Key), StringComparer.Ordinal);
            }
            return spec;
        }

        private AgingResult Analyze(AgingSpec spec, System.Threading.CancellationToken ct)
        {
            if (_visibleOnly)
                spec.ExcludedSheetRows = _shell.Services.Host.GetHiddenRows(_table.Name, _table.FirstDataRow, _table.FirstDataRow + _table.RowCount - 1);
            return AgingAnalyzer.Analyze(_table, spec, ct);
        }

        private async Task PreviewAsync()
        {
            var spec = BuildSpec();
            if (spec == null) return;
            await _shell.RunAsync("Calculating the aging...", async (ct, progress) =>
            {
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);   // show the busy indicator
                var r = Analyze(spec, ct);   // on the UI thread: it reads hidden rows from Excel, and a lakh rows take well under a second
                ShowResult(r);
            });
        }

        private async Task CreateAsync()
        {
            var spec = BuildSpec();
            if (spec == null) return;
            await _shell.RunAsync("Writing the aging sheet...", async (ct, progress) =>
            {
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);   // show the busy indicator
                var r = Analyze(spec, ct);   // on the UI thread: it reads hidden rows from Excel, and a lakh rows take well under a second
                ShowResult(r);
                var op = _shell.Services.Host.WriteAging(r);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.Services.Record("automation", $"Aging analysis of {_table.Name}", op.Message, op.Success, _shell.Context);
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(3)) : string.Empty));
            });
        }

        private void ShowResult(AgingResult r)
        {
            _result = r;
            Lines.Clear();
            GroupLines.Clear();
            Warnings.Clear();
            string Money(double v) => v.ToString("N2", CultureInfo.CurrentCulture);
            int n = r.Buckets.Count;
            for (int i = 0; i < n; i++)
            {
                var b = r.Buckets[i];
                Lines.Add(new AgingLine
                {
                    Bucket = b.Label, Records = b.Records.ToString("N0", CultureInfo.CurrentCulture), Amount = r.HasAmount ? Money(b.Amount) : null,
                    Share = Share(r.HasAmount ? b.Amount : b.Records, r.HasAmount ? r.TotalAmount : r.Records),
                    Level = i == 0 ? 1 : n >= 4 && i >= n - 2 ? 3 : n >= 4 && i == n - 3 ? 2 : 0
                });
            }
            if (r.NoDate > 0)
                Lines.Add(new AgingLine { Bucket = AgingResult.NoDateLabel, Records = r.NoDate.ToString("N0", CultureInfo.CurrentCulture), Amount = r.HasAmount ? Money(r.NoDateAmount) : null, Share = Share(r.HasAmount ? r.NoDateAmount : r.NoDate, r.HasAmount ? r.TotalAmount : r.Records), Level = 2 });
            Lines.Add(new AgingLine { Bucket = "Total", Records = r.Records.ToString("N0", CultureInfo.CurrentCulture), Amount = r.HasAmount ? Money(r.TotalAmount) : null, Share = "100%" });

            foreach (var g in r.Groups.Take(15))
            {
                double overdue = 0;
                for (int i = 1; i < n; i++) overdue += r.HasAmount ? g.Amounts[i] : g.Counts[i];   // every bucket except "Not due"
                GroupLines.Add(new AgingGroupLine
                {
                    Name = g.Name,
                    Total = r.HasAmount ? Money(g.Total) : g.Records.ToString("N0", CultureInfo.CurrentCulture),
                    Overdue = r.HasAmount ? Money(overdue) : overdue.ToString("N0", CultureInfo.CurrentCulture),
                    Oldest = g.MaxDays > 0 ? g.MaxDays.ToString("N0", CultureInfo.CurrentCulture) : "-"
                });
            }
            foreach (var w in r.Warnings) Warnings.Add(w);
            ResultText = $"{r.Records:N0} record(s) aged as of {r.Spec.AsOf.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture)}" + (r.FilteredOut > 0 ? $" ({r.FilteredOut:N0} left out by the status/amount/filter choices)." : ".");
            KeyText = $"Overdue: {r.OverdueRecords:N0} record(s)" + (r.HasAmount ? $", {Money(r.OverdueAmount)}" : string.Empty)
                      + $"  |  Average {r.AverageDaysOverdue:N0} day(s) overdue  |  Oldest {r.MaxDays:N0} day(s)";
            if (r.Groups.Count > 15) Warnings.Add($"The pane shows the 15 largest of {r.Groups.Count:N0} {r.Spec.GroupColumn} values; the sheet lists all.");
            OnPropertyChanged(nameof(HasResult));
            OnPropertyChanged(nameof(HasGroups));
            OnPropertyChanged(nameof(AmountHeader));
            OnPropertyChanged(nameof(GroupTitle));
        }

        private static string Share(double part, double total) => Math.Abs(total) < 1e-9 ? "-" : (part / total).ToString("0.0%", CultureInfo.CurrentCulture);
    }
}
