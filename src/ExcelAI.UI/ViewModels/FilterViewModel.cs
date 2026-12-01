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
    /// <summary>One condition line: column, operator and value(s), with a hint of the column's values.</summary>
    public sealed class FilterConditionRow : ObservableObject
    {
        public static IReadOnlyList<string> OperatorTexts { get; } = RowFilter.Operators.Select(o => o.Text).ToList();
        private string _column, _op = OperatorTexts[0], _value, _value2, _hint;
        private readonly Action _changed;
        private readonly Func<string, string> _hintFor;

        public FilterConditionRow(IReadOnlyList<string> columns, Action changed, Action<FilterConditionRow> remove, Func<string, string> hintFor)
        {
            Columns = columns; _changed = changed; _hintFor = hintFor;
            RemoveCommand = new RelayCommand(() => remove(this));
        }

        public IReadOnlyList<string> Columns { get; }
        public IReadOnlyList<string> Operators => OperatorTexts;
        public ICommand RemoveCommand { get; }
        public string Column { get => _column; set { if (value != null && Set(ref _column, value)) { Hint = _hintFor(value); _changed(); } } }
        public string Operator
        {
            get => _op;
            set { if (value != null && Set(ref _op, value)) { OnPropertyChanged(nameof(ShowValue)); OnPropertyChanged(nameof(ShowValue2)); OnPropertyChanged(nameof(ValueTip)); _changed(); } }
        }
        public string Value { get => _value; set { if (Set(ref _value, value)) _changed(); } }
        public string Value2 { get => _value2; set { if (Set(ref _value2, value)) _changed(); } }
        public string Hint { get => _hint; private set => Set(ref _hint, value); }
        public FilterOp Op => RowFilter.Operators.First(o => o.Text == _op).Op;
        public bool ShowValue => RowFilter.NeedsValue(Op);
        public bool ShowValue2 => Op == FilterOp.Between;
        public string ValueTip => Op == FilterOp.OneOf || Op == FilterOp.NotOneOf ? "Several values separated by commas, e.g. Pending, Partially Paid" : "A text, a number or a date like 01-04-2026";

        public FilterCondition ToCondition() => new FilterCondition { Column = _column, Op = Op, Value = _value, Value2 = _value2 };

        internal void Load(FilterCondition c)
        {
            _column = c.Column; _op = RowFilter.OpText(c.Op); _value = c.Value; _value2 = c.Value2;
            Hint = _hintFor(_column);
            foreach (var p in new[] { nameof(Column), nameof(Operator), nameof(Value), nameof(Value2), nameof(ShowValue), nameof(ShowValue2), nameof(ValueTip) }) OnPropertyChanged(p);
        }
    }

    /// <summary>Filter records on several conditions (all / any) and copy them to a new sheet or mark them in a new column.</summary>
    public sealed class FilterViewModel : ObservableObject
    {
        private const string KeySaved = "filter.saved";
        private readonly ShellViewModel _shell;
        private string _sheet, _loadedText, _resultText, _flagName = "Matches filter", _saveName, _selectedSaved;
        private bool _all = true, _toFlag, _visibleOnly, _applying;
        private SourceTable _table;
        private FilterResult _result;
        private int _loadVersion;
        private readonly List<string> _columns = new List<string>();

        public FilterViewModel(ShellViewModel shell)
        {
            _shell = shell;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            AddConditionCommand = new RelayCommand(() => AddRow(null), () => _table != null);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && CanRun);
            ApplyCommand = new AsyncCommand(ApplyAsync, () => !shell.IsBusy && CanRun);
            SaveCommand = new RelayCommand(Save, () => !string.IsNullOrWhiteSpace(_saveName) && Conditions.Count > 0);
            DeleteSavedCommand = new RelayCommand(DeleteSaved, () => _selectedSaved != null);
            LoadSaved();
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<FilterConditionRow> Conditions { get; } = new ObservableCollection<FilterConditionRow>();
        public ObservableCollection<string> SavedFilters { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> CountLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> SampleRows { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand AddConditionCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand ApplyCommand { get; }
        public ICommand SaveCommand { get; }
        public ICommand DeleteSavedCommand { get; }

        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public bool HasTable => _table != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool MatchAll { get => _all; set { if (Set(ref _all, value)) { OnPropertyChanged(nameof(MatchAny)); Changed(); } } }
        public bool MatchAny { get => !_all; set => MatchAll = !value; }
        public bool ToFlag { get => _toFlag; set { if (Set(ref _toFlag, value)) { OnPropertyChanged(nameof(ToSheet)); Changed(); } } }
        public bool ToSheet { get => !_toFlag; set => ToFlag = !value; }
        public string FlagName { get => _flagName; set { if (Set(ref _flagName, value)) Changed(); } }
        public bool VisibleOnly { get => _visibleOnly; set { if (Set(ref _visibleOnly, value)) Changed(); } }
        public string SaveName { get => _saveName; set { if (Set(ref _saveName, value)) CommandManager.InvalidateRequerySuggested(); } }
        public string SelectedSaved { get => _selectedSaved; set { if (Set(ref _selectedSaved, value) && value != null) ApplySaved(value); } }
        public bool HasSaved => SavedFilters.Count > 0;
        public bool CanRun => _table != null && Conditions.Count > 0 && Conditions.All(c => !string.IsNullOrEmpty(c.Column));
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string DescriptionText => Conditions.Count == 0 ? "Add a condition." : RowFilter.Describe(new FilterSpec { MatchAll = _all, Conditions = Conditions.Select(c => c.ToCondition()).ToList() });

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
                _sheet = names.Contains(active) ? active : names.FirstOrDefault();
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
                _columns.Clear();
                _columns.AddRange(t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase));
                LoadedText = $"{sheet}: {t.RowCount:N0} record(s), {_columns.Count} column(s).";
                // Keep conditions whose columns still exist (a saved filter fits the next month's sheet); else start with one.
                var keep = Conditions.Select(c => c.ToCondition()).Where(c => _columns.Contains(c.Column, StringComparer.OrdinalIgnoreCase)).ToList();
                Conditions.Clear();
                foreach (var c in keep) AddRow(c);
                if (Conditions.Count == 0) AddRow(null);
                return Task.CompletedTask;
            });
            if (_table == null) LoadedText = null;
            OnPropertyChanged(nameof(HasTable));
            Changed();
        }

        private void AddRow(FilterCondition c)
        {
            var row = new FilterConditionRow(_columns.ToList(), Changed, r => { Conditions.Remove(r); Changed(); }, Hint);
            if (c != null) row.Load(c);
            else row.Column = _columns.FirstOrDefault(h => System.Text.RegularExpressions.Regex.IsMatch(h, "status|type|center|centre|category|department", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) ?? _columns.FirstOrDefault();
            Conditions.Add(row);
            Changed();
        }

        /// <summary>What the column holds: its most common values, or its number / date range.</summary>
        private string Hint(string column)
        {
            if (_table == null || column == null) return null;
            int c = Array.FindIndex(_table.Headers, h => string.Equals(h, column, StringComparison.OrdinalIgnoreCase));
            if (c < 0) return null;
            if (Reconciler.IsDateColumn(_table, column))
            {
                var d = Enumerable.Range(0, _table.RowCount).Select(r => Reconciler.DateSerial(_table.Rows[r, c])).Where(x => x.HasValue).Select(x => x.Value).ToList();
                return d.Count == 0 ? null : $"Dates {DateTime.FromOADate(d.Min()):dd-MM-yyyy} to {DateTime.FromOADate(d.Max()):dd-MM-yyyy}";
            }
            var values = ColumnSplitter.DistinctValues(_table, column).Where(v => v.Key.Length > 0).ToList();
            var nums = Enumerable.Range(0, _table.RowCount).Select(r => Reconciler.NumberValue(_table.Rows[r, c])).Where(x => x.HasValue).Select(x => x.Value).ToList();
            if (nums.Count > 0 && nums.Count * 10 >= values.Sum(v => v.Count) * 8 && values.Count > 12)
                return $"Numbers {nums.Min().ToString("N0", CultureInfo.CurrentCulture)} to {nums.Max().ToString("N0", CultureInfo.CurrentCulture)}";
            var top = values.OrderByDescending(v => v.Count).Take(8).Select(v => $"{v.Value} ({v.Count:N0})").ToList();
            return top.Count == 0 ? null : (values.Count > 8 ? $"{values.Count:N0} values, e.g. " : "Values: ") + string.Join(", ", top);
        }

        private void Changed()
        {
            // An edited filter is no longer the saved one: clear the choice so choosing it again reloads it.
            if (!_applying && _selectedSaved != null) { _selectedSaved = null; OnPropertyChanged(nameof(SelectedSaved)); }
            ClearResult();
            OnPropertyChanged(nameof(CanRun));
            OnPropertyChanged(nameof(DescriptionText));
            CommandManager.InvalidateRequerySuggested();
        }

        private void ClearResult()
        {
            if (_result == null && SampleRows.Count == 0) return;
            _result = null;
            CountLines.Clear(); SampleRows.Clear(); Warnings.Clear();
            ResultText = null;
            OnPropertyChanged(nameof(HasResult));
        }

        private FilterSpec BuildSpec()
        {
            var spec = new FilterSpec
            {
                MatchAll = _all, Conditions = Conditions.Select(c => c.ToCondition()).ToList(),
                Target = _toFlag ? FilterTarget.FlagColumn : FilterTarget.NewSheet, FlagName = string.IsNullOrWhiteSpace(_flagName) ? "Matches filter" : _flagName.Trim()
            };
            if (_visibleOnly) spec.ExcludedSheetRows = _shell.Services.Host.GetHiddenRows(_table.Name, _table.FirstDataRow, _table.FirstDataRow + _table.RowCount - 1);
            return spec;
        }

        private FilterResult Run(System.Threading.CancellationToken ct)
        {
            try { return RowFilter.Apply(_table, BuildSpec(), ct); }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return null; }
        }

        private async Task PreviewAsync()
        {
            await _shell.RunAsync("Filtering...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                var r = Run(ct);
                if (r != null) Show(r);
            });
        }

        private async Task ApplyAsync()
        {
            FilterResult r = null;
            await _shell.RunAsync("Filtering...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                r = Run(ct);
                if (r != null) Show(r);
            });
            if (r == null) return;
            if (r.Spec.Target == FilterTarget.FlagColumn)
            {
                bool exists = _table.Headers.Any(h => string.Equals(h?.Trim(), r.Spec.FlagName, StringComparison.OrdinalIgnoreCase));
                string msg = $"Add the column \"{r.Spec.FlagName}\" to the right of the data on {_table.Name}, with Yes for the {r.Rows.Count:N0} matching record(s) and No for the others?\n\nExisting cells are not changed.";
                if (exists) msg += $"\n\n{_table.Name} already has a column \"{r.Spec.FlagName}\". Its values will be REPLACED.";
                if (!_shell.Services.Dialogs.Confirm(exists ? "Replace the column?" : "Mark the records?", msg)) return;
                r.Spec.ReplaceExisting = exists;
            }
            await _shell.RunAsync("Writing...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteFilter(r);
                _shell.Services.Record("automation", $"Filter {_table.Name}: {r.Description}", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(3)) : string.Empty));
                if (op.Success && r.Spec.Target == FilterTarget.FlagColumn) _table = _shell.Services.Host.ReadSheetTable(_table.Name);   // knows the new column next time
                return Task.CompletedTask;
            });
        }

        private void Show(FilterResult r)
        {
            ClearResult();
            _result = r;
            var t = r.Source;
            for (int i = 0; i < r.Spec.Conditions.Count; i++)
            {
                var c = r.Spec.Conditions[i];
                CountLines.Add($"{c.Column} {RowFilter.OpText(c.Op)}{(RowFilter.NeedsValue(c.Op) ? " " + c.Value : string.Empty)}{(c.Op == FilterOp.Between ? " and " + c.Value2 : string.Empty)}: {r.PerCondition[i]:N0}");
            }
            // Sample rows: the filtered columns first, then the first columns of the sheet.
            var cols = r.Spec.Conditions.Select(c => Array.FindIndex(t.Headers, h => string.Equals(h, c.Column, StringComparison.OrdinalIgnoreCase)))
                .Concat(Enumerable.Range(0, t.Headers.Length)).Where(c => c >= 0).Distinct().Take(5).ToList();
            foreach (int row in r.Rows.Take(25))
                SampleRows.Add($"Row {t.SheetRow(row)}: " + string.Join("  |  ", cols.Select(c => $"{t.Headers[c]}: {Show(t, row, c)}")));
            foreach (var w in r.Warnings) Warnings.Add(w);
            ResultText = $"{r.Rows.Count:N0} of {r.RowsChecked:N0} record(s) meet the filter.";
            OnPropertyChanged(nameof(HasResult));
            CommandManager.InvalidateRequerySuggested();
        }

        private static string Show(SourceTable t, int r, int c)
        {
            var v = t.Rows[r, c];
            if (v is double d && Reconciler.IsDateColumn(t, t.Headers[c])) return DateTime.FromOADate(d).ToString("dd-MM-yyyy", CultureInfo.InvariantCulture);
            if (v is double n) return n.ToString("#,##0.##", CultureInfo.CurrentCulture);
            return TextExtractor.CellText(v) ?? string.Empty;
        }

        // ---- Saved filters ------------------------------------------------------------------------------

        private List<string> SavedLines() => (_shell.Services.Settings.Get(KeySaved) ?? string.Empty).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).ToList();

        private void LoadSaved()
        {
            SavedFilters.Clear();
            foreach (var l in SavedLines()) { var (name, _) = RowFilter.Deserialize(l); if (name != null) SavedFilters.Add(name); }
            OnPropertyChanged(nameof(HasSaved));
        }

        private void Save()
        {
            var name = _saveName.Trim();
            var spec = new FilterSpec { MatchAll = _all, Conditions = Conditions.Select(c => c.ToCondition()).ToList() };
            var lines = SavedLines().Where(l => !string.Equals(RowFilter.Deserialize(l).Name, name, StringComparison.OrdinalIgnoreCase)).ToList();
            lines.Add(RowFilter.Serialize(name, spec));
            _shell.Services.Settings.Set(KeySaved, string.Join("\n", lines));
            LoadSaved();
            _selectedSaved = SavedFilters.FirstOrDefault(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase));
            OnPropertyChanged(nameof(SelectedSaved));
            _shell.ShowBanner(BannerKind.Success, $"Saved the filter \"{name}\". Choose it from Saved filters next time.");
        }

        private void DeleteSaved()
        {
            var name = _selectedSaved;
            _shell.Services.Settings.Set(KeySaved, string.Join("\n", SavedLines().Where(l => !string.Equals(RowFilter.Deserialize(l).Name, name, StringComparison.OrdinalIgnoreCase))));
            _selectedSaved = null;
            OnPropertyChanged(nameof(SelectedSaved));
            LoadSaved();
        }

        private void ApplySaved(string name)
        {
            var line = SavedLines().FirstOrDefault(l => string.Equals(RowFilter.Deserialize(l).Name, name, StringComparison.OrdinalIgnoreCase));
            if (line == null) return;
            var (_, spec) = RowFilter.Deserialize(line);
            var missing = spec.Conditions.Where(c => !_columns.Contains(c.Column, StringComparer.OrdinalIgnoreCase)).Select(c => c.Column).ToList();
            _applying = true;
            try
            {
                _all = spec.MatchAll;
                OnPropertyChanged(nameof(MatchAll)); OnPropertyChanged(nameof(MatchAny));
                Conditions.Clear();
                foreach (var c in spec.Conditions.Where(c => _columns.Contains(c.Column, StringComparer.OrdinalIgnoreCase))) AddRow(c);
                _saveName = name;
                OnPropertyChanged(nameof(SaveName));
                Changed();
            }
            finally { _applying = false; }
            if (missing.Count > 0) _shell.ShowBanner(BannerKind.Warning, $"{_sheet} has no column {string.Join(", ", missing)}; those conditions were left out.");
        }
    }
}
