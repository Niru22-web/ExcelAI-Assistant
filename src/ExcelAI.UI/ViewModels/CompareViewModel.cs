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
    public sealed class CompareSourceRow : ObservableObject
    {
        private string _sheet, _key, _value = CompareViewModel.None;
        private readonly CompareViewModel _owner;
        public CompareSourceRow(CompareViewModel owner, ObservableCollection<string> sheets)
        {
            _owner = owner; Sheets = sheets;
            RemoveCommand = new RelayCommand(() => owner.Remove(this), () => owner.Sources.Count > 2);
        }
        public ObservableCollection<string> Sheets { get; }
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Optional { get; } = new ObservableCollection<string> { CompareViewModel.None };
        public ICommand RemoveCommand { get; }
        public SourceTable Table { get; private set; }
        public string Info { get; private set; }
        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public string KeyColumn { get => _key; set { if (value != null && Set(ref _key, value)) _owner.Changed(); } }
        public string ValueColumn { get => _value; set { if (value != null && Set(ref _value, value)) _owner.Changed(); } }

        public async Task LoadAsync()
        {
            Table = null;
            await Dispatcher.Yield(DispatcherPriority.Background);
            try { Table = _owner.Shell.ReadTable(_sheet); }
            catch (UserFacingException ex) { _owner.Shell.ShowBanner(BannerKind.Warning, ex.Message); }
            Columns.Clear(); Optional.Clear(); Optional.Add(CompareViewModel.None);
            if (Table != null)
            {
                foreach (var h in Table.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase)) { Columns.Add(h); Optional.Add(h); }
                _key = _owner.SuggestKey(Table);
                _value = Columns.FirstOrDefault(h => Regex.IsMatch(h, "amount|amt|value|total|balance|qty|quantity", RegexOptions.IgnoreCase)) ?? CompareViewModel.None;
                Info = $"{Table.RowCount:N0} rows";
            }
            else Info = null;
            OnPropertyChanged(nameof(KeyColumn)); OnPropertyChanged(nameof(ValueColumn)); OnPropertyChanged(nameof(Info));
            _owner.Changed();
        }
    }

    /// <summary>Compare three or more sheets / files on a key: missing in which, and whether a value agrees.</summary>
    public sealed class CompareViewModel : ObservableObject
    {
        public const string None = "(none)";
        private readonly ShellViewModel _shell;
        private string _tolerance = "0.01", _resultText;
        private CompareResult _result;

        public CompareViewModel(ShellViewModel shell)
        {
            _shell = shell;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            AddSourceCommand = new RelayCommand(() => AddSource(null), () => Sources.Count < 10);
            AddFileCommand = new RelayCommand(() => { var f = _shell.AddFile(); if (f != null) { LoadSheets(); AddSource(f); } }, () => Sources.Count < 10);
            CompareCommand = new AsyncCommand(CompareAsync, () => !shell.IsBusy && CanRun);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _result != null);
        }

        internal ShellViewModel Shell => _shell;
        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<CompareSourceRow> Sources { get; } = new ObservableCollection<CompareSourceRow>();
        public ObservableCollection<string> StatusLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Problems { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand AddSourceCommand { get; }
        public ICommand AddFileCommand { get; }
        public ICommand CompareCommand { get; }
        public ICommand CreateCommand { get; }
        public string Tolerance { get => _tolerance; set { if (Set(ref _tolerance, value)) Changed(); } }
        public bool CanRun => Sources.Count >= 2 && Sources.All(s => s.Table != null && !string.IsNullOrEmpty(s.KeyColumn));
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }

        internal void Changed()
        {
            if (_result != null) { _result = null; StatusLines.Clear(); Problems.Clear(); Warnings.Clear(); ResultText = null; OnPropertyChanged(nameof(HasResult)); }
            OnPropertyChanged(nameof(CanRun));
            CommandManager.InvalidateRequerySuggested();
        }

        internal string SuggestKey(SourceTable t)
        {
            // The same key column name as the first source if there is one, else an ID-like column.
            var first = Sources.FirstOrDefault(s => s.Table != null && s.Table != t)?.KeyColumn;
            if (first != null)
            {
                var pair = Reconciler.SuggestPairs(new[] { first }, t.Headers).FirstOrDefault();
                if (pair?.B != null) return pair.B;
            }
            return t.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h) && Regex.IsMatch(h, @"\b(id|no|number|code|ref|invoice|bill|txn|utr|item|sku|employee|emp|customer|account)\b", RegexOptions.IgnoreCase))
                   ?? t.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h));
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase) && !n.StartsWith("Compare ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            var all = names.Concat(_shell.FileNames).ToList();
            for (int i = Sheets.Count - 1; i >= 0; i--) if (!all.Contains(Sheets[i])) Sheets.RemoveAt(i);
            foreach (var n in all) if (!Sheets.Contains(n)) Sheets.Add(n);
            if (Sources.Count == 0) foreach (var n in names.Take(3)) AddSource(n);
        }

        private void AddSource(string sheet)
        {
            var row = new CompareSourceRow(this, Sheets);
            Sources.Add(row);
            row.Sheet = sheet ?? Sheets.FirstOrDefault(n => Sources.All(s => s.Sheet != n)) ?? Sheets.FirstOrDefault();
            Changed();
        }

        internal void Remove(CompareSourceRow row) { Sources.Remove(row); Changed(); }

        private CompareResult Run()
        {
            double tol = double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.CurrentCulture, out var t) || double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.InvariantCulture, out t) ? t : 0.01;
            var names = Sources.Select(s => s.Sheet).ToList();
            if (names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Count) { _shell.ShowBanner(BannerKind.Warning, "Choose a different sheet or file for every source."); return null; }
            try
            {
                return MultiCompare.Compare(Sources.Select(s => new CompareSource
                {
                    Name = s.Sheet.EndsWith(ShellViewModel.FileSuffix, StringComparison.Ordinal) ? s.Sheet.Substring(0, s.Sheet.Length - ShellViewModel.FileSuffix.Length) : s.Sheet,
                    Table = s.Table, KeyColumn = s.KeyColumn, ValueColumn = s.ValueColumn == None ? null : s.ValueColumn
                }).ToList(), tol);
            }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return null; }
        }

        private async Task CompareAsync()
        {
            await _shell.RunAsync("Comparing...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                var r = Run();
                if (r == null) return;
                Changed();
                _result = r;
                foreach (var g in r.Lines.GroupBy(l => l.Status).OrderByDescending(g => g.First().Problem).ThenByDescending(g => g.Count())) StatusLines.Add($"{g.Key}: {g.Count():N0}");
                foreach (var l in r.Lines.Where(l => l.Problem).Take(50))
                    Problems.Add($"{l.Key}: {l.Status}" + (r.HasValues ? "  (" + string.Join(" / ", l.Values.Select(v => v is double d ? d.ToString("#,##0.##", CultureInfo.CurrentCulture) : v?.ToString() ?? "-")) + ")" : string.Empty));
                foreach (var w in r.Warnings) Warnings.Add(w);
                ResultText = $"{r.Lines.Count:N0} key(s) across {r.Sources.Count} sources; {r.Lines.Count(l => l.Problem):N0} need attention.";
                OnPropertyChanged(nameof(HasResult));
                CommandManager.InvalidateRequerySuggested();
            });
        }

        private async Task CreateAsync()
        {
            var r = _result;
            await _shell.RunAsync("Writing the comparison...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteCompare(r);
                _shell.Services.Record("reconcile", "Compare " + string.Join(", ", r.Sources.Select(s => s.Name)), op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(2)) : string.Empty));
                return Task.CompletedTask;
            });
        }
    }
}
