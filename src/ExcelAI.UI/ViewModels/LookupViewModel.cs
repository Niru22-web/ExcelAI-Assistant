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
    public sealed class LookupKeyRow : ObservableObject
    {
        private string _a, _b;
        private readonly Action _changed;
        public LookupKeyRow(IReadOnlyList<string> optionsA, IReadOnlyList<string> optionsB, string a, string b, Action changed, Action<LookupKeyRow> remove)
        {
            OptionsA = optionsA; OptionsB = optionsB; _a = a; _b = b; _changed = changed;
            RemoveCommand = new RelayCommand(() => remove(this));
        }
        public IReadOnlyList<string> OptionsA { get; }
        public IReadOnlyList<string> OptionsB { get; }
        public ICommand RemoveCommand { get; }
        public string A { get => _a; set { if (value != null && Set(ref _a, value)) _changed(); } }
        public string B { get => _b; set { if (value != null && Set(ref _b, value)) _changed(); } }
    }

    /// <summary>Multi-condition lookup: bring columns from a source sheet / file where several columns match (optionally as of a date).</summary>
    public sealed class LookupViewModel : ObservableObject
    {
        public const string None = "(none)";
        public static IReadOnlyList<string> MultipleChoices { get; } = new[] { "Take the first match", "Take the last match", "Add them up (sum)", "Count them", "List them all (joined)" };
        private readonly ShellViewModel _shell;
        private string _target, _source, _dateA = None, _dateB = None, _multiple = MultipleChoices[0], _notFound, _loadedText, _resultText;
        private bool _asOf, _formulas;
        private SourceTable _tTable, _sTable;
        private LookupResult _result;
        private int _version;

        public LookupViewModel(ShellViewModel shell)
        {
            _shell = shell;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            AddFileCommand = new RelayCommand(() => { var f = _shell.AddFile(); if (f != null) { LoadSheets(); SourceSheet = f; } }, () => !shell.IsBusy);
            AddKeyCommand = new RelayCommand(() => AddKey(null), () => HasTables);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && CanRun);
            ApplyCommand = new AsyncCommand(ApplyAsync, () => !shell.IsBusy && CanRun);
        }

        public ObservableCollection<string> TargetSheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> SourceSheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<LookupKeyRow> Keys { get; } = new ObservableCollection<LookupKeyRow>();
        public ObservableCollection<PickColumn> Bring { get; } = new ObservableCollection<PickColumn>();
        public ObservableCollection<string> TargetOptional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> SourceOptional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> Samples { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public IReadOnlyList<string> MultipleOptions => MultipleChoices;
        public ICommand LoadSheetsCommand { get; }
        public ICommand AddFileCommand { get; }
        public ICommand AddKeyCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand ApplyCommand { get; }

        public string TargetSheet { get => _target; set { if (value != null && Set(ref _target, value)) _ = LoadAsync(); } }
        public string SourceSheet { get => _source; set { if (value != null && Set(ref _source, value)) _ = LoadAsync(); } }
        public bool HasTables => _tTable != null && _sTable != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool AsOf { get => _asOf; set { if (Set(ref _asOf, value)) Changed(); } }
        public string DateA { get => _dateA; set { if (value != null && Set(ref _dateA, value)) Changed(); } }
        public string DateB { get => _dateB; set { if (value != null && Set(ref _dateB, value)) Changed(); } }
        public string Multiple { get => _multiple; set { if (value != null && Set(ref _multiple, value)) Changed(); } }
        public string NotFound { get => _notFound; set { if (Set(ref _notFound, value)) Changed(); } }
        public bool Formulas { get => _formulas; set { if (Set(ref _formulas, value)) Changed(); } }
        public bool CanUseFormulas
        {
            get
            {
                try { return _shell.Services.Host.GetCapabilities().XLookup && !_shell.IsFile(_source); }
                catch (Exception) { return false; }
            }
        }
        public string FormulaNote => CanUseFormulas ? "Formulas update when either sheet changes (first match, no as-of date)." : "Formulas need XLOOKUP (Excel 2021 / Microsoft 365) and a source sheet in this workbook; values are written.";
        public bool CanRun => HasTables && Keys.Count > 0 && Keys.All(k => !string.IsNullOrEmpty(k.A) && !string.IsNullOrEmpty(k.B)) && Bring.Any(b => b.IsSelected);
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }

        private void Changed()
        {
            if (_result != null) { _result = null; Samples.Clear(); Warnings.Clear(); ResultText = null; OnPropertyChanged(nameof(HasResult)); }
            OnPropertyChanged(nameof(CanRun));
            CommandManager.InvalidateRequerySuggested();
        }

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

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            Sync(TargetSheets, names);
            Sync(SourceSheets, names.Concat(_shell.FileNames).ToList());
            bool load = false;
            if (_target == null || !names.Contains(_target))
            {
                var active = _shell.Context?.SheetName;
                _target = names.Contains(active) ? active : names.FirstOrDefault();
                OnPropertyChanged(nameof(TargetSheet)); load = true;
            }
            if (_source == null || !SourceSheets.Contains(_source))
            {
                _source = names.FirstOrDefault(n => n != _target && System.Text.RegularExpressions.Regex.IsMatch(n, "master|rate|price|list|mapping|lookup", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) ?? names.FirstOrDefault(n => n != _target);
                OnPropertyChanged(nameof(SourceSheet)); load = true;
            }
            OnPropertyChanged(nameof(CanUseFormulas)); OnPropertyChanged(nameof(FormulaNote));
            if (load || _tTable == null) _ = LoadAsync();
        }

        private async Task LoadAsync()
        {
            int version = ++_version;
            await Dispatcher.Yield(DispatcherPriority.Background);
            if (version != _version) return;
            _tTable = _sTable = null;
            Keys.Clear(); Bring.Clear();
            LoadedText = null;
            Changed();
            OnPropertyChanged(nameof(HasTables));
            if (_target == null || _source == null) return;
            if (string.Equals(_target, _source, StringComparison.OrdinalIgnoreCase)) { LoadedText = "Choose two different sheets."; return; }
            SourceTable t = null, s = null;
            string tn = _target, sn = _source;
            await _shell.RunAsync("Reading both sheets...", (ct, progress) => { t = _shell.Services.Host.ReadSheetTable(tn); s = _shell.ReadTable(sn); return Task.CompletedTask; });
            if (t == null || s == null || version != _version) return;
            _tTable = t; _sTable = s;
            var ht = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var hs = s.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            Sync(TargetOptional, new[] { None }.Concat(ht).ToList());
            Sync(SourceOptional, new[] { None }.Concat(hs).ToList());
            foreach (var k in LookupMerger.SuggestKeys(t, s)) AddKey(k);
            if (Keys.Count == 0) AddKey(null);
            var keyCols = new HashSet<string>(Keys.Select(k => k.B), StringComparer.OrdinalIgnoreCase);
            foreach (var h in hs) Bring.Add(new PickColumn(h, !keyCols.Contains(h) && !ht.Contains(h, StringComparer.OrdinalIgnoreCase) && !Reconciler.IsDateColumn(s, h), Changed));
            _dateA = ht.FirstOrDefault(h => Reconciler.IsDateColumn(t, h)) ?? None;
            _dateB = hs.FirstOrDefault(h => Reconciler.IsDateColumn(s, h)) ?? None;
            OnPropertyChanged(nameof(DateA)); OnPropertyChanged(nameof(DateB));
            LoadedText = $"{t.Name}: {t.RowCount:N0} rows.  {s.Name}: {s.RowCount:N0} rows. Columns already in {t.Name} are not ticked.";
            OnPropertyChanged(nameof(HasTables)); OnPropertyChanged(nameof(CanUseFormulas)); OnPropertyChanged(nameof(FormulaNote));
            Changed();
        }

        private void AddKey(ColumnPair p)
        {
            var ta = TargetOptional.Skip(1).ToList();
            var sb = SourceOptional.Skip(1).ToList();
            Keys.Add(new LookupKeyRow(ta, sb, p?.A ?? ta.FirstOrDefault(), p?.B ?? sb.FirstOrDefault(), Changed, k => { Keys.Remove(k); Changed(); }));
            Changed();
        }

        private LookupSpec BuildSpec() => new LookupSpec
        {
            TargetName = _target, SourceName = _source, Keys = Keys.Select(k => new ColumnPair(k.A, k.B)).ToList(),
            AsOfDate = _asOf && _dateA != None && _dateB != None ? new ColumnPair(_dateA, _dateB) : null,
            Bring = Bring.Where(b => b.IsSelected).Select(b => b.Name).ToList(),
            Multiple = (LookupMultiple)Math.Max(0, MultipleChoices.ToList().IndexOf(_multiple)),
            NotFound = string.IsNullOrEmpty(_notFound) ? null : _notFound, Formulas = _formulas && CanUseFormulas
        };

        private LookupResult Run()
        {
            try { return LookupMerger.Lookup(_tTable, _sTable, BuildSpec()); }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return null; }
        }

        private async Task PreviewAsync()
        {
            await _shell.RunAsync("Looking up...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                var r = Run();
                if (r != null) Show(r);
            });
        }

        private static string Cell(ExtractField f, object v)
        {
            if (!(v is double d)) return v?.ToString() ?? "-";
            bool date = f.NumberFormat != null && f.NumberFormat.IndexOf("yy", StringComparison.OrdinalIgnoreCase) >= 0 && d > 0 && d < 2958466;
            return date ? DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.CurrentCulture) : d.ToString("#,##0.##", CultureInfo.CurrentCulture);
        }

        private void Show(LookupResult r)
        {
            Changed();
            _result = r;
            var keyCols = r.Spec.Keys.Select(k => Array.FindIndex(r.Target.Headers, h => string.Equals(h, k.A, StringComparison.OrdinalIgnoreCase))).ToList();
            for (int row = 0, shown = 0; row < r.Target.RowCount && shown < 20; row++)
            {
                if (keyCols.All(c => r.Target.Rows[row, c] == null)) continue;
                shown++;
                string keys = string.Join(", ", keyCols.Select(c => TextExtractor.CellText(r.Target.Rows[row, c])));
                string vals = string.Join(", ", r.Fields.Select((f, i) => $"{f.Name} {Cell(f, r.Values[row, i])}"));
                Samples.Add($"Row {r.Target.SheetRow(row)}: {keys}  ->  {vals}");
            }
            foreach (var w in r.Warnings) Warnings.Add(w);
            ResultText = $"{r.Matched:N0} of {r.RowsChecked:N0} row(s) matched in {r.Spec.SourceName}.";
            OnPropertyChanged(nameof(HasResult));
        }

        private async Task ApplyAsync()
        {
            var r = Run();
            if (r == null) return;
            Show(r);
            var existing = r.Fields.Select(f => f.Name).Where(n => _tTable.Headers.Any(h => string.Equals(h?.Trim(), n, StringComparison.OrdinalIgnoreCase))).ToList();
            string msg = $"Add {string.Join(", ", r.Fields.Select(f => f.Name))} to the right of the data on {_target}" + (r.Spec.Formulas ? " as XLOOKUP formulas" : " as values") + $" ({r.Matched:N0} of {r.RowsChecked:N0} rows matched)?\n\nExisting cells are not changed.";
            if (existing.Count > 0) msg += $"\n\n{_target} already has the column(s) {string.Join(", ", existing)}. Their values will be REPLACED.";
            if (!_shell.Services.Dialogs.Confirm(existing.Count > 0 ? "Replace columns?" : "Add the columns?", msg)) return;
            r.Spec.ReplaceExisting = existing.Count > 0;
            await _shell.RunAsync("Writing...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteLookup(r);
                _shell.Services.Record("formula", $"Lookup {r.Spec.SourceName} into {r.Spec.TargetName}", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(2)) : string.Empty));
                if (op.Success) _tTable = _shell.Services.Host.ReadSheetTable(_target);
                return Task.CompletedTask;
            });
        }
    }
}
