using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class SplitValueItem : ObservableObject
    {
        private bool _selected;
        private readonly Action _changed;
        public SplitValueItem(string key, string value, int count, Action changed) { Key = key; Value = value; Count = count; _changed = changed; }
        public string Key { get; }
        public string Value { get; }
        public int Count { get; }
        public string CountText => Count.ToString("N0", CultureInfo.CurrentCulture);
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _changed(); } }
    }

    public sealed class SplitResultLine
    {
        public string Value { get; set; }
        public string Output { get; set; }
        public string Rows { get; set; }
    }

    /// <summary>Column Split: one worksheet or one Excel file per value of a column, keeping headers, formats and safe formulas.</summary>
    public sealed class SplitViewModel : ObservableObject
    {
        private const string KeyFolder = "split.folder", KeyTarget = "split.target", KeyZip = "split.zip", KeyKeep = "split.keepFiles";
        private readonly ShellViewModel _shell;
        private string _sheet, _column, _search, _prefix, _folder, _loadedText, _resultText;
        private bool _includeBlanks = true, _visibleOnly, _toFiles, _zip, _keepFiles = true;
        private SourceTable _table;
        private List<SplitValueItem> _values = new List<SplitValueItem>();
        private int _loadVersion;

        public SplitViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _folder = s.Get(KeyFolder, Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
            _toFiles = s.Get(KeyTarget) == "files";
            _zip = s.Get(KeyZip) == "1";
            _keepFiles = s.Get(KeyKeep, "1") != "0";
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            BrowseCommand = new RelayCommand(() =>
            {
                var f = _shell.Services.Dialogs.PickFolder("Choose the folder for the split files", _folder);
                if (f != null) Folder = f;
            });
            SelectVisibleCommand = new RelayCommand(() => { foreach (var v in VisibleValues) v.IsSelected = true; });
            ClearValuesCommand = new RelayCommand(() => { foreach (var v in _values) v.IsSelected = false; });
            SplitCommand = new AsyncCommand(SplitAsync, () => !shell.IsBusy && _table != null && !string.IsNullOrEmpty(_column) && (!_toFiles || !string.IsNullOrWhiteSpace(_folder)));
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<SplitValueItem> VisibleValues { get; } = new ObservableCollection<SplitValueItem>();
        public ObservableCollection<SplitResultLine> ResultLines { get; } = new ObservableCollection<SplitResultLine>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand BrowseCommand { get; }
        public ICommand SelectVisibleCommand { get; }
        public ICommand ClearValuesCommand { get; }
        public ICommand SplitCommand { get; }

        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public string Column { get => _column; set { if (value != null && Set(ref _column, value)) LoadValues(); } }
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool HasTable => _table != null;
        public string Search { get => _search; set { if (Set(ref _search, value)) RefreshVisible(); } }
        public bool IncludeBlanks { get => _includeBlanks; set { if (Set(ref _includeBlanks, value)) Changed(); } }
        public bool VisibleOnly { get => _visibleOnly; set { if (Set(ref _visibleOnly, value)) Changed(); } }
        public bool ToSheets { get => !_toFiles; set => ToFiles = !value; }
        public bool ToFiles
        {
            get => _toFiles;
            set { if (Set(ref _toFiles, value)) { _shell.Services.Settings.Set(KeyTarget, value ? "files" : "sheets"); OnPropertyChanged(nameof(ToSheets)); Changed(); } }
        }
        public string NamePrefix { get => _prefix; set { if (Set(ref _prefix, value)) Changed(); } }
        public string Folder { get => _folder; set { if (Set(ref _folder, value)) { _shell.Services.Settings.Set(KeyFolder, value ?? string.Empty); Changed(); } } }
        public bool Zip { get => _zip; set { if (Set(ref _zip, value)) { _shell.Services.Settings.Set(KeyZip, value ? "1" : "0"); Changed(); } } }
        public bool KeepFiles { get => _keepFiles; set { if (Set(ref _keepFiles, value)) { _shell.Services.Settings.Set(KeyKeep, value ? "1" : "0"); Changed(); } } }
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public bool HasResult => ResultLines.Count > 0;

        public string ValuesText
        {
            get
            {
                int ticked = _values.Count(v => v.IsSelected);
                return ticked == 0 ? $"No value ticked: all {_values.Count:N0} values are split." : $"{ticked:N0} of {_values.Count:N0} values ticked: only these are split.";
            }
        }

        /// <summary>Live preview of what Split will create.</summary>
        public string PreviewText
        {
            get
            {
                if (_table == null || string.IsNullOrEmpty(_column)) return null;
                var chosen = _values.Where(v => v.IsSelected).ToList();
                var set = chosen.Count > 0 ? chosen : _values;
                if (!_includeBlanks) set = set.Where(v => v.Key.Length > 0).ToList();
                int records = set.Sum(v => v.Count);
                string what = _toFiles ? "Excel file(s)" + (_zip ? (_keepFiles ? " plus one ZIP" : " packed into one ZIP") : string.Empty) : "new worksheet(s)";
                return $"{set.Count:N0} unique value(s), {records:N0} record(s) -> {set.Count:N0} {what}" + (_visibleOnly ? " (rows hidden by the filter are left out)" : string.Empty) + ".";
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
            await _shell.RunAsync($"Reading {sheet}...", (ct, progress) =>
            {
                var t = _shell.Services.Host.ReadSheetTable(sheet);
                if (version != _loadVersion) return Task.CompletedTask;
                _table = t;
                var headers = t.Headers.Where(h => h.Length > 0).ToList();
                var keep = _column;
                Columns.Clear();
                foreach (var h in headers) Columns.Add(h);
                _column = headers.Contains(keep) ? keep : headers.FirstOrDefault(h => System.Text.RegularExpressions.Regex.IsMatch(h, "center|centre|branch|employee|client|status|region|city|department", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) ?? headers.FirstOrDefault();
                OnPropertyChanged(nameof(Column));
                LoadedText = $"{sheet}: {t.RowCount:N0} record(s), {headers.Count} column(s), header in row {t.HeaderRow}.";
                LoadValues();
                return Task.CompletedTask;
            });
            if (_table == null) { LoadedText = null; _values.Clear(); RefreshVisible(); }
            OnPropertyChanged(nameof(HasTable));
            CommandManager.InvalidateRequerySuggested();
        }

        private void LoadValues()
        {
            _values = _table == null || _column == null ? new List<SplitValueItem>()
                : ColumnSplitter.DistinctValues(_table, _column).Select(v => new SplitValueItem(v.Key, v.Key.Length == 0 ? ColumnSplitter.BlankLabel : v.Value, v.Count, Changed)).ToList();
            _search = null;
            OnPropertyChanged(nameof(Search));
            RefreshVisible();
            Changed();
        }

        private void RefreshVisible()
        {
            var q = _search?.Trim();
            VisibleValues.Clear();
            foreach (var v in _values.Where(v => string.IsNullOrEmpty(q) || v.Value.IndexOf(q, StringComparison.CurrentCultureIgnoreCase) >= 0).Take(1000)) VisibleValues.Add(v);
        }

        private void Changed()
        {
            OnPropertyChanged(nameof(ValuesText));
            OnPropertyChanged(nameof(PreviewText));
            CommandManager.InvalidateRequerySuggested();
        }

        private SplitPlan BuildPlan()
        {
            var spec = new SplitSpec
            {
                Column = _column,
                IncludeBlanks = _includeBlanks,
                Values = _values.Any(v => v.IsSelected) ? new HashSet<string>(_values.Where(v => v.IsSelected).Select(v => v.Key), StringComparer.Ordinal) : null,
                Target = _toFiles ? SplitTarget.Files : SplitTarget.Sheets,
                NamePrefix = string.IsNullOrWhiteSpace(_prefix) ? null : _prefix,
                Folder = _folder,
                Zip = _toFiles && _zip,
                KeepFilesAfterZip = !_zip || _keepFiles
            };
            if (_visibleOnly)
                spec.ExcludedSheetRows = _shell.Services.Host.GetHiddenRows(_table.Name, _table.FirstDataRow, _table.FirstDataRow + _table.RowCount - 1);
            return ColumnSplitter.Plan(_table, spec);
        }

        private string ZipPath(SplitPlan plan) => Path.Combine(_folder, ColumnSplitter.FileName($"{_table.Name} by {plan.Source.Headers[plan.ColumnIndex]}") + ".zip");

        private async Task SplitAsync()
        {
            SplitPlan plan;
            try { plan = BuildPlan(); }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            var spec = plan.Spec;

            // Never overwrite sheets or files without asking.
            var conflicts = new List<string>();
            if (spec.Target == SplitTarget.Sheets)
            {
                var existing = new HashSet<string>(_shell.Services.Host.GetSheetNames(), StringComparer.OrdinalIgnoreCase);
                if (plan.Groups.Any(g => string.Equals(g.SheetName, _table.Name, StringComparison.OrdinalIgnoreCase)))
                {
                    _shell.ShowBanner(BannerKind.Warning, $"A value would get the same name as the source sheet {_table.Name}. Enter a sheet name prefix.");
                    return;
                }
                conflicts.AddRange(plan.Groups.Where(g => existing.Contains(g.SheetName)).Select(g => g.SheetName));
            }
            else
            {
                try { Directory.CreateDirectory(_folder); }
                catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, $"The folder {_folder} cannot be used: {ex.Message}"); return; }
                if (spec.KeepFilesAfterZip) conflicts.AddRange(plan.Groups.Where(g => File.Exists(Path.Combine(_folder, g.FileName))).Select(g => g.FileName));
                if (spec.Zip && File.Exists(ZipPath(plan))) conflicts.Add(Path.GetFileName(ZipPath(plan)));
            }

            string where = spec.Target == SplitTarget.Sheets ? "new worksheets in this workbook" : $"Excel files in {_folder}";
            var message = $"Split {plan.Source.Name} by {plan.Source.Headers[plan.ColumnIndex]}: {plan.Groups.Count:N0} value(s), {plan.RecordCount:N0} record(s) into {where}." +
                          (plan.Warnings.Count > 0 ? "\n\n" + string.Join("\n", plan.Warnings) : string.Empty) +
                          "\n\nThe source sheet is not changed.";
            if (conflicts.Count > 0)
                message += $"\n\n{conflicts.Count} already exist and will be REPLACED: {string.Join(", ", conflicts.Take(8))}{(conflicts.Count > 8 ? ", ..." : string.Empty)}";
            if (!_shell.Services.Dialogs.Confirm(conflicts.Count > 0 ? "Replace existing and split?" : "Split data?", message)) return;

            ResultLines.Clear();
            OnPropertyChanged(nameof(HasResult));
            var created = new List<string>();
            string tempDir = null;
            await _shell.RunAsync("Splitting...", async (ct, progress) =>
            {
                string fileDir = _folder;
                if (spec.Target == SplitTarget.Files && !spec.KeepFilesAfterZip)
                {
                    tempDir = Path.Combine(Path.GetTempPath(), "ExcelAI-split-" + Guid.NewGuid().ToString("N"));
                    Directory.CreateDirectory(tempDir);
                    fileDir = tempDir;
                }
                bool cancelled = false;
                List<string> warnings;
                using (var writer = _shell.Services.Host.BeginSplit(plan))
                {
                    for (int i = 0; i < plan.Groups.Count; i++)
                    {
                        if (ct.IsCancellationRequested) { cancelled = true; break; }
                        var g = plan.Groups[i];
                        progress.Report(new OperationProgress($"Writing {g.Value} ({i + 1} of {plan.Groups.Count})", 100.0 * i / plan.Groups.Count));
                        string path = spec.Target == SplitTarget.Files ? Path.Combine(fileDir, g.FileName) : null;
                        var output = writer.Write(g, path);
                        created.Add(output);
                        ResultLines.Add(new SplitResultLine { Value = g.IsBlank ? ColumnSplitter.BlankLabel : g.Value, Output = spec.Target == SplitTarget.Files ? Path.GetFileName(output) : output, Rows = g.Rows.Count.ToString("N0", CultureInfo.CurrentCulture) });
                        await Dispatcher.Yield(DispatcherPriority.Background);
                    }
                    warnings = writer.Warnings;
                }
                // Dispose adds its warnings; read them after.
                string zipNote = string.Empty;
                if (spec.Zip && created.Count > 0 && !cancelled)
                {
                    progress.Report(new OperationProgress("Creating the ZIP file...", 99));
                    var zip = ZipPath(plan);
                    await Task.Run(() =>
                    {
                        if (File.Exists(zip)) File.Delete(zip);
                        using var archive = ZipFile.Open(zip, ZipArchiveMode.Create);
                        foreach (var f in created) archive.CreateEntryFromFile(f, Path.GetFileName(f), CompressionLevel.Optimal);
                    });
                    zipNote = $" ZIP: {zip}.";
                }
                OnPropertyChanged(nameof(HasResult));
                string kind = spec.Target == SplitTarget.Files ? "file(s)" : "sheet(s)";
                string location = spec.Target == SplitTarget.Files ? (spec.KeepFilesAfterZip ? $" in {_folder}" : string.Empty) : string.Empty;
                ResultText = cancelled
                    ? $"Cancelled after {created.Count:N0} of {plan.Groups.Count:N0} {kind}; the ones listed were created."
                    : $"Created {created.Count:N0} {kind}{location} from {plan.RecordCount:N0} record(s).{zipNote}";
                var all = plan.Warnings.Concat(warnings).ToList();
                _shell.Services.Record("automation", $"Column split of {plan.Source.Name} by {plan.Source.Headers[plan.ColumnIndex]}", ResultText, !cancelled, _shell.Context);
                _shell.ShowBanner(cancelled ? BannerKind.Info : all.Count > 0 ? BannerKind.Warning : BannerKind.Success, ResultText + (all.Count > 0 ? " " + string.Join(" ", all.Take(4)) : string.Empty));
            });
            if (tempDir != null) { try { Directory.Delete(tempDir, true); } catch (Exception ex) { _shell.Services.Log.Warn("Could not remove " + tempDir, ex); } }
            OnPropertyChanged(nameof(HasResult));
        }
    }
}
