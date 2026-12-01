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
    /// <summary>A ready-made field (UTR, Invoice No, PAN...) that can be ticked.</summary>
    public sealed class ExtractFieldItem : ObservableObject
    {
        private bool _selected;
        private string _name, _found;
        private readonly Action _changed, _ticked;
        public ExtractFieldItem(ExtractKind kind, string name, string example, Action changed, Action ticked) { Kind = kind; _name = name; Example = example; _changed = changed; _ticked = ticked; }
        public ExtractKind Kind { get; }
        public string Example { get; }
        public string Name { get => _name; set { if (Set(ref _name, value)) _changed(); } }
        /// <summary>Ticked by the user (the automatic ticks then stop following the sheet).</summary>
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _ticked(); } }
        /// <summary>How often it appears in the sampled rows, e.g. "in 45 of 200".</summary>
        public string Found { get => _found; set => Set(ref _found, value); }
        internal void Init(bool selected) { _selected = selected; OnPropertyChanged(nameof(IsSelected)); }
    }

    /// <summary>A user-defined field: text after a word, the n-th part of the text, or a pattern.</summary>
    public sealed class CustomFieldItem : ObservableObject
    {
        public const string TypeAfter = "Text after a word", TypePart = "Part of the text", TypePattern = "Pattern";
        public static IReadOnlyList<string> Types { get; } = new[] { TypeAfter, TypePart, TypePattern };
        private string _type = TypeAfter, _name, _arg1, _arg2;
        private readonly Action _changed;

        public CustomFieldItem(Action changed, Action<CustomFieldItem> remove)
        {
            _changed = changed;
            RemoveCommand = new RelayCommand(() => remove(this));
        }

        public IReadOnlyList<string> TypeOptions => Types;
        public ICommand RemoveCommand { get; }
        public string Type
        {
            get => _type;
            set
            {
                if (value != null && Set(ref _type, value))
                {
                    OnPropertyChanged(nameof(Arg1Label)); OnPropertyChanged(nameof(Arg2Label)); OnPropertyChanged(nameof(HasArg2)); OnPropertyChanged(nameof(Hint));
                    _changed();
                }
            }
        }
        public string Name { get => _name; set { if (Set(ref _name, value)) _changed(); } }
        public string Arg1 { get => _arg1; set { if (Set(ref _arg1, value)) _changed(); } }
        public string Arg2 { get => _arg2; set { if (Set(ref _arg2, value)) _changed(); } }
        public string Arg1Label => _type == TypePart ? "Separator" : _type == TypePattern ? "Pattern" : "After";
        public string Arg2Label => _type == TypePart ? "Part no." : "Up to";
        public bool HasArg2 => _type != TypePattern;
        public string Hint => _type == TypePart
            ? "e.g. separator / and part 3 takes ASHA TRADERS from NEFT/UTIB123/ASHA TRADERS/INV-2045 (-1 = last part)"
            : _type == TypePattern
                ? @"A regular expression; the first ( ) group is taken, e.g. ORD-(\d+) gives 4521 from ORD-4521"
                : "e.g. after Remarks: up to (blank = the next / | , ; separator)";

        public ExtractKind Kind => _type == TypePart ? ExtractKind.Part : _type == TypePattern ? ExtractKind.Pattern : ExtractKind.TextAfter;

        public ExtractField ToField() => new ExtractField { Kind = Kind, Name = (_name ?? string.Empty).Trim(), Arg1 = _arg1, Arg2 = Kind == ExtractKind.Pattern ? null : _arg2 };

        public string Serialize() => string.Join("\t", new[] { _type, _name, _arg1, _arg2 }.Select(v => (v ?? string.Empty).Replace("\t", " ").Replace("\n", " ")));

        public static CustomFieldItem Deserialize(string line, Action changed, Action<CustomFieldItem> remove)
        {
            var p = line.Split('\t');
            var item = new CustomFieldItem(changed, remove);
            item._type = Types.Contains(p[0]) ? p[0] : TypeAfter;
            item._name = p.Length > 1 ? p[1] : null;
            item._arg1 = p.Length > 2 ? p[2] : null;
            item._arg2 = p.Length > 3 ? p[3] : null;
            return item;
        }
    }

    public sealed class ExtractPreviewValue
    {
        public string Name { get; set; }
        public string Value { get; set; }
    }

    public sealed class ExtractPreviewRow
    {
        public string Row { get; set; }
        public string Text { get; set; }
        public List<ExtractPreviewValue> Values { get; set; }
        public bool HasValues => Values.Count > 0;
    }

    /// <summary>
    /// Text extraction: picks references, invoice numbers, PAN, GSTIN, dates, amounts... out of a description or
    /// narration column into new columns (or a new sheet). Rules only; previewed before anything is written.
    /// </summary>
    public sealed class ExtractViewModel : ObservableObject
    {
        private const string KeyCustom = "extract.custom", KeyTarget = "extract.target", KeyAll = "extract.all";
        private const int SampleRows = 500;
        private readonly ShellViewModel _shell;
        private string _sheet, _column, _loadedText, _resultText;
        private bool _all, _toSheet, _visibleOnly, _userTicked;
        private SourceTable _table;
        private int _loadVersion;
        private ExtractResult _result;

        public ExtractViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _all = s.Get(KeyAll) == "1";
            _toSheet = s.Get(KeyTarget) == "sheet";
            foreach (var b in TextExtractor.BuiltIns) BuiltIns.Add(new ExtractFieldItem(b.Kind, b.Name, b.Example, Changed, () => { _userTicked = true; Changed(); }));
            foreach (var line in (s.Get(KeyCustom) ?? string.Empty).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                CustomFields.Add(CustomFieldItem.Deserialize(line, OnCustomChanged, RemoveCustom));
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            AddCustomCommand = new RelayCommand(() => { CustomFields.Add(new CustomFieldItem(OnCustomChanged, RemoveCustom) { Name = "Field " + (CustomFields.Count + 1) }); OnCustomChanged(); });
            TickFoundCommand = new RelayCommand(() => AutoTick(force: true));
            ClearCommand = new RelayCommand(() => { foreach (var b in BuiltIns) b.IsSelected = false; _userTicked = true; });
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && CanRun);
            ExtractCommand = new AsyncCommand(ExtractAsync, () => !shell.IsBusy && CanRun);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Samples { get; } = new ObservableCollection<string>();
        public ObservableCollection<ExtractFieldItem> BuiltIns { get; } = new ObservableCollection<ExtractFieldItem>();
        public ObservableCollection<CustomFieldItem> CustomFields { get; } = new ObservableCollection<CustomFieldItem>();
        public ObservableCollection<ExtractPreviewRow> PreviewRows { get; } = new ObservableCollection<ExtractPreviewRow>();
        public ObservableCollection<string> FoundLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();

        public ICommand LoadSheetsCommand { get; }
        public ICommand AddCustomCommand { get; }
        public ICommand TickFoundCommand { get; }
        public ICommand ClearCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand ExtractCommand { get; }

        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public string Column { get => _column; set { if (value != null && Set(ref _column, value)) ColumnChanged(); } }
        public bool HasTable => _table != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool AllMatches { get => _all; set { if (Set(ref _all, value)) { _shell.Services.Settings.Set(KeyAll, value ? "1" : "0"); Changed(); } } }
        public bool FirstMatch { get => !_all; set => AllMatches = !value; }
        public bool ToNewSheet
        {
            get => _toSheet;
            set { if (Set(ref _toSheet, value)) { _shell.Services.Settings.Set(KeyTarget, value ? "sheet" : "columns"); OnPropertyChanged(nameof(ToColumns)); Changed(); } }
        }
        public bool ToColumns { get => !_toSheet; set => ToNewSheet = !value; }
        public bool VisibleOnly { get => _visibleOnly; set { if (Set(ref _visibleOnly, value)) Changed(); } }
        public bool CanRun => _table != null && !string.IsNullOrEmpty(_column) && SelectedFields().Count > 0;
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }

        public string SelectionText
        {
            get
            {
                var f = SelectedFields();
                if (_table == null) return null;
                if (f.Count == 0) return "Tick at least one thing to extract, or add your own field.";
                string where = _toSheet ? "a new sheet (a copy of the data plus the extracted columns)" : $"{f.Count} new column(s) to the right of the data on {_table.Name}";
                return $"{string.Join(", ", f.Select(x => x.Name))} from {_column} -> {where}.";
            }
        }

        public List<ExtractField> SelectedFields()
        {
            var list = BuiltIns.Where(b => b.IsSelected).Select(b => new ExtractField { Kind = b.Kind, Name = (b.Name ?? string.Empty).Trim() }).ToList();
            list.AddRange(CustomFields.Select(c => c.ToField()));
            return list;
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
            ClearResult();
            await _shell.RunAsync($"Reading {sheet}...", (ct, progress) =>
            {
                var t = _shell.Services.Host.ReadSheetTable(sheet);
                if (version != _loadVersion) return Task.CompletedTask;
                _table = t;
                var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).ToList();
                for (int i = Columns.Count - 1; i >= 0; i--) if (!headers.Contains(Columns[i])) Columns.RemoveAt(i);
                for (int i = 0; i < headers.Count; i++) if (!Columns.Contains(headers[i])) Columns.Insert(Math.Min(i, Columns.Count), headers[i]);
                _column = headers.Contains(_column) ? _column : TextExtractor.SuggestColumn(t);
                OnPropertyChanged(nameof(Column));
                LoadedText = $"{sheet}: {t.RowCount:N0} record(s), {headers.Count} column(s), header in row {t.HeaderRow}.";
                ColumnChanged();
                return Task.CompletedTask;
            });
            if (_table == null) LoadedText = null;
            OnPropertyChanged(nameof(HasTable));
            Changed();
        }

        private void ColumnChanged()
        {
            Samples.Clear();
            if (_table != null && _column != null)
            {
                int c = Array.IndexOf(_table.Headers, _column);
                for (int r = 0; r < _table.RowCount && c >= 0 && Samples.Count < 3; r++)
                {
                    var text = TextExtractor.CellText(_table.Rows[r, c]);
                    if (!string.IsNullOrWhiteSpace(text)) Samples.Add(text.Length > 140 ? text.Substring(0, 140) + "..." : text);
                }
            }
            AutoTick(force: false);
            Changed();
        }

        /// <summary>Shows how often each field appears in the first rows; ticks those that do (when nothing is ticked yet, or on request).</summary>
        private void AutoTick(bool force)
        {
            if (_table == null || _column == null) return;
            var counts = TextExtractor.Sample(_table, _column, SampleRows, out int rows);
            bool tick = force || !_userTicked;
            foreach (var b in BuiltIns)
            {
                int n = counts.TryGetValue(b.Kind, out int x) ? x : 0;
                b.Found = rows == 0 ? null : n == 0 ? "not seen" : $"in {n:N0} of {rows:N0}";
                // Amount and Date are only ticked when they are common, since numbers appear in most narrations.
                if (tick) b.Init(n > 0 && (b.Kind != ExtractKind.Amount && b.Kind != ExtractKind.Date || n * 2 >= rows));
            }
            Changed();
        }

        private void OnCustomChanged()
        {
            _shell.Services.Settings.Set(KeyCustom, string.Join("\n", CustomFields.Select(c => c.Serialize())));
            Changed();
        }

        private void RemoveCustom(CustomFieldItem item)
        {
            CustomFields.Remove(item);
            OnCustomChanged();
        }

        private void Changed()
        {
            OnPropertyChanged(nameof(SelectionText));
            OnPropertyChanged(nameof(CanRun));
            if (_result != null) ClearResult();
            CommandManager.InvalidateRequerySuggested();
        }

        private void ClearResult()
        {
            _result = null;
            PreviewRows.Clear();
            FoundLines.Clear();
            Warnings.Clear();
            ResultText = null;
            OnPropertyChanged(nameof(HasResult));
        }

        private ExtractSpec BuildSpec()
        {
            var spec = new ExtractSpec { SourceColumn = _column, Fields = SelectedFields(), AllMatches = _all, Target = _toSheet ? ExtractTarget.NewSheet : ExtractTarget.Columns };
            if (_visibleOnly)
                spec.ExcludedSheetRows = _shell.Services.Host.GetHiddenRows(_table.Name, _table.FirstDataRow, _table.FirstDataRow + _table.RowCount - 1);
            return spec;
        }

        private ExtractResult Run(System.Threading.CancellationToken ct)
        {
            try { return TextExtractor.Extract(_table, BuildSpec(), ct); }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return null; }
        }

        private async Task PreviewAsync()
        {
            await _shell.RunAsync("Extracting...", async (ct, progress) =>
            {
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                var r = Run(ct);
                if (r != null) Show(r);
            });
        }

        private async Task ExtractAsync()
        {
            ExtractResult r = null;
            await _shell.RunAsync("Extracting...", async (ct, progress) =>
            {
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                r = Run(ct);
                if (r != null) Show(r);
            });
            if (r == null) return;

            // Confirm: columns are added to the user's sheet; same-named columns would be replaced.
            var names = r.Fields.Select(f => f.Name).ToList();
            var existing = names.Where(n => _table.Headers.Any(h => string.Equals(h?.Trim(), n, StringComparison.OrdinalIgnoreCase))).ToList();
            string message = _toSheet
                ? $"Create a new sheet with a copy of {_table.Name} and the column(s) {string.Join(", ", names)}?\n\n{_table.Name} is not changed."
                : $"Add {names.Count} column(s) to the right of the data on {_table.Name}: {string.Join(", ", names)}.\n\nExisting cells are not changed; the columns go into the first empty columns after the data.";
            if (!_toSheet && existing.Count > 0)
                message += $"\n\n{_table.Name} already has the column(s) {string.Join(", ", existing)}. Their values will be REPLACED with the new extraction.";
            if (!_shell.Services.Dialogs.Confirm(existing.Count > 0 && !_toSheet ? "Replace columns and extract?" : "Extract?", message)) return;
            r.Spec.ReplaceExisting = existing.Count > 0;

            await _shell.RunAsync("Writing the extracted values...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteExtraction(r);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.Services.Record("automation", $"Text extraction from {_table.Name} {_column}", op.Message, op.Success, _shell.Context);
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(3)) : string.Empty));
                if (op.Success && !_toSheet) _ = ReloadAfterWrite();
                return Task.CompletedTask;
            });
        }

        /// <summary>The sheet now has the new columns; read it again so the column list and a later run know them.</summary>
        private async Task ReloadAfterWrite()
        {
            await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
            var t = _shell.Services.Host.ReadSheetTable(_sheet);
            _table = t;
            foreach (var h in t.Headers.Where(h => !string.IsNullOrWhiteSpace(h) && !Columns.Contains(h))) Columns.Add(h);
        }

        private void Show(ExtractResult r)
        {
            _result = r;
            PreviewRows.Clear();
            FoundLines.Clear();
            Warnings.Clear();
            int col = Array.FindIndex(r.Source.Headers, h => string.Equals(h, r.Spec.SourceColumn, StringComparison.OrdinalIgnoreCase));
            for (int row = 0; row < r.Source.RowCount && PreviewRows.Count < 25; row++)
            {
                var text = TextExtractor.CellText(r.Source.Rows[row, col]);
                if (string.IsNullOrWhiteSpace(text)) continue;
                var values = new List<ExtractPreviewValue>();
                for (int i = 0; i < r.Fields.Count; i++)
                    if (r.Values[row, i] != null) values.Add(new ExtractPreviewValue { Name = r.Fields[i].Name, Value = TextExtractor.Display(r.Values[row, i], r.Fields[i].Kind) });
                PreviewRows.Add(new ExtractPreviewRow { Row = r.Source.SheetRow(row).ToString(CultureInfo.CurrentCulture), Text = text, Values = values });
            }
            for (int i = 0; i < r.Fields.Count; i++) FoundLines.Add($"{r.Fields[i].Name}: {r.Found[i]:N0}");
            foreach (var w in r.Warnings) Warnings.Add(w);
            ResultText = $"{r.RowsWithText:N0} row(s) with text in {r.Spec.SourceColumn}" + (r.RowsSkipped > 0 ? $" ({r.RowsSkipped:N0} hidden by the filter left out)" : string.Empty) + ". Found:";
            OnPropertyChanged(nameof(HasResult));
        }
    }
}
