using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class FormatSheetItem : ObservableObject
    {
        private bool _selected;
        private readonly Action _changed;
        public FormatSheetItem(string name, bool selected, Action changed) { Name = name; _selected = selected; _changed = changed; }
        public string Name { get; }
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _changed(); } }
    }

    public sealed class FormatResultLine
    {
        public string Workbook { get; set; }
        public string Sheet { get; set; }
        public string Range { get; set; }
        public string Formats { get; set; }
        public string Status { get; set; }
        public bool Bad { get; set; }
    }

    /// <summary>One standard format (font, header, number formats, borders, widths, freeze, filter) for many sheets or files.</summary>
    public sealed class FormatSheetsViewModel : ObservableObject
    {
        public const string Keep = "(keep)";
        public static IReadOnlyList<string> Fonts { get; } = new[] { Keep, "Calibri", "Aptos", "Arial", "Segoe UI", "Cambria", "Verdana", "Tahoma" };
        public static IReadOnlyList<string> Sizes { get; } = new[] { Keep, "9", "10", "11", "12" };
        public static IReadOnlyList<string> AmountFormats { get; } = new[] { "1,234,567.00", "12,34,567.00 (Indian lakhs)", "1234567.00", "1,234,567" };
        public static IReadOnlyList<string> DateFormats { get; } = new[] { "dd-mmm-yyyy", "dd-mm-yyyy", "dd/mm/yyyy", "mmm-yy", "yyyy-mm-dd" };
        public static IReadOnlyList<string> BorderStyles { get; } = new[] { "All borders", "Outside border", "Inside borders", "Header borders" };
        private static readonly string[] AmountCodes = { "#,##0.00", "[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;##,##0.00", "0.00", "#,##0" };

        private readonly ShellViewModel _shell;
        private string _font, _size, _header, _amount, _date, _border, _maxWidth, _folder, _resultText, _filesText;
        private bool _numbers, _borders, _width, _freeze, _filter, _gridlines, _wrapHeader, _useFolder, _overwrite;

        public FormatSheetsViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _font = s.Get("stdfmt.font", "Calibri");
            _size = s.Get("stdfmt.size", "10");
            _header = s.Get("stdfmt.header", SheetStandardizer.HeaderColours[0].Name);
            _amount = s.Get("stdfmt.amount", AmountFormats[0]);
            _date = s.Get("stdfmt.date", DateFormats[0]);
            _border = s.Get("stdfmt.borderStyle", BorderStyles[0]);
            _maxWidth = s.Get("stdfmt.maxWidth", "50");
            _numbers = s.Get("stdfmt.numbers", "1") != "0";
            _borders = s.Get("stdfmt.borders", "1") != "0";
            _width = s.Get("stdfmt.width", "1") != "0";
            _freeze = s.Get("stdfmt.freeze", "1") != "0";
            _filter = s.Get("stdfmt.filter", "1") != "0";
            _gridlines = s.Get("stdfmt.gridlines", "0") == "1";
            _wrapHeader = s.Get("stdfmt.wrapHeader", "1") != "0";
            _folder = s.Get("stdfmt.folder", string.Empty);
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            SelectAllCommand = new RelayCommand(() => { foreach (var i in Sheets) i.IsSelected = true; });
            SelectNoneCommand = new RelayCommand(() => { foreach (var i in Sheets) i.IsSelected = false; });
            BrowseCommand = new RelayCommand(() => { var f = _shell.Services.Dialogs.PickFolder("Choose the folder with the Excel files to format", _folder); if (f != null) Folder = f; });
            SaveDefaultsCommand = new RelayCommand(SaveDefaults);
            ApplyCommand = new AsyncCommand(ApplyAsync, () => !shell.IsBusy && (Sheets.Any(i => i.IsSelected) || _useFolder && Directory.Exists(_folder ?? string.Empty)));
        }

        public ObservableCollection<FormatSheetItem> Sheets { get; } = new ObservableCollection<FormatSheetItem>();
        public ObservableCollection<FormatResultLine> Results { get; } = new ObservableCollection<FormatResultLine>();
        public IReadOnlyList<string> FontChoices => Fonts;
        public IReadOnlyList<string> SizeChoices => Sizes;
        public IReadOnlyList<string> HeaderChoices { get; } = SheetStandardizer.HeaderColours.Select(h => h.Name).ToList();
        public IReadOnlyList<string> AmountChoices => AmountFormats;
        public IReadOnlyList<string> DateChoices => DateFormats;
        public IReadOnlyList<string> BorderChoices => BorderStyles;
        public ICommand LoadSheetsCommand { get; }
        public ICommand SelectAllCommand { get; }
        public ICommand SelectNoneCommand { get; }
        public ICommand BrowseCommand { get; }
        public ICommand SaveDefaultsCommand { get; }
        public ICommand ApplyCommand { get; }

        public string FontName { get => _font; set => Pick(ref _font, value); }
        public string FontSize { get => _size; set => Pick(ref _size, value); }
        public string HeaderColour { get => _header; set => Pick(ref _header, value); }
        public bool WrapHeader { get => _wrapHeader; set => Toggle(ref _wrapHeader, value); }
        public bool NumberFormats { get => _numbers; set => Toggle(ref _numbers, value); }
        public string AmountFormat { get => _amount; set => Pick(ref _amount, value); }
        public string DateFormat { get => _date; set => Pick(ref _date, value); }
        public bool Borders { get => _borders; set => Toggle(ref _borders, value); }
        public string BorderStyle { get => _border; set => Pick(ref _border, value); }
        public bool AutoWidth { get => _width; set => Toggle(ref _width, value); }
        public string MaxWidth { get => _maxWidth; set { if (Set(ref _maxWidth, value)) Changed(); } }
        public bool FreezeHeader { get => _freeze; set => Toggle(ref _freeze, value); }
        public bool AutoFilter { get => _filter; set => Toggle(ref _filter, value); }
        public bool HideGridlines { get => _gridlines; set => Toggle(ref _gridlines, value); }
        public bool UseFolder { get => _useFolder; set { if (Set(ref _useFolder, value)) { RefreshFiles(); Changed(); } } }
        public string Folder { get => _folder; set { if (Set(ref _folder, value)) { _shell.Services.Settings.Set("stdfmt.folder", value ?? string.Empty); RefreshFiles(); Changed(); } } }
        public bool Overwrite { get => _overwrite; set { if (Set(ref _overwrite, value)) { OnPropertyChanged(nameof(Copies)); Changed(); } } }
        public bool Copies { get => !_overwrite; set => Overwrite = !value; }
        public string FilesText { get => _filesText; private set => Set(ref _filesText, value); }
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public bool HasResults => Results.Count > 0;
        public string SelectionText
        {
            get
            {
                int n = Sheets.Count(i => i.IsSelected);
                int files = _useFolder ? Files().Count : 0;
                if (n == 0 && files == 0) return "Tick the sheets to format, or a folder of Excel files.";
                return $"{n:N0} sheet(s) of this workbook" + (files > 0 ? $" and {files:N0} Excel file(s) in the folder" + (_overwrite ? " (the files themselves are changed)" : " (formatted copies in a \"Formatted\" subfolder)") : string.Empty) + ".";
            }
        }

        private void Pick(ref string field, string value) { if (value != null && Set(ref field, value)) Changed(); }
        private void Toggle(ref bool field, bool value) { if (Set(ref field, value)) Changed(); }
        private void Changed()
        {
            OnPropertyChanged(nameof(SelectionText));
            CommandManager.InvalidateRequerySuggested();
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            var ticked = new HashSet<string>(Sheets.Where(i => i.IsSelected).Select(i => i.Name), StringComparer.OrdinalIgnoreCase);
            bool first = Sheets.Count == 0;
            Sheets.Clear();
            foreach (var n in names) Sheets.Add(new FormatSheetItem(n, first || ticked.Contains(n), Changed));
            Changed();
        }

        private List<string> Files()
        {
            if (string.IsNullOrWhiteSpace(_folder) || !Directory.Exists(_folder)) return new List<string>();
            try
            {
                return Directory.GetFiles(_folder).Where(p => new[] { ".xlsx", ".xlsm", ".xls" }.Contains(Path.GetExtension(p).ToLowerInvariant()) && !Path.GetFileName(p).StartsWith("~$", StringComparison.Ordinal))
                    .OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToList();
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { return new List<string>(); }
        }

        private void RefreshFiles()
        {
            if (!_useFolder) { FilesText = null; return; }
            var files = Files();
            FilesText = string.IsNullOrWhiteSpace(_folder) ? "Choose a folder." : !Directory.Exists(_folder) ? "The folder does not exist." :
                files.Count == 0 ? "No Excel files (.xlsx, .xlsm, .xls) in this folder." : $"{files.Count:N0} Excel file(s): {string.Join(", ", files.Take(5).Select(Path.GetFileName))}{(files.Count > 5 ? ", ..." : string.Empty)}";
        }

        public StandardFormat BuildFormat()
        {
            var colour = SheetStandardizer.HeaderColours.FirstOrDefault(h => h.Name == _header);
            if (colour.Name == null) colour = SheetStandardizer.HeaderColours[0];
            double max = double.TryParse(_maxWidth, NumberStyles.Float, CultureInfo.CurrentCulture, out var w) && w >= 5 && w <= 255 ? w : 50;
            int amount = Math.Max(0, AmountFormats.ToList().IndexOf(_amount));
            int border = Math.Max(0, BorderStyles.ToList().IndexOf(_border));
            return new StandardFormat
            {
                FontName = _font == Keep ? null : _font,
                FontSize = _size == Keep ? 0 : double.Parse(_size, CultureInfo.InvariantCulture),
                HeaderStyle = true, HeaderFill = colour.Fill, HeaderFontColor = colour.Font, WrapHeader = _wrapHeader,
                NumberFormats = _numbers, AmountFormat = AmountCodes[amount], CountFormat = "#,##0", DateFormat = _date,
                Borders = _borders, BorderStyle = new[] { BorderOption.All, BorderOption.Outside, BorderOption.Inside, BorderOption.Header }[border],
                AutoWidth = _width, MaxWidth = max, FreezeHeader = _freeze, AutoFilter = _filter, HideGridlines = _gridlines
            };
        }

        private void SaveDefaults()
        {
            var s = _shell.Services.Settings;
            s.Set("stdfmt.font", _font); s.Set("stdfmt.size", _size); s.Set("stdfmt.header", _header); s.Set("stdfmt.amount", _amount); s.Set("stdfmt.date", _date);
            s.Set("stdfmt.borderStyle", _border); s.Set("stdfmt.maxWidth", _maxWidth ?? "50"); s.Set("stdfmt.numbers", _numbers ? "1" : "0"); s.Set("stdfmt.borders", _borders ? "1" : "0");
            s.Set("stdfmt.width", _width ? "1" : "0"); s.Set("stdfmt.freeze", _freeze ? "1" : "0"); s.Set("stdfmt.filter", _filter ? "1" : "0"); s.Set("stdfmt.gridlines", _gridlines ? "1" : "0");
            s.Set("stdfmt.wrapHeader", _wrapHeader ? "1" : "0");
            _shell.ShowBanner(BannerKind.Success, "Saved as your standard format; it is used every time you open Format Sheets.");
        }

        private async Task ApplyAsync()
        {
            var f = BuildFormat();
            var sheets = Sheets.Where(i => i.IsSelected).Select(i => i.Name).ToList();
            var files = _useFolder ? Files() : new List<string>();
            string outDir = _useFolder && !_overwrite ? Path.Combine(_folder, "Formatted") : null;
            var existing = outDir == null ? new List<string>() : files.Select(p => Path.Combine(outDir, Path.GetFileName(p))).Where(File.Exists).ToList();
            string msg = $"Apply the standard format to {sheets.Count:N0} sheet(s) of this workbook" + (files.Count > 0 ? $" and {files.Count:N0} file(s) in {_folder}" : string.Empty) + "?"
                         + "\n\nCell values are not changed, but the formatting cannot be undone with Ctrl+Z."
                         + (files.Count > 0 ? _overwrite ? "\n\nThe files in the folder are SAVED OVER with the new format." : $"\n\nThe files are not changed: formatted copies go to {outDir}." : string.Empty)
                         + (existing.Count > 0 ? $"\n\n{existing.Count:N0} copy(ies) already in that folder will be REPLACED." : string.Empty);
            if (!_shell.Services.Dialogs.Confirm(_overwrite && files.Count > 0 ? "Format and save over the files?" : "Apply the standard format?", msg)) return;

            Results.Clear();
            OnPropertyChanged(nameof(HasResults));
            ResultText = null;
            var lines = new List<SheetFormatLine>();
            await _shell.RunAsync("Formatting...", async (ct, progress) =>
            {
                if (sheets.Count > 0)
                {
                    progress.Report(new OperationProgress($"Formatting {sheets.Count} sheet(s)...", 0));
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    lines.AddRange(_shell.Services.Host.FormatSheets(sheets, f));
                }
                for (int i = 0; i < files.Count; i++)
                {
                    if (ct.IsCancellationRequested) break;
                    progress.Report(new OperationProgress($"Formatting {Path.GetFileName(files[i])} ({i + 1} of {files.Count})", 100.0 * i / Math.Max(1, files.Count)));
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    lines.AddRange(_shell.Services.Host.FormatFile(files[i], outDir == null ? null : Path.Combine(outDir, Path.GetFileName(files[i])), f));
                }
                foreach (var l in lines)
                    Results.Add(new FormatResultLine
                    {
                        Workbook = l.Workbook, Sheet = l.Sheet, Range = l.Range,
                        Formats = l.Ok ? $"{l.Amounts} number, {l.Dates} date column(s)" : string.Empty,
                        Status = l.Ok ? (l.Note ?? "Formatted") : l.Note, Bad = !l.Ok && (l.Note == null || !l.Note.Contains("skipped"))
                    });
                int ok = lines.Count(l => l.Ok), bad = Results.Count(r => r.Bad);
                ResultText = $"Formatted {ok:N0} sheet(s)" + (files.Count > 0 ? $" in this workbook and {files.Count:N0} file(s)" : string.Empty) + (bad > 0 ? $"; {bad:N0} could not be formatted (see Status)." : ".")
                             + (outDir != null && files.Count > 0 ? $" Copies: {outDir}" : string.Empty);
                OnPropertyChanged(nameof(HasResults));
                _shell.Services.Record("automation", "Standard format", ResultText, bad == 0, _shell.Context);
                _shell.ShowBanner(bad > 0 ? BannerKind.Warning : BannerKind.Success, ResultText);
            });
        }
    }
}
