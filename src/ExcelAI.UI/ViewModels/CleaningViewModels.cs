using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    /// <summary>A checkable column with the reason it is offered.</summary>
    public sealed class ColumnOption : ObservableObject
    {
        private bool _selected;
        private readonly Action _changed;
        public ColumnOption(string name, string detail, bool selected, Action changed) { Name = name; Detail = detail; _selected = selected; _changed = changed; }
        public string Name { get; }
        public string Detail { get; }
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _changed?.Invoke(); } }
    }

    public sealed class ChangePreview
    {
        public string Row { get; set; }
        public string Column { get; set; }
        public string Before { get; set; }
        public string After { get; set; }
        public string Operation { get; set; }
    }

    public sealed class CleaningViewModel : ObservableObject
    {
        private const int MaxPreviewRows = 200;
        private readonly ShellViewModel _shell;
        private CleaningPlan _plan;
        private bool _blankRows, _duplicates, _backup = true, _formatDates;
        private string _caseColumn, _dateFormat = "dd-mmm-yyyy";
        private TextCase _case = TextCase.None;
        private string _missingText;
        private List<int> _missingRows = new List<int>();

        public CleaningViewModel(ShellViewModel shell)
        {
            _shell = shell;
            AnalyzeCommand = new AsyncCommand(() => shell.Data.AnalyzeAsync(force: false, navigate: false), () => !shell.IsBusy);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && shell.HasProfile);
            ApplyCommand = new AsyncCommand(ApplyAsync, () => !shell.IsBusy && _plan != null && _plan.HasWork);
            SelectBlanksCommand = new AsyncCommand(SelectBlanksAsync, () => !shell.IsBusy && shell.HasProfile);
            FindMissingCommand = new RelayCommand(FindMissing, () => shell.HasProfile && Required.Any(r => r.IsSelected));
            GoToMissingCommand = new RelayCommand(GoToMissing, () => _missingRows.Count > 0);
            shell.AnalysisChanged += (s, e) => Rebuild();
        }

        public ShellViewModel Shell => _shell;
        public ICommand AnalyzeCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand ApplyCommand { get; }
        public ICommand SelectBlanksCommand { get; }
        public ICommand FindMissingCommand { get; }
        public ICommand GoToMissingCommand { get; }

        public ObservableCollection<ColumnOption> Trim { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<ColumnOption> Unify { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<ColumnOption> Numbers { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<ColumnOption> Dates { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<ColumnOption> DuplicateKeys { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<ColumnOption> Required { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<ChangePreview> Changes { get; } = new ObservableCollection<ChangePreview>();
        public ObservableCollection<string> PlanLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();

        public List<string> TextColumns { get; private set; } = new List<string>();
        public IEnumerable<TextCase> Cases => new[] { TextCase.None, TextCase.Upper, TextCase.Lower, TextCase.Proper };
        public IEnumerable<string> DateFormats => new[] { "dd-mmm-yyyy", "dd/mm/yyyy", "mm/dd/yyyy", "yyyy-mm-dd", "dd-mm-yyyy", "mmm-yyyy" };

        public string CaseColumn { get => _caseColumn; set { if (value != null && Set(ref _caseColumn, value)) Invalidate(); } }
        public TextCase Case { get => _case; set { if (Set(ref _case, value)) Invalidate(); } }
        public bool RemoveBlankRows { get => _blankRows; set { if (Set(ref _blankRows, value)) Invalidate(); } }
        public bool RemoveDuplicates { get => _duplicates; set { if (Set(ref _duplicates, value)) Invalidate(); } }
        public bool Backup { get => _backup; set { if (Set(ref _backup, value)) Invalidate(); } }
        public bool FormatDates { get => _formatDates; set { if (Set(ref _formatDates, value)) Invalidate(); } }
        public string DateFormat { get => _dateFormat; set { if (value != null && Set(ref _dateFormat, value)) Invalidate(); } }

        public string BlankRowsText => _shell.Profile == null ? null : $"Remove completely blank rows ({_shell.Profile.BlankRowCount:N0} found)";
        public string DuplicatesText => _shell.Profile == null ? null : $"Remove duplicate rows ({_shell.Profile.DuplicateRowCount:N0} exact duplicates found; more may appear after the fixes above)";
        public bool HasPlan => _plan != null;
        public string PlanSummary => _plan?.Summary;
        public string MissingText { get => _missingText; private set => Set(ref _missingText, value); }
        public bool NothingDetected => _shell.Profile != null && Trim.Count + Unify.Count + Numbers.Count + Dates.Count == 0;

        private void Rebuild()
        {
            var p = _shell.Profile;
            foreach (var list in new[] { Trim, Unify, Numbers, Dates, DuplicateKeys, Required }) list.Clear();
            _plan = null;
            ClearPreview();
            MissingText = null;
            _missingRows = new List<int>();
            if (p != null)
            {
                foreach (var c in p.Columns.Where(c => c.ExtraSpacesCount > 0))
                    Trim.Add(new ColumnOption(c.Name, $"{c.ExtraSpacesCount:N0} value(s)", true, Invalidate));
                foreach (var c in p.Columns.Where(c => c.InconsistentVariants.Count > 0))
                    Unify.Add(new ColumnOption(c.Name, string.Join("; ", c.InconsistentVariants.Take(2).Select(g => string.Join(" / ", g.Select(v => "\"" + v + "\"")))), true, Invalidate));
                foreach (var c in p.Columns.Where(c => c.NumbersStoredAsText > 0))
                    Numbers.Add(new ColumnOption(c.Name, $"{c.NumbersStoredAsText:N0} value(s)", true, Invalidate));
                foreach (var c in p.Columns.Where(c => c.DatesStoredAsText > 0))
                    Dates.Add(new ColumnOption(c.Name, $"{c.DatesStoredAsText:N0} value(s)", true, Invalidate));
                foreach (var c in p.Columns.Where(c => !string.IsNullOrWhiteSpace(c.Name)))
                {
                    DuplicateKeys.Add(new ColumnOption(c.Name, null, false, Invalidate));
                    Required.Add(new ColumnOption(c.Name, c.BlankCount > 0 ? $"{c.BlankCount:N0} blank" : null, c.Role == ColumnRole.Identifier && c.BlankCount > 0, null));
                }
                _blankRows = p.BlankRowCount > 0;
                _duplicates = p.DuplicateRowCount > 0;
            }
            TextColumns = p == null ? new List<string>() : p.Columns.Where(c => c.DataType == ColumnDataType.Text || c.DataType == ColumnDataType.Mixed).Select(c => c.Name).ToList();
            _caseColumn = p?.Columns.FirstOrDefault(c => c.Role == ColumnRole.Category && TextColumns.Contains(c.Name))?.Name ?? TextColumns.FirstOrDefault();
            _case = TextCase.None;
            foreach (var n in new[] { nameof(TextColumns), nameof(CaseColumn), nameof(Case), nameof(RemoveBlankRows), nameof(RemoveDuplicates), nameof(BlankRowsText), nameof(DuplicatesText), nameof(NothingDetected), nameof(HasPlan), nameof(PlanSummary) })
                OnPropertyChanged(n);
        }

        /// <summary>Any option change makes the previous preview stale; the user must preview again before applying.</summary>
        private void Invalidate()
        {
            if (_plan == null) return;
            _plan = null;
            ClearPreview();
            OnPropertyChanged(nameof(HasPlan));
            OnPropertyChanged(nameof(PlanSummary));
        }

        private void ClearPreview()
        {
            Changes.Clear();
            PlanLines.Clear();
            Warnings.Clear();
        }

        private CleaningOptions Options()
        {
            var o = new CleaningOptions
            {
                TrimColumns = Trim.Where(x => x.IsSelected).Select(x => x.Name).ToList(),
                UnifyColumns = Unify.Where(x => x.IsSelected).Select(x => x.Name).ToList(),
                NumberColumns = Numbers.Where(x => x.IsSelected).Select(x => x.Name).ToList(),
                TextDateColumns = Dates.Where(x => x.IsSelected).Select(x => x.Name).ToList(),
                RemoveBlankRows = _blankRows,
                RemoveDuplicates = _duplicates,
                DuplicateKeyColumns = DuplicateKeys.Where(x => x.IsSelected).Select(x => x.Name).ToList(),
                BackupSheet = _backup,
                FormatDateColumns = _formatDates,
                DateFormat = _dateFormat
            };
            // Trimming is a prerequisite for unifying spellings and comparing duplicates reliably.
            foreach (var u in o.UnifyColumns) if (!o.TrimColumns.Contains(u)) o.TrimColumns.Add(u);
            if (_case != TextCase.None && _caseColumn != null) o.CaseColumns[_caseColumn] = _case;
            return o;
        }

        private async Task PreviewAsync()
        {
            var snapshot = _shell.Snapshot;
            if (snapshot == null) return;
            if (snapshot.Truncated)
            {
                _shell.ShowBanner(BannerKind.Warning, "Only part of the data was analyzed (row limit in Settings). Raise the limit and analyze again before cleaning, so every row is covered.");
                return;
            }
            var options = Options();
            CleaningPlan plan = null;
            if (!await _shell.RunAsync("Working out the changes...", async (ct, progress) =>
                    plan = await Task.Run(() => new CleaningPlanner().Plan(snapshot, options, ct), ct)))
                return;
            _plan = plan;
            ClearPreview();
            foreach (var kv in plan.Counts.Where(kv => kv.Value > 0)) PlanLines.Add($"{kv.Key}: {kv.Value:N0}");
            if (plan.DateFormatColumns.Count > 0) PlanLines.Add($"Date format {plan.DateFormat}: {string.Join(", ", plan.DateFormatColumns.Select(c => plan.Headers[c]))}");
            if (PlanLines.Count == 0) PlanLines.Add("Nothing to change with these options.");
            foreach (var w in plan.Warnings) Warnings.Add(w);
            if (plan.Changes.Count > 0) Warnings.Add("Cells that contain formulas are never changed; they are skipped when the plan is applied.");

            var region = plan.Region;
            foreach (var c in plan.Changes.Take(MaxPreviewRows))
                Changes.Add(new ChangePreview
                {
                    Row = (region.FirstDataRow + c.Row).ToString(CultureInfo.CurrentCulture),
                    Column = plan.Headers[c.Column],
                    Before = Show(c.Before, false),
                    After = Show(c.After, plan.DateFormatColumns.Contains(c.Column)),
                    Operation = c.Operation
                });
            foreach (var r in plan.DuplicateRows.Take(Math.Max(0, MaxPreviewRows - Changes.Count)))
                Changes.Add(new ChangePreview { Row = (region.FirstDataRow + r).ToString(CultureInfo.CurrentCulture), Column = "(whole row)", Before = "duplicate", After = "removed", Operation = CleaningPlanner.OpDuplicate });
            OnPropertyChanged(nameof(HasPlan));
            OnPropertyChanged(nameof(PlanSummary));
        }

        private static string Show(object v, bool asDate) => v switch
        {
            null => "(empty)",
            string s => "\"" + s.Replace(" ", "·") + "\"",   // middle dots make spaces visible
            double d when asDate && d >= 1 && d < 2958466 => DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.CurrentCulture),
            double d => d.ToString("G15", CultureInfo.CurrentCulture),
            _ => Convert.ToString(v, CultureInfo.CurrentCulture)
        };

        private async Task ApplyAsync()
        {
            var plan = _plan;
            if (plan == null) return;
            var sb = new StringBuilder();
            sb.AppendLine($"These changes will be made to {plan.Region}:");
            sb.AppendLine();
            foreach (var line in PlanLines) sb.AppendLine("  " + line);
            sb.AppendLine();
            sb.AppendLine(plan.BackupSheet
                ? "A copy of the sheet is saved first, so you can go back to it."
                : "No backup copy will be made, and Excel's Undo cannot reverse these changes.");
            if (!_shell.Services.Dialogs.Confirm("Apply cleaning?", sb.ToString())) return;

            bool ok = false;
            await _shell.RunAsync("Applying changes...", (ct, progress) =>
            {
                var result = _shell.Services.Host.ApplyCleaning(plan);
                ok = result.Success;
                _shell.Services.Record("cleaning", result.Success ? "Cleaned " + plan.Region : "Cleaning failed", result.Message, result.Success, _shell.Context);
                _shell.ShowBanner(result.Success ? (result.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success) : BannerKind.Error,
                    result.Message + (result.Warnings.Count > 0 ? " " + string.Join(" ", result.Warnings) : string.Empty));
                return Task.CompletedTask;
            });
            if (!ok) return;
            var banner = _shell.BannerText;
            _shell.Services.Cache.Clear();
            await _shell.Data.AnalyzeAsync(force: true, navigate: false);   // show the cleaned data's profile
            if (_shell.BannerText == null) _shell.ShowBanner(BannerKind.Success, banner);
        }

        private async Task SelectBlanksAsync()
        {
            var region = _shell.Profile?.Region;
            if (region == null) return;
            await _shell.RunAsync("Selecting blank cells...", (ct, progress) =>
            {
                var r = _shell.Services.Host.SelectBlankCells(region);
                _shell.ShowBanner(BannerKind.Info, r.Message);
                return Task.CompletedTask;
            });
        }

        private void FindMissing()
        {
            var snapshot = _shell.Snapshot;
            var profile = _shell.Profile;
            if (snapshot == null || profile == null) return;
            var cols = Required.Where(x => x.IsSelected).Select(x => profile.Column(x.Name).Index).ToList();
            _missingRows = Enumerable.Range(0, snapshot.RowCount)
                .Where(r => cols.Any(c => snapshot.Columns[c][r] == null || snapshot.Columns[c][r] is string s && s.Trim().Length == 0))
                .Select(snapshot.WorksheetRow).ToList();
            MissingText = _missingRows.Count == 0
                ? "Every row has a value in the required column(s)."
                : $"{_missingRows.Count:N0} row(s) are missing a required value. First rows: {string.Join(", ", _missingRows.Take(10))}{(_missingRows.Count > 10 ? ", ..." : string.Empty)}";
        }

        private void GoToMissing()
        {
            var region = _shell.Profile?.Region;
            if (region == null || _missingRows.Count == 0) return;
            var sb = new StringBuilder();
            foreach (var row in _missingRows)
            {
                var part = ExcelAddress.Range(row, region.FirstColumn, row, region.LastColumn, absolute: false);
                if (sb.Length + part.Length + 1 > 250) break;
                if (sb.Length > 0) sb.Append(',');
                sb.Append(part);
            }
            try { _shell.Services.Host.GoTo(region.SheetName, sb.ToString()); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, "Could not select the rows: " + ex.Message); }
        }
    }

    public sealed class AutomateViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;

        public AutomateViewModel(ShellViewModel shell)
        {
            _shell = shell;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            CombineCommand = new AsyncCommand(CombineSheetsAsync, () => !shell.IsBusy && Sheets.Count(s => s.IsSelected) >= 2);
            BrowseCommand = new RelayCommand(Browse, () => !shell.IsBusy);
            RemoveFileCommand = new RelayCommand(p => { if (p is string f) Files.Remove(f); });
            ConsolidateCommand = new AsyncCommand(ConsolidateAsync, () => !shell.IsBusy && Files.Count > 0);
            FormatTableCommand = new AsyncCommand(FormatTableAsync, () => !shell.IsBusy && shell.HasProfile);
            ExportCommand = new AsyncCommand(p => ExportAsync(p as string), _ => !shell.IsBusy);
            AutoFormatCommand = new AsyncCommand(AutoFormatAsync, () => !shell.IsBusy && (_autoWidth || _autoHeight || _autoBorders));
            SaveFormatCommand = new RelayCommand(SaveFormatDefaults);
            RefreshFormatTargetCommand = new RelayCommand(RefreshFormatTarget, () => !shell.IsBusy);
            LoadFormatDefaults();
        }

        // ---- Auto formatting ------------------------------------------------------------------------

        public static IReadOnlyList<string> BorderStyles { get; } = new[] { "All borders", "Outside borders", "Inside borders", "Header borders" };
        private bool _wholeSheet, _autoWidth = true, _wrapCapped = true, _autoHeight = true, _autoBorders = true;
        private string _maxWidth = "60", _borderStyle = "All borders", _formatTarget;
        public ICommand AutoFormatCommand { get; }
        public ICommand SaveFormatCommand { get; }
        public ICommand RefreshFormatTargetCommand { get; }
        public bool FormatSelection { get => !_wholeSheet; set => FormatWholeSheet = !value; }
        public bool FormatWholeSheet { get => _wholeSheet; set { if (Set(ref _wholeSheet, value)) { OnPropertyChanged(nameof(FormatSelection)); RefreshFormatTarget(); } } }
        public bool AutoWidth { get => _autoWidth; set { if (Set(ref _autoWidth, value)) CommandManager.InvalidateRequerySuggested(); } }
        public string MaxWidth { get => _maxWidth; set => Set(ref _maxWidth, value); }
        public bool WrapCapped { get => _wrapCapped; set => Set(ref _wrapCapped, value); }
        public bool AutoHeight { get => _autoHeight; set { if (Set(ref _autoHeight, value)) CommandManager.InvalidateRequerySuggested(); } }
        public bool AutoBorders { get => _autoBorders; set { if (Set(ref _autoBorders, value)) CommandManager.InvalidateRequerySuggested(); } }
        public string BorderStyle { get => _borderStyle; set { if (value != null) Set(ref _borderStyle, value); } }
        public string FormatTarget { get => _formatTarget; private set => Set(ref _formatTarget, value); }

        private AutoFormatOptions FormatOptions() => new AutoFormatOptions
        {
            Scope = _wholeSheet ? FormatScope.Sheet : FormatScope.Selection,
            ColumnWidth = _autoWidth,
            MaxColumnWidth = double.TryParse(_maxWidth, NumberStyles.Float, CultureInfo.CurrentCulture, out double w) && w >= 5 ? Math.Min(w, 255) : 60,
            WrapCappedColumns = _wrapCapped,
            RowHeight = _autoHeight,
            Borders = _autoBorders,
            BorderStyle = (BorderOption)Math.Max(0, BorderStyles.ToList().IndexOf(_borderStyle))
        };

        private void LoadFormatDefaults()
        {
            var s = _shell.Services.Settings;
            _wholeSheet = s.Get("autoformat.scope") == "sheet";
            _autoWidth = s.Get("autoformat.width", "1") != "0";
            _maxWidth = s.Get("autoformat.maxWidth", "60");
            _wrapCapped = s.Get("autoformat.wrap", "1") != "0";
            _autoHeight = s.Get("autoformat.height", "1") != "0";
            _autoBorders = s.Get("autoformat.borders", "1") != "0";
            var style = s.Get("autoformat.borderStyle");
            if (BorderStyles.Contains(style)) _borderStyle = style;
        }

        private void SaveFormatDefaults()
        {
            var s = _shell.Services.Settings;
            s.Set("autoformat.scope", _wholeSheet ? "sheet" : "selection");
            s.Set("autoformat.width", _autoWidth ? "1" : "0");
            s.Set("autoformat.maxWidth", FormatOptions().MaxColumnWidth.ToString(CultureInfo.InvariantCulture));
            s.Set("autoformat.wrap", _wrapCapped ? "1" : "0");
            s.Set("autoformat.height", _autoHeight ? "1" : "0");
            s.Set("autoformat.borders", _autoBorders ? "1" : "0");
            s.Set("autoformat.borderStyle", _borderStyle);
            _shell.ShowBanner(BannerKind.Success, "Formatting choices saved; they are used every time you open Automate.");
        }

        private void RefreshFormatTarget()
        {
            try { FormatTarget = "Applies to " + _shell.Services.Host.DescribeFormatTarget(_wholeSheet ? FormatScope.Sheet : FormatScope.Selection); }
            catch (Exception ex) when (ex is UserFacingException || ex is System.Runtime.InteropServices.COMException) { FormatTarget = ex.Message; }
        }

        private async Task AutoFormatAsync()
        {
            var o = FormatOptions();
            string target;
            try { target = _shell.Services.Host.DescribeFormatTarget(o.Scope); }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            FormatTarget = "Applies to " + target;
            var parts = new List<string>();
            if (o.Borders) parts.Add(BorderStyle.ToLowerInvariant());
            if (o.ColumnWidth) parts.Add($"column widths fitted to the longest value (max {o.MaxColumnWidth:0})");
            if (o.RowHeight) parts.Add("row heights fitted to the content");
            if (!_shell.Services.Dialogs.Confirm("Apply formatting?", $"{target}\n\nWill get: {string.Join("; ", parts)}.\n\nCell values are not changed. Excel cannot undo formatting done by an add-in."))
                return;
            await _shell.RunAsync("Formatting...", (ct, progress) =>
            {
                Finish(_shell.Services.Host.AutoFormat(o), "Auto formatting " + target);
                return Task.CompletedTask;
            });
        }

        public ShellViewModel Shell => _shell;
        public ObservableCollection<ColumnOption> Sheets { get; } = new ObservableCollection<ColumnOption>();
        public ObservableCollection<string> Files { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand CombineCommand { get; }
        public ICommand BrowseCommand { get; }
        public ICommand RemoveFileCommand { get; }
        public ICommand ConsolidateCommand { get; }
        public ICommand FormatTableCommand { get; }
        public ICommand ExportCommand { get; }
        public string TableTarget => _shell.Profile == null ? "Analyze data first to choose the range." : $"Range: {_shell.Profile.Region}" + (_shell.Profile.Region.TableName != null ? $" (already the table {_shell.Profile.Region.TableName}; style and formats are refreshed)" : string.Empty);

        public void LoadSheets()
        {
            Sheets.Clear();
            try
            {
                foreach (var name in _shell.Services.Host.GetSheetNames())
                    Sheets.Add(new ColumnOption(name, null, false, null));
            }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); }
            OnPropertyChanged(nameof(TableTarget));
            RefreshFormatTarget();
        }

        private async Task CombineSheetsAsync()
        {
            var names = Sheets.Where(s => s.IsSelected).Select(s => s.Name).ToList();
            await _shell.RunAsync("Reading sheets...", async (ct, progress) =>
            {
                var tables = new List<SourceTable>();
                for (int i = 0; i < names.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Report(new OperationProgress($"Reading {names[i]}", 100.0 * i / names.Count));
                    tables.Add(_shell.Services.Host.ReadSheetTable(names[i]));
                    await Dispatcher.Yield(DispatcherPriority.Background);
                }
                var combined = await Task.Run(() => CombinePlanner.Combine(tables), ct);
                Finish(_shell.Services.Host.WriteCombined(combined, "Combined data"), "Combined " + string.Join(", ", names));
            });
        }

        private void Browse()
        {
            foreach (var f in _shell.Services.Dialogs.OpenFiles("Choose workbooks to consolidate",
                         "Excel and CSV files|*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv|All files|*.*"))
                if (!Files.Contains(f, StringComparer.OrdinalIgnoreCase)) Files.Add(f);
        }

        private async Task ConsolidateAsync()
        {
            var files = Files.ToList();
            await _shell.RunAsync("Opening files...", async (ct, progress) =>
            {
                var tables = new List<SourceTable>();
                for (int i = 0; i < files.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Report(new OperationProgress($"Reading {Path.GetFileName(files[i])} ({i + 1} of {files.Count})", 100.0 * i / files.Count));
                    tables.Add(_shell.Services.Host.ReadFileTable(files[i]));
                    await Dispatcher.Yield(DispatcherPriority.Background);
                }
                var combined = await Task.Run(() => CombinePlanner.Combine(tables), ct);
                Finish(_shell.Services.Host.WriteCombined(combined, "Consolidated data"), $"Consolidated {files.Count} file(s)");
            });
        }

        private async Task FormatTableAsync()
        {
            var p = _shell.Profile;
            if (p == null) return;
            var formats = new Dictionary<int, string>();
            foreach (var c in p.Columns)
            {
                if (c.Role == ColumnRole.Date) formats[c.Index] = "dd-mmm-yyyy";
                else if (c.Role == ColumnRole.Measure && c.Numeric != null) formats[c.Index] = c.Numeric.AllIntegers ? "#,##0" : "#,##0.00";
            }
            if (!_shell.Services.Dialogs.Confirm("Format as table?",
                    $"{p.Region} will become a formatted Excel Table (green style, filters, frozen header) and {formats.Count} date/number column(s) get consistent formats. Cell values are not changed."))
                return;
            await _shell.RunAsync("Formatting...", (ct, progress) =>
            {
                Finish(_shell.Services.Host.FormatAsTable(p.Region, formats), "Formatted " + p.Region);
                return Task.CompletedTask;
            });
            _shell.Services.Cache.Clear();
        }

        private async Task ExportAsync(string kind)
        {
            if (!Enum.TryParse(kind, out ExportFormat format)) return;
            string sheet = _shell.Context?.SheetName ?? "Sheet";
            string filter = format == ExportFormat.Pdf ? "PDF|*.pdf" : format == ExportFormat.Csv ? "CSV (UTF-8)|*.csv" : "Excel workbook|*.xlsx";
            string ext = format == ExportFormat.Pdf ? ".pdf" : format == ExportFormat.Csv ? ".csv" : ".xlsx";
            var path = _shell.Services.Dialogs.SaveFile("Export the active sheet", filter, TextUtil.SafeSheetName(sheet) + ext);
            if (path == null) return;
            await _shell.RunAsync("Exporting...", (ct, progress) =>
            {
                Finish(_shell.Services.Host.ExportActiveSheet(format, path), $"Exported {sheet} to {Path.GetFileName(path)}");
                return Task.CompletedTask;
            });
        }

        private void Finish(OperationResult r, string history)
        {
            _shell.Services.Record("automation", (r.Success ? string.Empty : "Failed: ") + history, r.Message, r.Success, _shell.Context);
            var kind = !r.Success ? BannerKind.Error : r.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
            _shell.ShowBanner(kind, r.Message + (r.Warnings.Count > 0 ? " " + string.Join(" ", r.Warnings.Take(5)) : string.Empty));
        }
    }
}
