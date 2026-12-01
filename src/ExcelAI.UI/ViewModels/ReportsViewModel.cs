using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class KpiPreview
    {
        public string Label { get; set; }
        public string Value { get; set; }
    }

    public sealed class TablePreview
    {
        public string Title { get; set; }
        public string Note { get; set; }
        /// <summary>Formatted rows. Column names are c0..cn; captions hold the headers (DataGrid binding paths cannot contain punctuation).</summary>
        public DataView Rows { get; set; }
        public string RowCountText { get; set; }
    }

    public sealed class ReportsViewModel : ObservableObject
    {
        private const int PreviewRows = 60;
        private readonly ShellViewModel _shell;
        private Recommendation _current;
        private ReportDocument _document;
        private string _category, _measure, _date;
        private bool _live = true;
        private bool _suppressRebuild;
        private string _costNote;

        public ReportsViewModel(ShellViewModel shell)
        {
            _shell = shell;
            AnalyzeCommand = new AsyncCommand(() => shell.Data.AnalyzeAsync(force: false, navigate: false), () => !shell.IsBusy);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _document != null);
            CloseCommand = new RelayCommand(() => { Current = null; Document = null; });
            SetModeCommand = new RelayCommand(p => LiveFormulas = !string.Equals(p as string, "Values", StringComparison.Ordinal));
            shell.AnalysisChanged += (s, e) => Rebuild();
        }

        public ShellViewModel Shell => _shell;
        public ICommand AnalyzeCommand { get; }
        public ICommand CreateCommand { get; }
        public ICommand CloseCommand { get; }
        public ICommand SetModeCommand { get; }
        public ObservableCollection<RecommendationItem> Recommendations { get; } = new ObservableCollection<RecommendationItem>();
        public ObservableCollection<KpiPreview> Kpis { get; } = new ObservableCollection<KpiPreview>();
        public ObservableCollection<TablePreview> Tables { get; } = new ObservableCollection<TablePreview>();
        public ObservableCollection<string> Notes { get; } = new ObservableCollection<string>();

        public Recommendation Current
        {
            get => _current;
            private set { if (Set(ref _current, value)) { OnPropertyChanged(nameof(HasCurrent)); OnPropertyChanged(nameof(Why)); OnPropertyChanged(nameof(Title)); } }
        }
        public bool HasCurrent => _current != null;
        public string Title => _current?.Title;
        public string Why => _current?.Explanation;

        public ReportDocument Document
        {
            get => _document;
            private set { if (Set(ref _document, value)) OnPropertyChanged(nameof(HasDocument)); }
        }
        public bool HasDocument => _document != null;

        /// <summary>Live formulas (default) or a static snapshot of values.</summary>
        public bool LiveFormulas { get => _live; set { if (Set(ref _live, value)) { OnPropertyChanged(nameof(ValuesOnly)); UpdateCost(); } } }
        public bool ValuesOnly { get => !_live; set => LiveFormulas = !value; }
        public string CostNote { get => _costNote; private set => Set(ref _costNote, value); }

        // ---- Customisation (only the columns the report kind uses are shown) -----------------------------

        public List<string> CategoryOptions { get; private set; } = new List<string>();
        public List<string> MeasureOptions { get; private set; } = new List<string>();
        public List<string> DateOptions { get; private set; } = new List<string>();
        public bool CanChooseCategory => _current?.Report?.Category != null;
        public bool CanChooseMeasure => _current?.Report != null && _current.Report.Measures.Count > 0 && _current.Report.Kind != ReportKind.Reconciliation && _current.Report.Kind != ReportKind.RevenueExpense;
        public bool CanChooseDate => _current?.Report?.Date != null;

        // Null is ignored: a ComboBox pushes null back while its item list is being replaced.
        public string Category { get => _category; set { if (value != null && Set(ref _category, value)) _ = RebuildPreviewAsync(); } }
        public string Measure { get => _measure; set { if (value != null && Set(ref _measure, value)) _ = RebuildPreviewAsync(); } }
        public string DateColumn { get => _date; set { if (value != null && Set(ref _date, value)) _ = RebuildPreviewAsync(); } }

        private void Rebuild()
        {
            Recommendations.Clear();
            foreach (var r in _shell.Recommendations.Where(r => r.Report != null)) Recommendations.Add(new RecommendationItem(_shell, r));
            Current = null;
            Document = null;
            ClearPreview();
        }

        public async Task OpenAsync(Recommendation rec)
        {
            if (rec?.Report == null || _shell.Profile == null) return;
            var p = _shell.Profile;
            Current = rec;
            _suppressRebuild = true;
            CategoryOptions = p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2).Select(c => c.Name).ToList();
            if (rec.Report.Kind == ReportKind.TopBottom)
                CategoryOptions = p.Columns.Where(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.FreeText) && c.DistinctCount > 2).Select(c => c.Name).ToList();
            MeasureOptions = p.Columns.Where(c => c.Role == ColumnRole.Measure).Select(c => c.Name).ToList();
            DateOptions = p.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null).Select(c => c.Name).ToList();
            // Publish the option lists before the selections so combo boxes never see a value missing from their list.
            foreach (var n in new[] { nameof(CategoryOptions), nameof(MeasureOptions), nameof(DateOptions), nameof(CanChooseCategory), nameof(CanChooseMeasure), nameof(CanChooseDate) })
                OnPropertyChanged(n);
            _category = rec.Report.Category; OnPropertyChanged(nameof(Category));
            _measure = rec.Report.Measures.FirstOrDefault(); OnPropertyChanged(nameof(Measure));
            _date = rec.Report.Date; OnPropertyChanged(nameof(DateColumn));
            _suppressRebuild = false;
            await RebuildPreviewAsync();
        }

        private ReportRequest CurrentRequest()
        {
            var r = _current.Report.Clone();
            if (CanChooseCategory && !string.IsNullOrEmpty(_category)) r.Category = _category;
            if (CanChooseMeasure && !string.IsNullOrEmpty(_measure)) r.Measures[0] = _measure;
            if (CanChooseDate && !string.IsNullOrEmpty(_date)) r.Date = _date;
            if (r.Kind == ReportKind.MonthlyMis || r.Kind == ReportKind.FinancialMis)
                r.Measures = r.Measures.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            return r;
        }

        private async Task RebuildPreviewAsync()
        {
            if (_suppressRebuild || _current == null) return;
            var snapshot = _shell.Snapshot;
            var profile = _shell.Profile;
            if (snapshot == null || profile == null) return;
            var request = CurrentRequest();
            var caps = _shell.Services.Capabilities;
            ReportDocument doc = null;
            bool ok = await _shell.RunAsync("Building report preview...", async (ct, progress) =>
            {
                doc = await Task.Run(() => _shell.Services.Reports.Build(request, snapshot, profile, caps, ct), ct);
            });
            if (!ok) return;
            Document = doc;
            ShowPreview(doc);
        }

        private void ClearPreview()
        {
            Kpis.Clear();
            Tables.Clear();
            Notes.Clear();
            CostNote = null;
        }

        private void ShowPreview(ReportDocument doc)
        {
            ClearPreview();
            foreach (var k in doc.Kpis) Kpis.Add(new KpiPreview { Label = k.Label, Value = Format(k.Value, k.Format) });
            foreach (var t in doc.Tables) Tables.Add(ToPreview(t));
            foreach (var n in doc.Notes) Notes.Add(n);
            UpdateCost();
        }

        private void UpdateCost()
        {
            if (_document == null || _shell.Profile == null) { CostNote = null; return; }
            long work = (long)_document.FormulaCount * Math.Max(1, _shell.Profile.RowCount);
            CostNote = !_live
                ? "The report will contain fixed values. Create it again to update it."
                : work > 300_000_000L
                    ? $"{_document.FormulaCount:N0} formulas over {_shell.Profile.RowCount:N0} rows may make this workbook recalculate slowly. Consider 'Values only'."
                    : $"{_document.FormulaCount:N0} live formulas (SUMIFS, COUNTIFS...) that recalculate when the data changes.";
        }

        private static TablePreview ToPreview(ReportTable t)
        {
            var dt = new DataTable();
            for (int c = 0; c < t.Columns.Count; c++)
                dt.Columns.Add(new DataColumn("c" + c, typeof(string)) { Caption = t.Columns[c].Header });
            foreach (var row in t.Rows.Take(PreviewRows).Concat(t.Total != null ? new[] { t.Total } : new ReportRow[0]))
                dt.Rows.Add(row.Cells.Select((cell, i) => (object)Format(cell.Value, i == 0 && !(cell.Value is string) ? t.Columns[0].Format : t.Columns[i].Format)).ToArray());
            return new TablePreview
            {
                Title = t.Title,
                Note = t.Note,
                Rows = dt.DefaultView,
                RowCountText = t.Rows.Count > PreviewRows ? $"Preview shows {PreviewRows} of {t.Rows.Count:N0} rows; the report will contain all of them." : null
            };
        }

        internal static string Format(object v, CellFormat f)
        {
            switch (v)
            {
                case null: return string.Empty;
                case string s: return s;
                case double d:
                    switch (f)
                    {
                        case CellFormat.Integer: return d.ToString("#,##0", CultureInfo.CurrentCulture);
                        case CellFormat.Percent: return d.ToString("0.0%", CultureInfo.CurrentCulture);
                        case CellFormat.Month: return DateTime.FromOADate(d).ToString("MMM yyyy", CultureInfo.CurrentCulture);
                        case CellFormat.Date: return DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.CurrentCulture);
                        case CellFormat.Text: return d.ToString("G15", CultureInfo.CurrentCulture);
                        default: return d.ToString("#,##0.00", CultureInfo.CurrentCulture);
                    }
                default: return Convert.ToString(v, CultureInfo.CurrentCulture);
            }
        }

        private async Task CreateAsync()
        {
            var doc = _document;
            var profile = _shell.Profile;
            if (doc == null || profile == null) return;
            bool live = _live;
            await _shell.RunAsync("Writing report to a new sheet...", (ct, progress) =>
            {
                var result = _shell.Services.Host.CreateReport(profile.Region, doc, live);
                _shell.Services.Record("report", (result.Success ? "Created " : "Failed: ") + doc.Title, result.Message, result.Success, _shell.Context);
                _shell.ShowBanner(result.Success ? BannerKind.Success : BannerKind.Error, result.Message);
                return Task.CompletedTask;
            });
        }
    }
}
