using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Dashboard;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class SlicerOption : ObservableObject
    {
        private bool _selected;
        private readonly Action _changed;
        public SlicerOption(string name, bool selected, Action changed) { Name = name; _selected = selected; _changed = changed; }
        public string Name { get; }
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _changed(); } }
    }

    public sealed class BarItem
    {
        public string Label { get; set; }
        public string ValueText { get; set; }
        public double Width { get; set; }
        public bool Negative { get; set; }
    }

    public sealed class ChartPreview
    {
        public string Title { get; set; }
        public string Kind { get; set; }
        public List<BarItem> Bars { get; set; }
        public string More { get; set; }
    }

    public sealed class DashboardViewModel : ObservableObject
    {
        public const string None = "(none)";
        private const double BarMax = 150;
        private readonly ShellViewModel _shell;
        private Recommendation _current;
        private string _title, _measure, _date, _category, _distribution, _top;
        private ChartKind _categoryChart, _distributionChart;
        private int _topN = 10;
        private bool _timeline, _summary, _loading;
        private int _version;

        public DashboardViewModel(ShellViewModel shell)
        {
            _shell = shell;
            AnalyzeCommand = new AsyncCommand(() => shell.Data.AnalyzeAsync(force: false, navigate: false), () => !shell.IsBusy);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _current != null && Errors.Count == 0);
            CloseCommand = new RelayCommand(() => Current = null);
            shell.AnalysisChanged += (s, e) => Rebuild();
        }

        public ShellViewModel Shell => _shell;
        public ICommand AnalyzeCommand { get; }
        public ICommand CreateCommand { get; }
        public ICommand CloseCommand { get; }
        public ObservableCollection<RecommendationItem> Recommendations { get; } = new ObservableCollection<RecommendationItem>();
        public ObservableCollection<SlicerOption> Slicers { get; } = new ObservableCollection<SlicerOption>();
        public ObservableCollection<string> Errors { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ObservableCollection<KpiPreview> Kpis { get; } = new ObservableCollection<KpiPreview>();
        public ObservableCollection<ChartPreview> Charts { get; } = new ObservableCollection<ChartPreview>();

        public Recommendation Current
        {
            get => _current;
            private set { if (Set(ref _current, value)) { OnPropertyChanged(nameof(HasCurrent)); OnPropertyChanged(nameof(Why)); } }
        }
        public bool HasCurrent => _current != null;
        public string Why => _current?.Explanation;

        public List<string> MeasureOptions { get; private set; } = new List<string>();
        public List<string> DateOptions { get; private set; } = new List<string>();
        public List<string> CategoryOptions { get; private set; } = new List<string>();
        public List<string> DistributionOptions { get; private set; } = new List<string>();
        public List<string> TopOptions { get; private set; } = new List<string>();
        public IEnumerable<ChartKind> CategoryCharts => new[] { ChartKind.Bar, ChartKind.Column };
        public IEnumerable<ChartKind> DistributionCharts => new[] { ChartKind.Doughnut, ChartKind.Pie };

        // Setters ignore null: combo boxes push null while their item lists are being replaced.
        public string Title { get => _title; set { if (value != null && Set(ref _title, value)) Recompute(); } }
        public string Measure { get => _measure; set { if (value != null && Set(ref _measure, value)) Recompute(); } }
        public string DateColumn { get => _date; set { if (value != null && Set(ref _date, value)) Recompute(); } }
        public string Category { get => _category; set { if (value != null && Set(ref _category, value)) Recompute(); } }
        public string Distribution { get => _distribution; set { if (value != null && Set(ref _distribution, value)) Recompute(); } }
        public string TopField { get => _top; set { if (value != null && Set(ref _top, value)) Recompute(); } }
        public ChartKind CategoryChart { get => _categoryChart; set { if (Set(ref _categoryChart, value)) Recompute(); } }
        public ChartKind DistributionChart { get => _distributionChart; set { if (Set(ref _distributionChart, value)) Recompute(); } }
        public int TopN { get => _topN; set { if (Set(ref _topN, value)) Recompute(); } }
        public bool UseTimeline { get => _timeline; set { if (Set(ref _timeline, value)) Recompute(); } }
        public bool ShowSummaryTable { get => _summary; set { if (Set(ref _summary, value)) Recompute(); } }

        private void Rebuild()
        {
            Recommendations.Clear();
            foreach (var r in _shell.Recommendations.Where(r => r.Dashboard != null)) Recommendations.Add(new RecommendationItem(_shell, r));
            Current = null;
        }

        public void Open(Recommendation rec)
        {
            var p = _shell.Profile;
            if (rec?.Dashboard == null || p == null) return;
            var s = rec.Dashboard;
            _loading = true;
            Current = rec;
            List<string> WithNone(IEnumerable<ColumnProfile> cols) => new[] { None }.Concat(cols.Where(c => !string.IsNullOrWhiteSpace(c.Name)).Select(c => c.Name)).ToList();
            MeasureOptions = WithNone(p.Columns.Where(c => c.Role == ColumnRole.Measure && c.DataType == ColumnDataType.Number));
            DateOptions = WithNone(p.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null));
            CategoryOptions = WithNone(p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && c.DistinctCount <= 200));
            DistributionOptions = WithNone(p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && c.DistinctCount <= 12));
            TopOptions = WithNone(p.Columns.Where(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.FreeText) && c.DistinctCount > 2));
            foreach (var n in new[] { nameof(MeasureOptions), nameof(DateOptions), nameof(CategoryOptions), nameof(DistributionOptions), nameof(TopOptions) }) OnPropertyChanged(n);

            _title = s.Title; _measure = s.Measure ?? None; _date = s.Date ?? None; _category = s.Category ?? None;
            _distribution = s.Distribution ?? None; _top = s.TopField ?? None; _categoryChart = s.CategoryChart; _distributionChart = s.DistributionChart;
            _topN = s.TopN; _timeline = s.UseTimeline; _summary = s.ShowSummaryTable;
            foreach (var n in new[] { nameof(Title), nameof(Measure), nameof(DateColumn), nameof(Category), nameof(Distribution), nameof(TopField),
                                      nameof(CategoryChart), nameof(DistributionChart), nameof(TopN), nameof(UseTimeline), nameof(ShowSummaryTable) }) OnPropertyChanged(n);

            Slicers.Clear();
            foreach (var c in p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && c.DistinctCount <= DashboardPlanner.MaxSlicerItems && !string.IsNullOrWhiteSpace(c.Name)))
                Slicers.Add(new SlicerOption(c.Name, s.SlicerFields.Contains(c.Name, StringComparer.OrdinalIgnoreCase), Recompute));
            _loading = false;
            Recompute();
        }

        private static string Field(string v) => string.IsNullOrEmpty(v) || v == None ? null : v;

        private DashboardSpec CurrentSpec()
        {
            var spec = _current.Dashboard.Clone();
            spec.Title = (_title ?? string.Empty).Trim();
            spec.Measure = Field(_measure);
            spec.Date = Field(_date);
            spec.Category = Field(_category);
            spec.Distribution = Field(_distribution);
            spec.TopField = Field(_top);
            spec.CategoryChart = _categoryChart;
            spec.DistributionChart = _distributionChart;
            spec.TopN = _topN;
            spec.UseTimeline = _timeline;
            spec.ShowSummaryTable = _summary;
            spec.SlicerFields = Slicers.Where(x => x.IsSelected).Select(x => x.Name).ToList();
            return DashboardPlanner.Complete(spec, _shell.Profile);
        }

        private async void Recompute()
        {
            if (_loading || _current == null || _shell.Profile == null || _shell.Snapshot == null) return;
            int version = ++_version;
            var spec = CurrentSpec();
            var profile = _shell.Profile;
            var snapshot = _shell.Snapshot;
            Errors.Clear();
            foreach (var e in DashboardPlanner.Validate(spec, profile)) Errors.Add(e);
            if (Errors.Count > 0) { Kpis.Clear(); Charts.Clear(); Warnings.Clear(); return; }

            DashboardPreview preview;
            try { preview = await Task.Run(() => DashboardPlanner.Preview(spec, snapshot, profile)); }
            catch (Exception ex)
            {
                _shell.Services.Log.Warn("Dashboard preview failed.", ex);
                return;
            }
            if (version != _version) return; // a newer edit superseded this preview

            Kpis.Clear();
            foreach (var k in preview.Kpis.Take(4)) Kpis.Add(new KpiPreview { Label = k.Label, Value = ReportsViewModel.Format(k.Value, k.Format) });
            Charts.Clear();
            foreach (var c in preview.Charts)
            {
                var shown = c.Points.Take(12).ToList();
                double max = shown.Count == 0 ? 1 : Math.Max(1e-9, shown.Max(x => Math.Abs(x.Value)));
                Charts.Add(new ChartPreview
                {
                    Title = c.Title,
                    Kind = c.Chart + " chart",
                    Bars = shown.Select(x => new BarItem
                    {
                        Label = x.Label,
                        ValueText = ReportsViewModel.Format(x.Value, spec.Measure != null ? CellFormat.Number : CellFormat.Integer),
                        Width = Math.Max(2, BarMax * Math.Abs(x.Value) / max),
                        Negative = x.Value < 0
                    }).ToList(),
                    More = c.Points.Count > shown.Count ? $"+ {c.Points.Count - shown.Count} more" : null
                });
            }
            Warnings.Clear();
            foreach (var w in preview.Warnings) Warnings.Add(w);
            CommandManager.InvalidateRequerySuggested();
        }

        private async Task CreateAsync()
        {
            var profile = _shell.Profile;
            if (_current == null || profile == null) return;
            var spec = CurrentSpec();
            if (DashboardPlanner.Validate(spec, profile).Count > 0) return;
            await _shell.RunAsync("Building dashboard (PivotTables, charts, slicers)...", (ct, progress) =>
            {
                var result = _shell.Services.Host.CreateDashboard(profile.Region, spec);
                _shell.Services.Record("dashboard", (result.Success ? "Created " : "Failed: ") + spec.Title, result.Message, result.Success, _shell.Context);
                var kind = !result.Success ? BannerKind.Error : result.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, result.Message + (result.Warnings.Count > 0 ? " " + string.Join(" ", result.Warnings) : string.Empty));
                return Task.CompletedTask;
            });
        }
    }
}
