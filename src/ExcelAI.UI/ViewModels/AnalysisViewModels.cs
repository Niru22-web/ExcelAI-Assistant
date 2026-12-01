using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class HomeViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;

        public HomeViewModel(ShellViewModel shell)
        {
            _shell = shell;
            AnalyzeCommand = new AsyncCommand(() => shell.Data.AnalyzeAsync(force: false, navigate: true), () => !shell.IsBusy);
            OpenFormulasCommand = new RelayCommand(() => shell.Navigate(Page.Formulas));
            OpenPivotsCommand = new AsyncCommand(async () =>
            {
                shell.Navigate(Page.PivotTables);
                await shell.EnsureAnalysisAsync();
            }, () => !shell.IsBusy);
            RefreshPivotsCommand = new AsyncCommand(() => shell.PivotTables.RefreshAllAsync(), () => !shell.IsBusy);
            shell.AnalysisChanged += (s, e) => { OnPropertyChanged(nameof(LastAnalysis)); OnPropertyChanged(nameof(TopRecommendations)); };
        }

        public ShellViewModel Shell => _shell;
        public ICommand AnalyzeCommand { get; }
        public ICommand OpenFormulasCommand { get; }
        public ICommand OpenPivotsCommand { get; }
        public ICommand RefreshPivotsCommand { get; }
        public ObservableCollection<HistoryEntry> Recent { get; } = new ObservableCollection<HistoryEntry>();

        public string ExcelDescription
        {
            get
            {
                try { return _shell.Services.Capabilities.Description; }
                catch { return "Excel version not detected"; }
            }
        }

        public string LastAnalysis
        {
            get
            {
                var p = _shell.Profile;
                if (p == null) return null;
                return $"{p.Region}: {p.RowCount:N0} rows, {p.ColumnCount} columns, {p.Insights.Count(i => i.Severity == InsightSeverity.Warning)} warning(s), analyzed in {p.Elapsed.TotalSeconds:0.0} s";
            }
        }

        public System.Collections.Generic.IEnumerable<RecommendationItem> TopRecommendations =>
            _shell.Recommendations.Take(3).Select(r => new RecommendationItem(_shell, r));

        public void Refresh()
        {
            Recent.Clear();
            try { foreach (var h in _shell.Services.History.GetRecent(8)) Recent.Add(h); }
            catch (Exception ex) { _shell.Services.Log.Warn("History could not be loaded.", ex); }
            OnPropertyChanged(nameof(ExcelDescription));
            _shell.RefreshContext();
        }
    }

    public sealed class InsightItem
    {
        private readonly ShellViewModel _shell;
        public InsightItem(ShellViewModel shell, Insight insight)
        {
            _shell = shell;
            Insight = insight;
            GoToCommand = new RelayCommand(GoTo, () => insight.Rows.Count > 0 && shell.Profile != null);
        }

        public Insight Insight { get; }
        public string Title => Insight.Title;
        public string Detail => Insight.Detail;
        public string Severity => Insight.Severity.ToString();
        public string Category => Insight.Category == InsightCategory.DataQuality ? "Data quality" : Insight.Category.ToString();
        public bool HasRows => Insight.Rows.Count > 0;
        public string GoToText => Insight.Rows.Count == 1 ? $"Go to row {Insight.Rows[0]}" : $"Select {Insight.Rows.Count} rows";
        public ICommand GoToCommand { get; }

        /// <summary>Selects the sample rows within the data block (address list capped at Excel's 255-character limit).</summary>
        private void GoTo()
        {
            var r = _shell.Profile.Region;
            var sb = new StringBuilder();
            foreach (var row in Insight.Rows.Distinct().OrderBy(x => x))
            {
                var part = ExcelAddress.Range(row, r.FirstColumn, row, r.LastColumn, absolute: false);
                if (sb.Length + part.Length + 1 > 250) break;
                if (sb.Length > 0) sb.Append(',');
                sb.Append(part);
            }
            try { _shell.Services.Host.GoTo(r.SheetName, sb.ToString()); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, "Could not select the rows: " + ex.Message); }
        }
    }

    public sealed class ColumnItem
    {
        public ColumnItem(ColumnProfile c, int rows) { Column = c; Rows = rows; }
        public ColumnProfile Column { get; }
        private int Rows { get; }
        public string Name => string.IsNullOrWhiteSpace(Column.Name) ? "(no header)" : Column.Name;
        public string Letter => Column.ColumnLetter;
        public string Role => Column.Role == ColumnRole.FreeText ? "Text" : Column.Role.ToString();
        public string TypeText => Column.DataType.ToString() + (Column.Tag != SemanticTag.None && Column.Tag.ToString() != Column.Role.ToString() ? " / " + Column.Tag : string.Empty);
        public string Fill => Rows == 0 ? "-" : (100.0 * Column.NonBlankCount / Rows).ToString("0.#", CultureInfo.CurrentCulture) + "% filled";
        public string Distinct => Column.DistinctCount.ToString("N0", CultureInfo.CurrentCulture) + (Column.DistinctCapped ? "+" : string.Empty) + " distinct";
        public string Stats
        {
            get
            {
                if (Column.Numeric != null)
                    return $"Sum {TextUtil.FormatNumber(Column.Numeric.Sum)}  |  Min {TextUtil.FormatNumber(Column.Numeric.Min)}  |  Max {TextUtil.FormatNumber(Column.Numeric.Max)}  |  Avg {TextUtil.FormatNumber(Column.Numeric.Mean)}";
                if (Column.Dates != null)
                    return $"{Column.Dates.Min:dd-MMM-yyyy} to {Column.Dates.Max:dd-MMM-yyyy}  |  {Column.Dates.DistinctMonths} month(s)";
                if (Column.TopValues.Count > 0)
                    return "Top: " + string.Join(", ", Column.TopValues.Take(3).Select(v => $"{TextUtil.Truncate(v.Value, 18)} ({v.Count:N0})"));
                return string.Empty;
            }
        }
        public string Reason => Column.RoleReason;
    }

    public sealed class RecommendationItem
    {
        private readonly ShellViewModel _shell;
        public RecommendationItem(ShellViewModel shell, Recommendation r)
        {
            _shell = shell;
            Recommendation = r;
            ApplyCommand = new RelayCommand(Apply, () => r.IsExecutable && !shell.IsBusy);
        }

        public Recommendation Recommendation { get; }
        public string Title => Recommendation.Title;
        public string Explanation => Recommendation.Explanation;
        public string Kind => Recommendation.Kind switch
        {
            RecommendationKind.PivotTable => "PivotTable",
            RecommendationKind.Chart => "Chart",
            RecommendationKind.Formula => "Formula",
            RecommendationKind.Report => "Report",
            RecommendationKind.Dashboard => "Dashboard",
            _ => "Data quality"
        };
        public string Score => Recommendation.Score.ToString("0", CultureInfo.InvariantCulture);
        public string Detail => Recommendation.Pivot?.Describe() ?? Recommendation.Formula?.Formula;
        public string ApplyText => Recommendation.Formula != null ? "Use formula" : Recommendation.Report != null ? "Preview report" : Recommendation.Dashboard != null ? "Design dashboard" : "Preview and create";
        public ICommand ApplyCommand { get; }

        private void Apply()
        {
            if (Recommendation.Dashboard != null)
            {
                _shell.Navigate(Page.Dashboard);
                _shell.Dashboard.Open(Recommendation);
            }
            else if (Recommendation.Report != null)
            {
                _shell.Navigate(Page.Reports);
                _ = _shell.Reports.OpenAsync(Recommendation);
            }
            else if (Recommendation.Pivot != null)
            {
                _shell.PivotTables.OpenSpec(Recommendation.Pivot, Recommendation.Explanation);
                _shell.Navigate(Page.PivotTables);
            }
            else if (Recommendation.Formula != null)
            {
                _shell.Formulas.ShowSuggestion(Recommendation.Formula, Recommendation.Title);
                _shell.Navigate(Page.Formulas);
            }
        }
    }

    public sealed class AnalysisViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private string _summary;
        private string _filter = "All";

        public AnalysisViewModel(ShellViewModel shell)
        {
            _shell = shell;
            AnalyzeCommand = new AsyncCommand(() => AnalyzeAsync(force: false, navigate: false), () => !shell.IsBusy);
            ReanalyzeCommand = new AsyncCommand(() => AnalyzeAsync(force: true, navigate: false), () => !shell.IsBusy && shell.HasProfile);
            SetFilterCommand = new RelayCommand(p => Filter = p?.ToString() ?? "All");
            shell.AnalysisChanged += (s, e) => Rebuild();
        }

        public ShellViewModel Shell => _shell;
        public ICommand AnalyzeCommand { get; }
        public ICommand ReanalyzeCommand { get; }
        public ICommand SetFilterCommand { get; }

        public ObservableCollection<InsightItem> Insights { get; } = new ObservableCollection<InsightItem>();
        public ObservableCollection<ColumnItem> Columns { get; } = new ObservableCollection<ColumnItem>();
        public ObservableCollection<RecommendationItem> Recommendations { get; } = new ObservableCollection<RecommendationItem>();

        public string Summary { get => _summary; private set => Set(ref _summary, value); }

        /// <summary>Recommendation filter: All, PivotTable, Chart, Formula.</summary>
        public string Filter
        {
            get => _filter;
            set { if (Set(ref _filter, value)) RebuildRecommendations(); }
        }

        public async Task<bool> AnalyzeAsync(bool force, bool navigate)
        {
            if (navigate) _shell.Navigate(Page.Data);
            var services = _shell.Services;
            return await _shell.RunAsync("Locating data...", async (ct, progress) =>
            {
                var region = services.Host.ResolveDataRegion();
                if (!force && services.Cache.TryGet(region, out var cachedProfile, out var cachedSnapshot))
                {
                    var cachedRecs = await Task.Run(() => services.Recommendations.Recommend(cachedProfile, RecommendationContextFor()), ct);
                    _shell.SetAnalysis(cachedProfile, cachedRecs, cachedSnapshot);
                    _shell.ShowBanner(BannerKind.Info, "Showing the earlier analysis of this unchanged range. Use Re-analyze to read it again.");
                    return;
                }

                var snapshot = await services.Host.ReadDatasetAsync(region, services.MaxRowsToAnalyze, progress, ct);
                var profile = await Task.Run(() => services.Profiler.Profile(snapshot, progress, ct), ct);
                var recs = await Task.Run(() => services.Recommendations.Recommend(profile, RecommendationContextFor()), ct);
                services.Cache.Put(region, profile, snapshot);
                _shell.SetAnalysis(profile, recs, snapshot);
                services.Log.Info($"Analyzed {region} ({profile.RowCount} rows x {profile.ColumnCount} columns) in {profile.Elapsed.TotalMilliseconds:0} ms.");
                services.Record("analysis", $"Analyzed {region}", $"{profile.RowCount:N0} rows, {profile.ColumnCount} columns, {recs.Count} recommendations", true, _shell.Context);
                if (snapshot.Truncated)
                    _shell.ShowBanner(BannerKind.Warning, $"Only the first {snapshot.RowCount:N0} rows were analyzed (limit set in Settings).");
            });
        }

        private RecommendationContext RecommendationContextFor() => new RecommendationContext
        {
            Capabilities = _shell.Services.Capabilities,
            TargetSheet = _shell.Context?.SheetName
        };

        private void Rebuild()
        {
            var p = _shell.Profile;
            Insights.Clear();
            Columns.Clear();
            if (p == null) { Summary = null; RebuildRecommendations(); return; }
            Summary = $"{p.Region}  |  {p.RowCount:N0} rows x {p.ColumnCount} columns  |  {p.BlankCellCount:N0} blank cells  |  {p.DuplicateRowCount:N0} duplicate rows";
            foreach (var i in p.Insights.OrderByDescending(i => i.Severity).ThenBy(i => i.Category)) Insights.Add(new InsightItem(_shell, i));
            foreach (var c in p.Columns) Columns.Add(new ColumnItem(c, p.RowCount));
            RebuildRecommendations();
        }

        private void RebuildRecommendations()
        {
            Recommendations.Clear();
            foreach (var r in _shell.Recommendations)
            {
                if (_filter == "PivotTable" && r.Kind != RecommendationKind.PivotTable) continue;
                if (_filter == "Chart" && r.Kind != RecommendationKind.Chart) continue;
                if (_filter == "Formula" && r.Kind != RecommendationKind.Formula) continue;
                if (_filter == "Report" && r.Kind != RecommendationKind.Report) continue;
                Recommendations.Add(new RecommendationItem(_shell, r));
            }
        }
    }
}

