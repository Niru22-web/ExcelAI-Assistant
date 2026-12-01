using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;

namespace ExcelAI.Dashboard
{
    /// <summary>Validates dashboard specs and computes the numbers they will show (for preview and tests).</summary>
    public static class DashboardPlanner
    {
        public const int MaxSlicerItems = 200;
        public const int MaxSlicers = 4;

        public static List<string> Validate(DashboardSpec spec, DatasetProfile profile)
        {
            var errors = new List<string>();
            if (spec == null) { errors.Add("No dashboard configuration."); return errors; }
            if (string.IsNullOrWhiteSpace(spec.Title)) errors.Add("Give the dashboard a title.");
            if (!profile.Region.HasHeader) errors.Add("The data has no header row. Add headers before building a dashboard.");
            var blank = profile.Columns.Where(c => string.IsNullOrWhiteSpace(c.Name)).ToList();
            if (blank.Count > 0) errors.Add($"Every column needs a header for PivotTables; column {string.Join(", ", blank.Select(c => c.ColumnLetter))} has none.");
            var dupes = profile.Columns.GroupBy(c => c.Name.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
            if (dupes.Count > 0) errors.Add($"Duplicate column headers ({string.Join(", ", dupes)}). Give each column a unique header first.");

            ColumnProfile Need(string name, string what)
            {
                if (string.IsNullOrEmpty(name)) return null;
                var c = profile.Column(name);
                if (c == null) errors.Add($"{what} \"{name}\" is not a column of the analyzed data.");
                return c;
            }

            var m = Need(spec.Measure, "Measure");
            if (m != null && m.DataType != ColumnDataType.Number) errors.Add($"The measure \"{m.Name}\" must be numeric.");
            Need(spec.CountField, "Count field");
            var d = Need(spec.Date, "Date");
            if (d != null && d.Role != ColumnRole.Date) errors.Add($"\"{d.Name}\" does not contain dates.");
            Need(spec.Category, "Category");
            var dist = Need(spec.Distribution, "Distribution");
            Need(spec.TopField, "Top performers field");
            if (string.IsNullOrEmpty(spec.Category) && string.IsNullOrEmpty(spec.Date) && string.IsNullOrEmpty(spec.Distribution) && string.IsNullOrEmpty(spec.TopField))
                errors.Add("Choose at least one chart: a date trend, a category, a distribution or top performers.");
            if (dist != null && dist.DistinctCount > 12)
                errors.Add($"\"{dist.Name}\" has {dist.DistinctCount:N0} values; a pie or doughnut chart needs 12 or fewer. Pick another field.");
            if (spec.TopN < 3 || spec.TopN > 50) errors.Add("Top performers must show between 3 and 50 items.");
            if (spec.SlicerFields.Count > MaxSlicers) errors.Add($"Use at most {MaxSlicers} slicers.");
            foreach (var s in spec.SlicerFields)
            {
                var c = Need(s, "Slicer field");
                if (c != null && c.DistinctCount > MaxSlicerItems) errors.Add($"\"{c.Name}\" has {c.DistinctCount:N0} values, too many for a slicer (max {MaxSlicerItems}).");
            }
            if (spec.SlicerFields.Distinct(StringComparer.OrdinalIgnoreCase).Count() != spec.SlicerFields.Count) errors.Add("Each slicer field can be used once.");
            return errors;
        }

        /// <summary>Fills in the formatting facts the Excel builder needs from the analysis.</summary>
        public static DashboardSpec Complete(DashboardSpec spec, DatasetProfile profile)
        {
            var m = spec.Measure == null ? null : profile.Column(spec.Measure);
            spec.MeasureFormat = m?.Numeric != null && m.Numeric.AllIntegers ? "#,##0" : "#,##0.00";
            var d = spec.Date == null ? null : profile.Column(spec.Date);
            spec.DateSpansYears = d?.Dates != null && d.Dates.DistinctYears > 1;
            if (d != null && d.BlankCount > 0) spec.UseTimeline = false;
            if (string.IsNullOrEmpty(spec.CountField))
                spec.CountField = (profile.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier) ?? profile.Columns.OrderByDescending(c => c.NonBlankCount).First()).Name;
            return spec;
        }

        private static string Key(object v) => v switch
        {
            null => string.Empty,
            string s => s.Trim().Length == 0 ? string.Empty : s.ToLowerInvariant(),
            double x => "n:" + x.ToString("R", CultureInfo.InvariantCulture),
            _ => Convert.ToString(v, CultureInfo.InvariantCulture)
        };

        private static string Label(object v) => v switch
        {
            null => "(blank)",
            string s when s.Trim().Length == 0 => "(blank)",
            double x => x.ToString("G15", CultureInfo.CurrentCulture),
            _ => Convert.ToString(v, CultureInfo.CurrentCulture)
        };

        /// <summary>Unfiltered values of every dashboard element, matching PivotTable semantics (case-insensitive items, Sum ignores text).</summary>
        public static DashboardPreview Preview(DashboardSpec spec, DatasetSnapshot data, DatasetProfile profile)
        {
            var p = new DashboardPreview();
            int n = data.RowCount;
            object[] Col(string name) => name == null ? null : data.Columns[profile.Column(name).Index];
            var m = Col(spec.Measure);
            var count = Col(spec.CountField ?? spec.Measure);

            double Value(IEnumerable<int> rows) => m != null ? rows.Sum(r => m[r] is double x ? x : 0) : rows.Count(r => count != null && !IsBlank(count[r]));

            var all = Enumerable.Range(0, n).ToList();
            if (m != null)
            {
                int numeric = all.Count(r => m[r] is double);
                double total = Value(all);
                p.Kpis.Add(new ReportKpi("Total " + spec.Measure, total, CellFormat.Number));
                p.Kpis.Add(new ReportKpi("Average " + spec.Measure, numeric == 0 ? 0 : total / numeric, CellFormat.Number));
            }
            if (count != null)
                p.Kpis.Add(new ReportKpi("Transactions", (double)all.Count(r => !IsBlank(count[r])), CellFormat.Integer));

            string valueName = m != null ? spec.Measure : "Transactions";
            if (spec.Date != null)
            {
                var dc = profile.Column(spec.Date);
                var dates = data.Columns[dc.Index];
                var s = new PreviewSeries { Title = $"{valueName} by month", Chart = ChartKind.Line };
                foreach (var g in all.Where(r => dates[r] is double d && d >= 1).GroupBy(r => { var dt = DateTime.FromOADate((double)dates[r]); return dt.Year * 12 + dt.Month - 1; }).OrderBy(g => g.Key))
                    s.Points.Add(new PreviewPoint(new DateTime(g.Key / 12, g.Key % 12 + 1, 1).ToString("MMM yyyy", CultureInfo.InvariantCulture), Value(g)));
                p.Charts.Add(s);
            }
            if (spec.Category != null)
            {
                var cc = Col(spec.Category);
                p.Kpis.Add(new ReportKpi(spec.Category + " count", (double)all.Select(r => Key(cc[r])).Distinct().Count(), CellFormat.Integer));
            }
            PreviewSeries Grouped(string field, string title, ChartKind chart, int take, bool descending = true)
            {
                var col = Col(field);
                var groups = all.GroupBy(r => Key(col[r])).Select(g => new PreviewPoint(Label(col[g.First()]), Value(g)));
                groups = descending ? groups.OrderByDescending(x => x.Value) : groups.OrderBy(x => x.Value);
                var s = new PreviewSeries { Title = title, Chart = chart };
                s.Points.AddRange(groups.Take(take));
                return s;
            }
            if (spec.Category != null) p.Charts.Add(Grouped(spec.Category, $"{valueName} by {spec.Category}", spec.CategoryChart, 12));
            if (spec.Distribution != null) p.Charts.Add(Grouped(spec.Distribution, $"{valueName} share by {spec.Distribution}", spec.DistributionChart, 12));
            if (spec.TopField != null) p.Charts.Add(Grouped(spec.TopField, $"Top {spec.TopN} {spec.TopField} by {valueName}", ChartKind.Bar, spec.TopN));

            if (spec.Distribution != null && m != null && all.Any(r => m[r] is double x && x < 0))
                p.Warnings.Add($"{spec.Measure} has negative values; segments of the {spec.Distribution} chart can be misleading.");
            if (spec.Date != null && profile.Column(spec.Date).BlankCount > 0)
                p.Warnings.Add($"{spec.Date} has blank cells, so it may not group by month and the timeline may not be added.");
            return p;
        }

        private static bool IsBlank(object v) => v == null || v is string s && s.Trim().Length == 0;
    }

    /// <summary>Recommends one dashboard built from the dataset's strongest columns.</summary>
    public sealed class DashboardRecommendationRule : IRecommendationRule
    {
        public string Id => "dashboard.standard";
        public string DisplayName => "Dashboards";
        public string Description => "An interactive dashboard with KPI cards, PivotCharts and slicers.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var spec = Suggest(p);
            if (spec == null || DashboardPlanner.Validate(spec, p).Count > 0) yield break;
            var parts = new List<string>();
            if (spec.Date != null) parts.Add("monthly trend");
            if (spec.Category != null) parts.Add($"{spec.Category} comparison");
            if (spec.Distribution != null) parts.Add($"{spec.Distribution} share");
            if (spec.TopField != null) parts.Add($"top {spec.TopN} {spec.TopField}");
            yield return new Recommendation
            {
                Kind = RecommendationKind.Dashboard,
                Title = spec.Title,
                Dashboard = spec,
                Score = 86,
                Explanation = "KPI cards, " + string.Join(", ", parts) +
                              (spec.SlicerFields.Count > 0 ? $", with slicers for {string.Join(", ", spec.SlicerFields)}" : string.Empty) +
                              (spec.Date != null ? " and a date timeline" : string.Empty) + ". Everything filters together."
            };
        }

        public static DashboardSpec Suggest(DatasetProfile p)
        {
            var measures = p.Columns.Where(c => c.Role == ColumnRole.Measure && c.Numeric != null && c.Tag != SemanticTag.Price && !string.IsNullOrWhiteSpace(c.Name))
                .OrderByDescending(c => c.Tag == SemanticTag.Revenue ? 6 : c.Tag == SemanticTag.Amount ? 5 : c.Tag == SemanticTag.Quantity ? 2 : 3)
                .ThenByDescending(c => c.NumberCount).ToList();
            var cats = p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && !string.IsNullOrWhiteSpace(c.Name)).ToList();
            var date = p.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null && c.Dates.DistinctMonths >= 2).OrderByDescending(c => c.DateCount).FirstOrDefault();
            var m = measures.FirstOrDefault();

            int CatRank(ColumnProfile c) => c.Tag switch
            {
                SemanticTag.Location => 6, SemanticTag.Department => 5, SemanticTag.Category => 5, SemanticTag.Product => 4,
                SemanticTag.Employee => 4, SemanticTag.Customer => 3, _ => 2
            };
            var category = cats.Where(c => c.DistinctCount <= 50 && c.Tag != SemanticTag.Status && c.Tag != SemanticTag.Mode)
                .OrderByDescending(CatRank).ThenBy(c => Math.Abs(c.DistinctCount - 10)).FirstOrDefault();
            var distribution = cats.Where(c => c.DistinctCount <= 8 && c != category)
                .OrderByDescending(c => c.Tag == SemanticTag.Status || c.Tag == SemanticTag.Mode ? 2 : 1).ThenBy(c => c.DistinctCount).FirstOrDefault();
            var top = p.Columns.Where(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.FreeText) && c.DistinctCount > 10 && c != category && !string.IsNullOrWhiteSpace(c.Name)
                                           && c.DistinctCount < p.RowCount * 0.9)
                .OrderByDescending(CatRank).ThenBy(c => c.DistinctCount).FirstOrDefault();
            if (category == null && date == null && distribution == null) return null;

            var countField = p.Columns.Where(c => c.Role == ColumnRole.Identifier).OrderByDescending(c => c.NonBlankCount).FirstOrDefault()
                             ?? p.Columns.OrderByDescending(c => c.NonBlankCount).First();
            var slicers = new[] { category, distribution }
                .Concat(cats.Where(c => c.DistinctCount <= 30).OrderByDescending(CatRank))
                .Where(c => c != null && c.DistinctCount <= 30).Distinct().Take(3).Select(c => c.Name).ToList();

            return DashboardPlanner.Complete(new DashboardSpec
            {
                Title = m != null ? $"{m.Name} Dashboard" : "Transactions Dashboard",
                Measure = m?.Name,
                CountField = countField.Name,
                Date = date?.Name,
                Category = category?.Name,
                CategoryChart = category != null && category.DistinctCount <= 8 ? ChartKind.Column : ChartKind.Bar,
                Distribution = distribution?.Name,
                DistributionChart = ChartKind.Doughnut,
                TopField = top?.Name,
                TopN = 10,
                SlicerFields = slicers,
                UseTimeline = date != null && date.BlankCount == 0,
                ShowSummaryTable = category != null
            }, p);
        }
    }
}
