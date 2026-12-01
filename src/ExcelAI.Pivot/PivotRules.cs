using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;

namespace ExcelAI.Pivot
{
    internal static class PivotHelpers
    {
        public static ColumnProfile PrimaryMeasure(DatasetProfile p) =>
            Measures(p).FirstOrDefault();

        public static IEnumerable<ColumnProfile> Measures(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Measure && c.Numeric != null && c.Tag != SemanticTag.Price)
                .OrderByDescending(c => MeasurePriority(c.Tag)).ThenByDescending(c => c.NumberCount).ThenBy(c => c.Index);

        public static int MeasurePriority(SemanticTag t) => t switch
        {
            SemanticTag.Revenue => 6, SemanticTag.Amount => 5, SemanticTag.Salary => 4, SemanticTag.Expense => 4, SemanticTag.Quantity => 3, _ => 2
        };

        public static int CategoryPriority(SemanticTag t) => t switch
        {
            SemanticTag.Location => 6, SemanticTag.Department => 5, SemanticTag.Employee => 5, SemanticTag.Category => 5,
            SemanticTag.Product => 4, SemanticTag.Status => 4, SemanticTag.Customer => 3, SemanticTag.Mode => 3, SemanticTag.Period => 3, _ => 2
        };

        /// <summary>Categories suitable as PivotTable rows, best first.</summary>
        public static List<ColumnProfile> Categories(DatasetProfile p, int maxDistinct = 500) =>
            p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && c.DistinctCount <= maxDistinct && !string.IsNullOrWhiteSpace(c.Name))
                .OrderByDescending(c => Score(c, p.RowCount)).ToList();

        public static double Score(ColumnProfile c, int rows)
        {
            double s = CategoryPriority(c.Tag) * 10;
            if (c.DistinctCount >= 3 && c.DistinctCount <= 40) s += 20;
            else if (c.DistinctCount <= 200) s += 10;
            else s -= 10;
            s += 10 * c.FillRate(rows);
            return s;
        }

        /// <summary>Normalised 0..1 usefulness used to vary scores between candidates.</summary>
        public static double Fit(ColumnProfile c, int rows) => Math.Max(0, Math.Min(1, (Score(c, rows) - 20) / 70));

        public static string NumberFormat(ColumnProfile m) =>
            m.Numeric != null && m.Numeric.AllIntegers ? "#,##0" : "#,##0.00";

        public static ColumnProfile CountField(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Identifier).OrderByDescending(c => c.NonBlankCount).FirstOrDefault()
            ?? p.Columns.OrderByDescending(c => c.NonBlankCount).First();

        public static PivotValueField Sum(ColumnProfile m) => new PivotValueField { Field = m.Name, Aggregation = Aggregation.Sum, NumberFormat = NumberFormat(m) };
        public static PivotValueField Count(ColumnProfile c) => new PivotValueField { Field = c.Name, Aggregation = Aggregation.Count, NumberFormat = "#,##0" };

        public static ColumnProfile PrimaryDate(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null && c.Dates.DistinctMonths >= 2).OrderByDescending(c => c.DateCount).FirstOrDefault();
    }

    /// <summary>"Center-wise Revenue", "Department-wise Salary": one category in rows, total of the main measure.</summary>
    public sealed class CategoryMeasurePivotRule : IRecommendationRule
    {
        public string Id => "pivot.categoryMeasure";
        public string DisplayName => "Category-wise totals";
        public string Description => "Totals of the main numeric column for each value of a grouping column.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var measures = PivotHelpers.Measures(p).Take(2).ToList();
            if (measures.Count == 0) yield break;
            var countField = PivotHelpers.CountField(p);
            int i = 0;
            foreach (var cat in PivotHelpers.Categories(p).Take(4))
            {
                var m = measures[0];
                var spec = new PivotSpec { Name = $"{cat.Name}-wise {m.Name}", SortByValueDescending = true };
                spec.Rows.Add(cat.Name);
                spec.Values.Add(PivotHelpers.Sum(m));
                if (countField.Name != cat.Name) spec.Values.Add(PivotHelpers.Count(countField));
                if (measures.Count > 1 && SemanticTagIsMoney(measures[1])) spec.Values.Add(PivotHelpers.Sum(measures[1]));
                yield return new Recommendation
                {
                    Kind = RecommendationKind.PivotTable,
                    Title = spec.Name,
                    Score = 60 + 25 * PivotHelpers.Fit(cat, p.RowCount) - 5 * i++,
                    Explanation = $"{cat.Name} has {cat.DistinctCount:N0} groups and {m.Name} is the main numeric column. Shows total {m.Name} and record count per {cat.Name}, largest first.",
                    Pivot = spec
                };
            }
        }

        private static bool SemanticTagIsMoney(ColumnProfile c) => c.Tag != SemanticTag.Quantity;
    }

    /// <summary>"Monthly Revenue": the main date column grouped by month (and year when the data spans years).</summary>
    public sealed class MonthlyTrendPivotRule : IRecommendationRule
    {
        public string Id => "pivot.monthly";
        public string DisplayName => "Monthly summary";
        public string Description => "Groups a date column by month to show totals over time.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var date = PivotHelpers.PrimaryDate(p);
            var m = PivotHelpers.PrimaryMeasure(p);
            if (date == null) yield break;

            var countField = PivotHelpers.CountField(p);
            var spec = new PivotSpec
            {
                Name = m != null ? $"Monthly {m.Name}" : "Monthly Transactions",
                DateField = date.Name,
                DateGrouping = date.Dates.DistinctYears > 1 ? DateGrouping.MonthsAndYears : DateGrouping.Months
            };
            spec.Rows.Add(date.Name);
            if (m != null) spec.Values.Add(PivotHelpers.Sum(m));
            spec.Values.Add(PivotHelpers.Count(countField));
            yield return new Recommendation
            {
                Kind = RecommendationKind.PivotTable,
                Title = spec.Name,
                Score = date.Dates.DistinctMonths >= 3 ? 82 : 60,
                Explanation = $"{date.Name} covers {date.Dates.DistinctMonths} months ({date.Dates.Min:MMM yyyy} to {date.Dates.Max:MMM yyyy}). Grouping by month shows the trend" + (m != null ? $" of {m.Name}." : " of transaction counts."),
                Pivot = spec
            };

            if (m != null && date.Dates.DistinctMonths >= 3)
            {
                var chart = spec.Clone();
                chart.Name = $"Monthly {m.Name} Trend";
                chart.Values = chart.Values.Take(1).ToList();
                chart.Chart = ChartKind.Line;
                yield return new Recommendation
                {
                    Kind = RecommendationKind.Chart,
                    Title = chart.Name + " (line chart)",
                    Score = 66,
                    Explanation = $"A line chart of monthly {m.Name} makes growth, dips and seasonality visible at a glance.",
                    Pivot = chart
                };
            }

            // Category by month cross-tab for the best category with few groups.
            var cat = PivotHelpers.Categories(p, 30).FirstOrDefault();
            if (m != null && cat != null && date.Dates.DistinctMonths >= 2)
            {
                var cross = new PivotSpec { Name = $"{cat.Name}-wise Monthly {m.Name}", DateField = date.Name, DateGrouping = spec.DateGrouping };
                cross.Rows.Add(cat.Name);
                cross.Columns.Add(date.Name);
                cross.Values.Add(PivotHelpers.Sum(m));
                yield return new Recommendation
                {
                    Kind = RecommendationKind.PivotTable,
                    Title = cross.Name,
                    Score = 64,
                    Explanation = $"Compares {m.Name} for each {cat.Name} month by month (MIS-style layout).",
                    Pivot = cross
                };
            }
        }
    }

    /// <summary>"Status-wise Transaction Summary": counts per category, useful for status/mode columns or data without measures.</summary>
    public sealed class CategoryCountPivotRule : IRecommendationRule
    {
        public string Id => "pivot.categoryCount";
        public string DisplayName => "Category-wise counts";
        public string Description => "Number of records per group, e.g. transactions per status or per payment mode.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var countField = PivotHelpers.CountField(p);
            var m = PivotHelpers.PrimaryMeasure(p);
            foreach (var cat in PivotHelpers.Categories(p, 200)
                         .Where(c => m == null || c.Tag == SemanticTag.Status || c.Tag == SemanticTag.Mode || c.Tag == SemanticTag.Category)
                         .Take(3))
            {
                var spec = new PivotSpec { Name = $"{cat.Name}-wise Transaction Summary", SortByValueDescending = true };
                spec.Rows.Add(cat.Name);
                spec.Values.Add(PivotHelpers.Count(countField.Name == cat.Name ? cat : countField));
                if (m != null) spec.Values.Add(PivotHelpers.Sum(m));
                yield return new Recommendation
                {
                    Kind = RecommendationKind.PivotTable,
                    Title = spec.Name,
                    Score = (cat.Tag == SemanticTag.Status || cat.Tag == SemanticTag.Mode ? 62 : 50) + 10 * PivotHelpers.Fit(cat, p.RowCount),
                    Explanation = $"Counts records for each of the {cat.DistinctCount:N0} {cat.Name} values" + (m != null ? $" with their total {m.Name}." : "."),
                    Pivot = spec
                };
            }
        }
    }

    /// <summary>Two-dimensional summary: best category in rows, a small category (2-8 values) in columns.</summary>
    public sealed class CrossTabPivotRule : IRecommendationRule
    {
        public string Id => "pivot.crossTab";
        public string DisplayName => "Cross-tab summaries";
        public string Description => "Rows by one category and columns by a second category with few values (e.g. Center by Status).";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var cats = PivotHelpers.Categories(p, 200);
            var small = cats.Where(c => c.DistinctCount >= 2 && c.DistinctCount <= 8).ToList();
            if (cats.Count < 2 || small.Count == 0) yield break;
            var m = PivotHelpers.PrimaryMeasure(p);
            var row = cats.First();
            var col = small.FirstOrDefault(c => c != row);
            if (col == null) yield break;

            var spec = new PivotSpec { Name = $"{row.Name} by {col.Name}" };
            spec.Rows.Add(row.Name);
            spec.Columns.Add(col.Name);
            spec.Values.Add(m != null ? PivotHelpers.Sum(m) : PivotHelpers.Count(PivotHelpers.CountField(p)));
            yield return new Recommendation
            {
                Kind = RecommendationKind.PivotTable,
                Title = spec.Name + (m != null ? $" ({m.Name})" : " (count)"),
                Score = 58 + 10 * PivotHelpers.Fit(row, p.RowCount),
                Explanation = $"Breaks each {row.Name} down by its {col.DistinctCount} {col.Name} values, e.g. to compare {string.Join(", ", col.TopValues.Take(3).Select(v => v.Value))}.",
                Pivot = spec
            };
        }
    }

    /// <summary>Average-based pivots for salary, price and rate style columns ("Department-wise Average Salary").</summary>
    public sealed class AveragePivotRule : IRecommendationRule
    {
        public string Id => "pivot.average";
        public string DisplayName => "Averages, minimums and maximums";
        public string Description => "Average, minimum and maximum of salary or rate columns per group.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var cat = PivotHelpers.Categories(p).FirstOrDefault();
            if (cat == null) yield break;
            foreach (var m in p.Columns.Where(c => c.Role == ColumnRole.Measure && c.Numeric != null &&
                                                   (c.Tag == SemanticTag.Salary || c.Tag == SemanticTag.Price)).Take(2))
            {
                var spec = new PivotSpec { Name = $"{cat.Name}-wise Average {m.Name}", SortByValueDescending = true };
                spec.Rows.Add(cat.Name);
                string fmt = PivotHelpers.NumberFormat(m);
                spec.Values.Add(new PivotValueField { Field = m.Name, Aggregation = Aggregation.Average, NumberFormat = "#,##0.00" });
                spec.Values.Add(new PivotValueField { Field = m.Name, Aggregation = Aggregation.Min, NumberFormat = fmt });
                spec.Values.Add(new PivotValueField { Field = m.Name, Aggregation = Aggregation.Max, NumberFormat = fmt });
                yield return new Recommendation
                {
                    Kind = RecommendationKind.PivotTable,
                    Title = spec.Name,
                    Score = 57,
                    Explanation = $"For a {m.Tag.ToString().ToLowerInvariant()} column like {m.Name}, averages and ranges per {cat.Name} are more meaningful than totals.",
                    Pivot = spec
                };
            }
        }
    }

    /// <summary>Charts backed by PivotTables: top-10 bar chart and share doughnut.</summary>
    public sealed class ChartRule : IRecommendationRule
    {
        public string Id => "chart.category";
        public string DisplayName => "Category charts";
        public string Description => "Top 10 bar charts and share-of-total doughnut charts.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var m = PivotHelpers.PrimaryMeasure(p);
            if (m == null) yield break;
            var cats = PivotHelpers.Categories(p);

            var many = cats.FirstOrDefault(c => c.DistinctCount > 10);
            if (many != null)
            {
                var spec = new PivotSpec { Name = $"Top 10 {many.Name} by {m.Name}", SortByValueDescending = true, TopN = 10, Chart = ChartKind.Bar };
                spec.Rows.Add(many.Name);
                spec.Values.Add(PivotHelpers.Sum(m));
                yield return new Recommendation
                {
                    Kind = RecommendationKind.Chart,
                    Title = spec.Name + " (bar chart)",
                    Score = 63,
                    Explanation = $"{many.Name} has {many.DistinctCount:N0} values; a top 10 bar chart highlights the biggest contributors to {m.Name}.",
                    Pivot = spec
                };
                var bottom = spec.Clone();
                bottom.Name = $"Bottom 10 {many.Name} by {m.Name}";
                bottom.SortByValueDescending = false;
                bottom.Chart = ChartKind.None;
                yield return new Recommendation
                {
                    Kind = RecommendationKind.PivotTable,
                    Title = bottom.Name,
                    Score = 47,
                    Explanation = $"Lists the 10 {many.Name} values with the lowest total {m.Name}.",
                    Pivot = bottom
                };
            }

            var few = cats.FirstOrDefault(c => c.DistinctCount >= 2 && c.DistinctCount <= 6);
            if (few != null && m.Numeric.NegativeCount == 0)
            {
                var spec = new PivotSpec { Name = $"{m.Name} Share by {few.Name}", Chart = ChartKind.Doughnut, SortByValueDescending = true };
                spec.Rows.Add(few.Name);
                spec.Values.Add(PivotHelpers.Sum(m));
                yield return new Recommendation
                {
                    Kind = RecommendationKind.Chart,
                    Title = spec.Name + " (doughnut chart)",
                    Score = 50,
                    Explanation = $"{few.Name} has only {few.DistinctCount} values, so a doughnut chart clearly shows each one's share of total {m.Name}.",
                    Pivot = spec
                };
            }

            var mid = cats.FirstOrDefault(c => c.DistinctCount >= 3 && c.DistinctCount <= 10);
            if (mid != null)
            {
                var spec = new PivotSpec { Name = $"{m.Name} by {mid.Name}", Chart = ChartKind.Column, SortByValueDescending = true };
                spec.Rows.Add(mid.Name);
                spec.Values.Add(PivotHelpers.Sum(m));
                yield return new Recommendation
                {
                    Kind = RecommendationKind.Chart,
                    Title = spec.Name + " (column chart)",
                    Score = 54,
                    Explanation = $"Compares total {m.Name} across the {mid.DistinctCount} {mid.Name} values.",
                    Pivot = spec
                };
            }
        }
    }

    public static class PivotRules
    {
        public static IEnumerable<IRecommendationRule> All() => new IRecommendationRule[]
        {
            new CategoryMeasurePivotRule(), new MonthlyTrendPivotRule(), new CategoryCountPivotRule(),
            new CrossTabPivotRule(), new AveragePivotRule(), new ChartRule()
        };
    }

    /// <summary>Checks a (possibly user-edited) spec against the dataset before Excel is touched.</summary>
    public static class PivotSpecValidator
    {
        public static List<string> Validate(PivotSpec spec, DatasetProfile profile)
        {
            var errors = new List<string>();
            if (spec == null) { errors.Add("No PivotTable configuration."); return errors; }
            var headers = profile.Columns.Select(c => c.Name).ToList();

            var blanks = profile.Columns.Where(c => string.IsNullOrWhiteSpace(c.Name)).ToList();
            if (blanks.Count > 0) errors.Add($"PivotTables need a header in every column; column {string.Join(", ", blanks.Select(c => c.ColumnLetter))} has none.");
            var dupes = headers.GroupBy(h => h.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
            if (dupes.Count > 0) errors.Add($"Duplicate column headers ({string.Join(", ", dupes)}). Excel will rename them; give each column a unique header first.");
            if (!profile.Region.HasHeader) errors.Add("The data has no header row. Add headers before creating a PivotTable.");

            foreach (var f in spec.AllFields.Distinct(StringComparer.OrdinalIgnoreCase))
                if (!headers.Contains(f, StringComparer.OrdinalIgnoreCase)) errors.Add($"Field \"{f}\" is not a column of the selected data.");

            var placed = spec.Rows.Concat(spec.Columns).Concat(spec.Filters).GroupBy(x => x, StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
            if (placed.Count > 0) errors.Add($"A field can be in only one of Rows, Columns or Filters: {string.Join(", ", placed)}.");
            if (spec.Rows.Count == 0 && spec.Columns.Count == 0 && spec.Values.Count == 0) errors.Add("Add at least one field to Rows, Columns or Values.");

            foreach (var v in spec.Values)
            {
                var col = profile.Column(v.Field);
                if (col == null) continue;
                if (v.Aggregation != Aggregation.Count && v.Aggregation != Aggregation.DistinctCount && col.DataType != ColumnDataType.Number)
                    errors.Add($"{v.Aggregation} of \"{v.Field}\" needs a numeric column; use Count instead.");
                if (v.Aggregation == Aggregation.DistinctCount)
                    errors.Add("Distinct Count needs the Data Model and is not supported by this assistant yet; use Count.");
            }

            if (spec.DateGrouping != DateGrouping.None)
            {
                var d = spec.DateField == null ? null : profile.Column(spec.DateField);
                if (d == null || d.Role != ColumnRole.Date) errors.Add($"Date grouping needs a date column; \"{spec.DateField}\" is not one.");
                else if (!spec.Rows.Contains(d.Name, StringComparer.OrdinalIgnoreCase) && !spec.Columns.Contains(d.Name, StringComparer.OrdinalIgnoreCase))
                    errors.Add($"Put \"{d.Name}\" in Rows or Columns to group it by month.");
            }
            if (spec.TopN < 0 || spec.TopN > 1000) errors.Add("Top N must be between 0 and 1000.");
            if (spec.TopN > 0 && spec.Rows.Count == 0) errors.Add("Top N needs a field in Rows.");
            if (spec.TopN > 0 && spec.Values.Count == 0) errors.Add("Top N needs a value field to rank by.");
            if (spec.Chart != ChartKind.None && spec.Values.Count == 0) errors.Add("A chart needs at least one value field.");
            return errors;
        }
    }
}
