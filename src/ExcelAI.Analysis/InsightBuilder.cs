using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Analysis
{
    /// <summary>Turns profile statistics into plain-language, actionable insights.</summary>
    public static class InsightBuilder
    {
        public static IEnumerable<Insight> Build(DatasetProfile p)
        {
            var list = new List<Insight>();
            Summary(p, list);
            DataQuality(p, list);
            Measures(p, list);
            Categories(p, list);
            Trend(p, list);
            return list;
        }

        private static void Summary(DatasetProfile p, List<Insight> list)
        {
            int measures = p.Columns.Count(c => c.Role == ColumnRole.Measure);
            int cats = p.Columns.Count(c => c.Role == ColumnRole.Category);
            int dates = p.Columns.Count(c => c.Role == ColumnRole.Date);
            int ids = p.Columns.Count(c => c.Role == ColumnRole.Identifier);
            list.Add(new Insight
            {
                Severity = InsightSeverity.Info,
                Category = InsightCategory.Summary,
                Title = $"{p.RowCount:N0} records across {p.ColumnCount} columns",
                Detail = $"{measures} numeric measure(s), {cats} grouping column(s), {dates} date column(s) and {ids} identifier column(s)." +
                         (p.Truncated ? " Only the first rows up to the configured limit were analyzed." : string.Empty)
            });
        }

        private static void DataQuality(DatasetProfile p, List<Insight> list)
        {
            if (p.DuplicateRowCount > 0)
                list.Add(new Insight
                {
                    Severity = InsightSeverity.Warning,
                    Category = InsightCategory.DataQuality,
                    Title = $"{p.DuplicateRowCount:N0} duplicate row(s)",
                    Detail = "These rows repeat an earlier row exactly in every column. Review them before totalling, as they may double-count transactions.",
                    Rows = p.DuplicateRowSamples.ToList()
                });

            if (p.BlankRowCount > 0)
                list.Add(new Insight
                {
                    Severity = InsightSeverity.Notice,
                    Category = InsightCategory.DataQuality,
                    Title = $"{p.BlankRowCount:N0} completely blank row(s)",
                    Detail = "Blank rows inside a data block break Excel's automatic range detection, sorting and filtering.",
                    Rows = p.BlankRowSamples.ToList()
                });

            var blanky = p.Columns.Where(c => c.BlankCount > 0 && c.DataType != ColumnDataType.Empty)
                .OrderByDescending(c => c.BlankCount).ToList();
            foreach (var c in blanky.Where(c => c.Role == ColumnRole.Identifier || c.Role == ColumnRole.Measure || c.Role == ColumnRole.Date).Take(4))
                list.Add(new Insight
                {
                    Severity = c.Role == ColumnRole.Identifier ? InsightSeverity.Warning : InsightSeverity.Notice,
                    Category = InsightCategory.DataQuality,
                    ColumnName = c.Name,
                    Title = $"{c.BlankCount:N0} missing value(s) in {c.Name}",
                    Detail = $"{100.0 * c.BlankCount / Math.Max(1, p.RowCount):0.#}% of rows have no {c.Name}."
                });
            var otherBlanks = blanky.Where(c => !(c.Role == ColumnRole.Identifier || c.Role == ColumnRole.Measure || c.Role == ColumnRole.Date)).ToList();
            if (otherBlanks.Count > 0)
                list.Add(new Insight
                {
                    Severity = InsightSeverity.Info,
                    Category = InsightCategory.DataQuality,
                    Title = $"Blank cells in {otherBlanks.Count} other column(s)",
                    Detail = string.Join(", ", otherBlanks.Take(6).Select(c => $"{c.Name} ({c.BlankCount:N0})")) + (otherBlanks.Count > 6 ? ", ..." : ".")
                });

            foreach (var c in p.Columns)
            {
                if (c.EmptyColumn()) list.Add(Q(InsightSeverity.Notice, c, $"{c.Name} is empty", "The column has a header but no values."));
                if (c.NumbersStoredAsText > 0)
                    list.Add(Q(InsightSeverity.Warning, c, $"{c.NumbersStoredAsText:N0} number(s) stored as text in {c.Name}",
                        "SUM, SUMIFS and PivotTables ignore numbers stored as text, so totals will be understated."));
                if (c.DatesStoredAsText > 0)
                    list.Add(Q(InsightSeverity.Warning, c, $"{c.DatesStoredAsText:N0} date(s) stored as text in {c.Name}",
                        "Text dates cannot be grouped by month or compared with date criteria."));
                if (c.ErrorCount > 0)
                    list.Add(Q(InsightSeverity.Warning, c, $"{c.ErrorCount:N0} error value(s) in {c.Name}",
                        "Cells contain errors such as #N/A or #VALUE!, which break totals that include them."));
                if (c.ExtraSpacesCount > 0)
                    list.Add(Q(InsightSeverity.Notice, c, $"{c.ExtraSpacesCount:N0} value(s) with extra spaces in {c.Name}",
                        "Leading, trailing or double spaces make identical values look different to lookups and PivotTables."));
                if (c.InconsistentVariants.Count > 0)
                    list.Add(Q(InsightSeverity.Notice, c, $"Inconsistent spellings in {c.Name}",
                        "Values that differ only by case or spacing: " +
                        string.Join("; ", c.InconsistentVariants.Take(4).Select(g => string.Join(" / ", g.Select(v => "\"" + v + "\"")))) + "."));
                if (c.DataType == ColumnDataType.Mixed)
                    list.Add(Q(InsightSeverity.Notice, c, $"Mixed data types in {c.Name}",
                        $"{c.NumberCount:N0} numbers, {c.TextCount:N0} text, {c.DateCount:N0} dates. Calculations may skip some rows."));
            }
        }

        private static bool EmptyColumn(this ColumnProfile c) => c.DataType == ColumnDataType.Empty;

        private static Insight Q(InsightSeverity s, ColumnProfile c, string title, string detail) =>
            new Insight { Severity = s, Category = InsightCategory.DataQuality, ColumnName = c.Name, Title = title, Detail = detail };

        private static void Measures(DatasetProfile p, List<Insight> list)
        {
            foreach (var c in p.Columns.Where(x => x.Role == ColumnRole.Measure && x.Numeric != null)
                         .OrderByDescending(x => SemanticDictionary.MeasurePriority(x.Tag)).Take(4))
            {
                var s = c.Numeric;
                list.Add(new Insight
                {
                    Severity = InsightSeverity.Info,
                    Category = InsightCategory.Pattern,
                    ColumnName = c.Name,
                    Title = $"{c.Name}: total {TextUtil.FormatNumber(s.Sum)}, average {TextUtil.FormatNumber(s.Mean)}",
                    Detail = $"Highest {TextUtil.FormatNumber(s.Max)} (row {s.MaxAt.WorksheetRow}), lowest {TextUtil.FormatNumber(s.Min)} (row {s.MinAt.WorksheetRow}), median {TextUtil.FormatNumber(s.Median)}.",
                    Rows = new List<int> { s.MaxAt.WorksheetRow, s.MinAt.WorksheetRow }
                });

                bool monetary = c.Tag != SemanticTag.Price;
                if (s.NegativeCount > 0 && monetary)
                    list.Add(new Insight
                    {
                        Severity = InsightSeverity.Notice,
                        Category = InsightCategory.Pattern,
                        ColumnName = c.Name,
                        Title = $"{s.NegativeCount:N0} negative value(s) in {c.Name}",
                        Detail = "Negative amounts usually mean refunds, reversals or credit notes. Confirm they are expected before reporting totals."
                    });

                if (s.OutlierCount > 0)
                    list.Add(new Insight
                    {
                        Severity = InsightSeverity.Notice,
                        Category = InsightCategory.Pattern,
                        ColumnName = c.Name,
                        Title = $"{s.OutlierCount:N0} unusual value(s) in {c.Name}",
                        Detail = $"Values outside {TextUtil.FormatNumber(s.LowerFence)} to {TextUtil.FormatNumber(s.UpperFence)} (3 x interquartile range). " +
                                 "Largest: " + string.Join(", ", s.OutlierSamples.Take(3).Select(o => $"{TextUtil.FormatNumber(o.Value)} (row {o.WorksheetRow})")) + ".",
                        Rows = s.OutlierSamples.Select(o => o.WorksheetRow).ToList()
                    });
            }
        }

        private static void Categories(DatasetProfile p, List<Insight> list)
        {
            foreach (var c in RoleClassifier.RankedCategories(p).Take(3))
            {
                if (c.TopValues.Count == 0) continue;
                var top = c.TopValues[0];
                double share = 100.0 * top.Count / Math.Max(1, c.NonBlankCount);
                list.Add(new Insight
                {
                    Severity = InsightSeverity.Info,
                    Category = InsightCategory.Pattern,
                    ColumnName = c.Name,
                    Title = $"{c.Name}: {c.DistinctCount:N0}{(c.DistinctCapped ? "+" : string.Empty)} groups, largest is \"{top.Value}\" ({share:0.#}% of rows)",
                    Detail = "Top values: " + string.Join(", ", c.TopValues.Take(5).Select(v => $"{v.Value} ({v.Count:N0})")) + "."
                });
            }
        }

        private static void Trend(DatasetProfile p, List<Insight> list)
        {
            var t = p.MonthlyTrend;
            if (t.Count < 2) return;
            var last = t[t.Count - 1];
            var prev = t[t.Count - 2];
            string change = prev.Total == 0 ? "n/a" : $"{100.0 * (last.Total - prev.Total) / Math.Abs(prev.Total):+0.#;-0.#;0}%";
            var best = t.OrderByDescending(x => x.Total).First();
            var worst = t.OrderBy(x => x.Total).First();
            list.Add(new Insight
            {
                Severity = InsightSeverity.Info,
                Category = InsightCategory.Trend,
                Title = $"{p.TrendMeasure} by month: {last.Label} {TextUtil.FormatNumber(last.Total)} ({change} vs {prev.Label})",
                Detail = $"{t.Count} months from {t[0].Label} to {last.Label} using {p.TrendDate}. Best month {best.Label} ({TextUtil.FormatNumber(best.Total)}), weakest {worst.Label} ({TextUtil.FormatNumber(worst.Total)})."
            });

            // Largest month-on-month swing.
            MonthlyPoint from = null, to = null;
            double maxSwing = 0;
            for (int i = 1; i < t.Count; i++)
            {
                if (t[i - 1].Total == 0) continue;
                double pct = (t[i].Total - t[i - 1].Total) / Math.Abs(t[i - 1].Total);
                if (Math.Abs(pct) > Math.Abs(maxSwing)) { maxSwing = pct; from = t[i - 1]; to = t[i]; }
            }
            if (from != null && Math.Abs(maxSwing) >= 0.25 && t.Count >= 3)
                list.Add(new Insight
                {
                    Severity = InsightSeverity.Notice,
                    Category = InsightCategory.Trend,
                    Title = $"Largest month-on-month change: {maxSwing * 100:+0.#;-0.#}% in {to.Label}",
                    Detail = $"{p.TrendMeasure} moved from {TextUtil.FormatNumber(from.Total)} in {from.Label} to {TextUtil.FormatNumber(to.Total)} in {to.Label}."
                });
        }
    }
}
