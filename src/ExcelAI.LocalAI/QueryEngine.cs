using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;

namespace ExcelAI.LocalAI
{
    public sealed class GroupRow
    {
        public string Label { get; set; }
        public double Value { get; set; }
        public int Rows { get; set; }
    }

    public sealed class PeriodRow
    {
        public DateTime Start { get; set; }
        public double Value { get; set; }
        public int Rows { get; set; }
    }

    public sealed class IdMatch
    {
        public string Id { get; set; }
        public List<int> WorksheetRows { get; } = new List<int>();
        public string Values { get; set; }
    }

    /// <summary>
    /// Deterministic answers computed from the analyzed data. A language model never produces numbers:
    /// it only chooses what to compute; this class computes it.
    /// Matching follows Excel's *IFS rules: case-insensitive text equality, numeric comparisons on numbers only.
    /// </summary>
    public sealed class QueryEngine
    {
        private readonly DatasetSnapshot _data;

        public QueryEngine(DatasetSnapshot data) => _data = data ?? throw new ArgumentNullException(nameof(data));

        public bool Matches(int r, IEnumerable<Condition> conditions) => conditions.All(c => Matches(r, c));

        private bool Matches(int r, Condition c)
        {
            object v = _data.Columns[c.Column.Index][r];
            switch (c.Operator)
            {
                case ConditionOperator.Equal: return Equal(v, c.Value);
                case ConditionOperator.NotEqual: return !Equal(v, c.Value);
                case ConditionOperator.Contains:
                    return Convert.ToString(v, CultureInfo.CurrentCulture)?.IndexOf(Convert.ToString(c.Value, CultureInfo.CurrentCulture), StringComparison.OrdinalIgnoreCase) >= 0;
                case ConditionOperator.DateFrom: return Date(v) is double d && d >= ((DateTime)c.Value).ToOADate();
                case ConditionOperator.DateBefore: return Date(v) is double e && e < ((DateTime)c.Value).ToOADate();
            }
            if (!(v is double x) || !(c.Value is double y)) return false;
            return c.Operator switch
            {
                ConditionOperator.Greater => x > y,
                ConditionOperator.GreaterOrEqual => x >= y,
                ConditionOperator.Less => x < y,
                ConditionOperator.LessOrEqual => x <= y,
                _ => false
            };
        }

        private static double? Date(object v) => v is double d ? d : v is DateTime t ? t.ToOADate() : (double?)null;

        private static bool Equal(object cell, object value)
        {
            if (value is double n) return cell is double d && Math.Abs(d - n) < 1e-9;
            string s = Convert.ToString(value, CultureInfo.CurrentCulture) ?? string.Empty;
            if (cell is string cs) return string.Equals(cs.Trim(), s.Trim(), StringComparison.OrdinalIgnoreCase);
            if (cell is double cd) return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double sv) && Math.Abs(cd - sv) < 1e-9;
            return cell == null && s.Length == 0;
        }

        public List<int> Filter(IReadOnlyCollection<Condition> conditions) =>
            Enumerable.Range(0, _data.RowCount).Where(r => Matches(r, conditions)).ToList();

        /// <summary>Sum/Count/Average/Min/Max of a measure over matching rows. Count without a measure counts rows.</summary>
        public (double value, int rows) Calculate(ColumnProfile measure, Aggregation agg, IReadOnlyCollection<Condition> conditions)
        {
            var rows = Filter(conditions);
            return (Aggregate(measure, agg, rows), rows.Count);
        }

        public double Aggregate(ColumnProfile measure, Aggregation agg, IReadOnlyList<int> rows)
        {
            if (measure == null || agg == Aggregation.Count && measure.DataType != ColumnDataType.Number)
                return measure == null ? rows.Count : rows.Count(r => _data.Columns[measure.Index][r] != null);
            var nums = rows.Select(r => _data.Columns[measure.Index][r]).OfType<double>().ToList();
            switch (agg)
            {
                case Aggregation.Count: return nums.Count;
                case Aggregation.Average: return nums.Count == 0 ? 0 : nums.Average();
                case Aggregation.Min: return nums.Count == 0 ? 0 : nums.Min();
                case Aggregation.Max: return nums.Count == 0 ? 0 : nums.Max();
                default:
                {
                    double sum = 0, comp = 0;
                    foreach (var d in nums) { double y = d - comp, t = sum + y; comp = (t - sum) - y; sum = t; }
                    return sum;
                }
            }
        }

        public List<GroupRow> Summarize(ColumnProfile groupBy, ColumnProfile measure, Aggregation agg, IReadOnlyCollection<Condition> conditions)
        {
            var rows = Filter(conditions);
            var col = _data.Columns[groupBy.Index];
            return rows.GroupBy(r => Key(col[r]))
                .Select(g => new GroupRow { Label = Label(col[g.First()], groupBy), Value = Aggregate(measure, agg, g.ToList()), Rows = g.Count() })
                .OrderByDescending(g => g.Value).ToList();
        }

        /// <summary>
        /// The measure per day / week / month / quarter / year of a date column, from the first to the last period with
        /// data. For sums and counts a period without rows is 0; for average / min / max it is left out.
        /// </summary>
        public List<PeriodRow> PeriodTotals(ColumnProfile date, ColumnProfile measure, Aggregation agg, IReadOnlyCollection<Condition> conditions, ForecastPeriod period)
        {
            var col = _data.Columns[date.Index];
            var byPeriod = Filter(conditions).Select(r => (r, d: Date(col[r])))
                .Where(x => x.d.HasValue && x.d.Value >= 1 && x.d.Value < 2958466)
                .GroupBy(x => PeriodMath.Start(DateTime.FromOADate(x.d.Value), period))
                .ToDictionary(g => g.Key, g => g.Select(x => x.r).ToList());
            var result = new List<PeriodRow>();
            if (byPeriod.Count == 0) return result;
            bool fill = agg == Aggregation.Sum || agg == Aggregation.Count;
            for (var p = byPeriod.Keys.Min(); p <= byPeriod.Keys.Max(); p = PeriodMath.Next(p, period))
            {
                if (byPeriod.TryGetValue(p, out var rows)) result.Add(new PeriodRow { Start = p, Value = Aggregate(measure, agg, rows), Rows = rows.Count });
                else if (fill) result.Add(new PeriodRow { Start = p });
            }
            return result;
        }

        /// <summary>Conditions that keep the rows dated inside a period.</summary>
        public static List<Condition> Window(ColumnProfile date, PeriodRange range) => new List<Condition>
        {
            new Condition { Column = date, Operator = ConditionOperator.DateFrom, Value = range.From },
            new Condition { Column = date, Operator = ConditionOperator.DateBefore, Value = range.To }
        };

        public List<GroupRow> Duplicates(ColumnProfile column)
        {
            var col = _data.Columns[column.Index];
            return Enumerable.Range(0, _data.RowCount).Where(r => col[r] != null && !(col[r] is string s && s.Trim().Length == 0))
                .GroupBy(r => Key(col[r])).Where(g => g.Count() > 1)
                .Select(g => new GroupRow { Label = Label(col[g.First()], column), Rows = g.Count(), Value = _data.WorksheetRow(g.First()) })
                .OrderByDescending(g => g.Rows).ToList();
        }

        /// <summary>Identifiers that have every one of the given values in another column (e.g. both Void and Refund).</summary>
        public List<IdMatch> IdsWithAllValues(ColumnProfile id, ColumnProfile valueColumn, IReadOnlyList<string> values)
        {
            var ids = _data.Columns[id.Index];
            var vals = _data.Columns[valueColumn.Index];
            var result = new List<IdMatch>();
            foreach (var g in Enumerable.Range(0, _data.RowCount).Where(r => ids[r] != null).GroupBy(r => Key(ids[r])))
            {
                var present = g.Select(r => Convert.ToString(vals[r], CultureInfo.CurrentCulture)?.Trim()).Where(x => !string.IsNullOrEmpty(x))
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                if (!values.All(v => present.Contains(v, StringComparer.OrdinalIgnoreCase))) continue;
                var m = new IdMatch { Id = Label(ids[g.First()], id), Values = string.Join(", ", present) };
                m.WorksheetRows.AddRange(g.Select(_data.WorksheetRow));
                result.Add(m);
            }
            return result;
        }

        private static string Key(object v) => v switch
        {
            null => string.Empty,
            string s => s.Trim().ToLowerInvariant(),
            double d => "n:" + d.ToString("R", CultureInfo.InvariantCulture),
            _ => Convert.ToString(v, CultureInfo.InvariantCulture)
        };

        private static string Label(object v, ColumnProfile c) => v switch
        {
            null => "(blank)",
            string s when s.Trim().Length == 0 => "(blank)",
            double d when c.Role == ColumnRole.Date => DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.CurrentCulture),
            double d => d.ToString("G15", CultureInfo.CurrentCulture),
            string s => s.Trim(),
            _ => Convert.ToString(v, CultureInfo.CurrentCulture)
        };
    }
}
