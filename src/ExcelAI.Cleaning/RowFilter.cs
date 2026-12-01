using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Picks the records of a table that meet several conditions (all of them, or any one), such as
    /// Status is one of Pending, Partial and Amount greater than 10,000 and Date between 01-04-2026 and 30-06-2026.
    /// Numbers, dates (also typed as text) and text are each compared the natural way; text ignores case and extra spaces.
    /// </summary>
    public static class RowFilter
    {
        public static readonly IReadOnlyList<(FilterOp Op, string Text)> Operators = new[]
        {
            (FilterOp.Equals, "equals"), (FilterOp.NotEquals, "is not"), (FilterOp.Contains, "contains"), (FilterOp.NotContains, "does not contain"),
            (FilterOp.StartsWith, "starts with"), (FilterOp.EndsWith, "ends with"), (FilterOp.OneOf, "is one of"), (FilterOp.NotOneOf, "is not one of"),
            (FilterOp.Greater, "greater than / after"), (FilterOp.GreaterOrEqual, "at least / on or after"), (FilterOp.Less, "less than / before"),
            (FilterOp.LessOrEqual, "at most / on or before"), (FilterOp.Between, "between"), (FilterOp.IsBlank, "is blank"), (FilterOp.NotBlank, "is not blank")
        };

        public static string OpText(FilterOp op) => Operators.First(o => o.Op == op).Text;
        public static bool NeedsValue(FilterOp op) => op != FilterOp.IsBlank && op != FilterOp.NotBlank;

        private static string Norm(string s) => Regex.Replace(s ?? string.Empty, @"\s+", " ").Trim().ToUpperInvariant();

        public static List<string> SplitList(string s) => (s ?? string.Empty).Split(new[] { ',', ';', '\n', '|' }, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()).Where(x => x.Length > 0).ToList();

        /// <summary>A condition ready to test: the column, and its value(s) as text, number and date.</summary>
        private sealed class Test
        {
            public int Col;
            public FilterCondition C;
            public bool DateColumn;
            public string Text, Text2;
            public double? Num, Num2;
            public HashSet<string> List;
            public List<double> ListNums;
        }

        public static string Describe(FilterSpec spec) =>
            string.Join(spec.MatchAll ? " AND " : " OR ", spec.Conditions.Select(c =>
                $"{c.Column} {OpText(c.Op)}" + (NeedsValue(c.Op) ? $" {c.Value}" + (c.Op == FilterOp.Between ? $" and {c.Value2}" : string.Empty) : string.Empty)));

        public static FilterResult Apply(SourceTable t, FilterSpec spec, CancellationToken ct = default)
        {
            if (t == null || t.RowCount == 0) throw new UserFacingException("The sheet has no data rows.");
            var conds = (spec.Conditions ?? new List<FilterCondition>()).Where(c => c != null && !string.IsNullOrWhiteSpace(c.Column)).ToList();
            if (conds.Count == 0) throw new UserFacingException("Add at least one condition.");
            spec.Conditions = conds;
            var tests = conds.Select(c => Prepare(t, c)).ToList();
            var result = new FilterResult { Spec = spec, Source = t, PerCondition = new int[tests.Count], Description = Describe(spec) };
            var hits = new bool[tests.Count];
            for (int r = 0; r < t.RowCount; r++)
            {
                if (r % 20_000 == 0) ct.ThrowIfCancellationRequested();
                if (spec.ExcludedSheetRows != null && spec.ExcludedSheetRows.Contains(t.SheetRow(r))) continue;
                if (IsEmptyRow(t, r)) continue;
                result.RowsChecked++;
                for (int i = 0; i < tests.Count; i++)
                {
                    hits[i] = Matches(tests[i], t.Rows[r, tests[i].Col]);
                    if (hits[i]) result.PerCondition[i]++;
                }
                if (spec.MatchAll ? hits.All(h => h) : hits.Any(h => h)) result.Rows.Add(r);
            }
            for (int i = 0; i < tests.Count; i++)
                if (result.PerCondition[i] == 0) result.Warnings.Add($"No row meets \"{conds[i].Column} {OpText(conds[i].Op)} {conds[i].Value}\"" + (tests[i].DateColumn ? " (dates are compared by day, e.g. 01-04-2026)." : "."));
            return result;
        }

        private static Test Prepare(SourceTable t, FilterCondition c)
        {
            int col = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), c.Column.Trim(), StringComparison.OrdinalIgnoreCase));
            if (col < 0) throw new UserFacingException($"The column \"{c.Column}\" was not found in {t.Name}.");
            if (NeedsValue(c.Op) && string.IsNullOrWhiteSpace(c.Value)) throw new UserFacingException($"Enter a value for \"{c.Column} {OpText(c.Op)}\".");
            if (c.Op == FilterOp.Between && string.IsNullOrWhiteSpace(c.Value2)) throw new UserFacingException($"Enter both values for \"{c.Column} between\".");
            var test = new Test { Col = col, C = c, DateColumn = Reconciler.IsDateColumn(t, t.Headers[col]) };
            double? Parse(string v) => test.DateColumn ? Reconciler.DateSerial(v) ?? Reconciler.NumberValue(v) : Reconciler.NumberValue(v);
            test.Text = Norm(c.Value); test.Text2 = Norm(c.Value2);
            test.Num = string.IsNullOrWhiteSpace(c.Value) ? null : Parse(c.Value.Trim());
            test.Num2 = string.IsNullOrWhiteSpace(c.Value2) ? null : Parse(c.Value2.Trim());
            if (c.Op == FilterOp.OneOf || c.Op == FilterOp.NotOneOf)
            {
                var items = SplitList(c.Value);
                test.List = new HashSet<string>(items.Select(Norm), StringComparer.Ordinal);
                test.ListNums = items.Select(Parse).Where(x => x.HasValue).Select(x => x.Value).ToList();
            }
            bool ordered = c.Op == FilterOp.Greater || c.Op == FilterOp.GreaterOrEqual || c.Op == FilterOp.Less || c.Op == FilterOp.LessOrEqual || c.Op == FilterOp.Between;
            if (ordered && test.DateColumn && !test.Num.HasValue)
                throw new UserFacingException($"\"{c.Value}\" is not a date for {c.Column}. Enter it like 01-04-2026.");
            return test;
        }

        private static bool Blank(object v) => v == null || v is string s && s.Trim().Length == 0;

        private static bool IsEmptyRow(SourceTable t, int r)
        {
            for (int c = 0; c < t.Headers.Length; c++) if (!Blank(t.Rows[r, c])) return false;
            return true;
        }

        /// <summary>The cell as a number (dates as whole-day serials in a date column); null for text.</summary>
        private static double? CellNumber(Test x, object v) => x.DateColumn ? Reconciler.DateSerial(v) : Reconciler.NumberValue(v);

        private static string CellText(Test x, object v)
        {
            if (v is double d && x.DateColumn) return DateTime.FromOADate(d).ToString("dd-MM-yyyy", CultureInfo.InvariantCulture);
            return Norm(TextExtractor.CellText(v));
        }

        private static bool Same(Test x, object v, string text, double? num)
        {
            var n = CellNumber(x, v);
            if (n.HasValue && num.HasValue) return Math.Abs(n.Value - num.Value) < 1e-9;
            return CellText(x, v) == text;
        }

        private static int? Compare(Test x, object v, string text, double? num)
        {
            if (Blank(v)) return null;
            var n = CellNumber(x, v);
            if (num.HasValue) return n.HasValue ? n.Value.CompareTo(num.Value) : (int?)null;   // a number/date bound never compares with text
            return string.CompareOrdinal(CellText(x, v), text);
        }

        private static bool Matches(Test x, object v)
        {
            var c = x.C;
            switch (c.Op)
            {
                case FilterOp.IsBlank: return Blank(v);
                case FilterOp.NotBlank: return !Blank(v);
                case FilterOp.Equals: return !Blank(v) && Same(x, v, x.Text, x.Num);
                case FilterOp.NotEquals: return Blank(v) || !Same(x, v, x.Text, x.Num);
                case FilterOp.Contains: return !Blank(v) && CellText(x, v).Contains(x.Text);
                case FilterOp.NotContains: return Blank(v) || !CellText(x, v).Contains(x.Text);
                case FilterOp.StartsWith: return !Blank(v) && CellText(x, v).StartsWith(x.Text, StringComparison.Ordinal);
                case FilterOp.EndsWith: return !Blank(v) && CellText(x, v).EndsWith(x.Text, StringComparison.Ordinal);
                case FilterOp.OneOf:
                case FilterOp.NotOneOf:
                {
                    bool inList = !Blank(v) && (x.List.Contains(CellText(x, v)) || CellNumber(x, v) is double n && x.ListNums.Any(m => Math.Abs(m - n) < 1e-9));
                    return c.Op == FilterOp.OneOf ? inList : !inList;
                }
                case FilterOp.Greater: return Compare(x, v, x.Text, x.Num) > 0;
                case FilterOp.GreaterOrEqual: return Compare(x, v, x.Text, x.Num) >= 0;
                case FilterOp.Less: return Compare(x, v, x.Text, x.Num) < 0;
                case FilterOp.LessOrEqual: return Compare(x, v, x.Text, x.Num) <= 0;
                case FilterOp.Between:
                {
                    var lo = Compare(x, v, x.Text, x.Num);
                    var hi = Compare(x, v, x.Text2, x.Num2);
                    return lo.HasValue && hi.HasValue && lo >= 0 && hi <= 0;
                }
                default: return false;
            }
        }

        // ---- Saved filters ----------------------------------------------------------------------------------

        /// <summary>One line per saved filter: name, AND/OR and the conditions (tab and control-character separated).</summary>
        public static string Serialize(string name, FilterSpec spec) =>
            string.Join("\t", new[] { Clean(name), spec.MatchAll ? "all" : "any" }.Concat(spec.Conditions.Select(c => string.Join("\u001F", Clean(c.Column), c.Op.ToString(), Clean(c.Value), Clean(c.Value2)))));

        public static (string Name, FilterSpec Spec) Deserialize(string line)
        {
            var p = (line ?? string.Empty).Split('\t');
            if (p.Length < 2 || string.IsNullOrWhiteSpace(p[0])) return (null, null);
            var spec = new FilterSpec { MatchAll = p[1] != "any" };
            foreach (var c in p.Skip(2))
            {
                var f = c.Split('\u001F');
                if (f.Length < 2 || !Enum.TryParse(f[1], out FilterOp op)) continue;
                spec.Conditions.Add(new FilterCondition { Column = f[0], Op = op, Value = f.Length > 2 && f[2].Length > 0 ? f[2] : null, Value2 = f.Length > 3 && f[3].Length > 0 ? f[3] : null });
            }
            return (p[0], spec);
        }

        private static string Clean(string s) => (s ?? string.Empty).Replace("\t", " ").Replace("\n", " ").Replace("\r", " ").Replace("\u001F", " ");
    }
}
