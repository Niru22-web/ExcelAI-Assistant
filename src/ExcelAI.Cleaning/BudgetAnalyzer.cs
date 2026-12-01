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
    /// Budget vs actual: actual amounts (transactions or totals) are summed per group (account head, department,
    /// center...) and compared with the budget for the chosen period. The budget may be one amount per group, one
    /// column per month, or one row per group and month. Gives variance, variance %, utilisation and a status
    /// (over / under budget, on track, no budget...), also month by month when both sides have months.
    /// </summary>
    public static class BudgetAnalyzer
    {
        private static readonly string[] MonthNames = { "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC" };
        private static readonly Regex Noise = new Regex(@"\b(budget|budgeted|bgt|plan|planned|target|forecast|amount|amt|value|rs\.?|inr)\b|\(₹\)|₹|\(rs\.?\)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex MonthWord = new Regex(@"^(JAN(?:UARY)?|FEB(?:RUARY)?|MAR(?:CH)?|APR(?:IL)?|MAY|JUNE?|JULY?|AUG(?:UST)?|SEPT?(?:EMBER)?|OCT(?:OBER)?|NOV(?:EMBER)?|DEC(?:EMBER)?)\.?(?:[\s\-/'’,]*(\d{4}|\d{2}))?$", RegexOptions.Compiled);
        private static readonly Regex YearMonth = new Regex(@"^(\d{4})[\-/.](\d{1,2})$", RegexOptions.Compiled);
        private static readonly Regex MonthYear = new Regex(@"^(\d{1,2})[\-/.](\d{4})$", RegexOptions.Compiled);

        // ---- Months ------------------------------------------------------------------------------------------

        /// <summary>
        /// A month from a column header or cell: yyyymm, or 1..12 when the year is not given ("Apr", "April budget").
        /// Understands "Apr-26", "April 2026", "Apr'26", "2026-04", "04/2026" and Excel date serials. -1 when not a month.
        /// </summary>
        public static int ParseMonth(object value)
        {
            if (value is double d) return d >= 18000 && d < 2958466 ? Key(DateTime.FromOADate(d)) : -1;
            var s = TextExtractor.CellText(value);
            if (string.IsNullOrWhiteSpace(s)) return -1;
            var t = Regex.Replace(Noise.Replace(s, " "), @"\s+", " ").Trim().ToUpperInvariant();
            if (t.Length == 0) return -1;
            if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)) return serial >= 18000 && serial < 2958466 ? Key(DateTime.FromOADate(serial)) : -1;
            var m = MonthWord.Match(t);
            if (m.Success)
            {
                int month = Array.IndexOf(MonthNames, m.Groups[1].Value.Substring(0, 3)) + 1;
                if (!m.Groups[2].Success) return month;
                int y = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                if (y < 100) y += 2000;
                return y * 100 + month;
            }
            m = YearMonth.Match(t);
            if (m.Success) return Valid(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture));
            m = MonthYear.Match(t);
            if (m.Success) return Valid(int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture), int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture));
            var date = Reconciler.DateSerial(s);
            return date.HasValue ? Key(DateTime.FromOADate(date.Value)) : -1;
        }

        private static int Valid(int y, int m) => y >= 1950 && y <= 2099 && m >= 1 && m <= 12 ? y * 100 + m : -1;
        private static int Key(DateTime d) => d.Year * 100 + d.Month;

        public static string MonthLabel(int key) => key <= 0 ? "-" : key <= 12
            ? CultureInfo.InvariantCulture.DateTimeFormat.GetAbbreviatedMonthName(key)
            : new DateTime(key / 100, key % 100, 1).ToString("MMM-yy", CultureInfo.InvariantCulture);

        private static IEnumerable<int> Range(int from, int to)
        {
            for (int k = from; k <= to; k = k % 100 == 12 ? (k / 100 + 1) * 100 + 1 : k + 1) yield return k;
        }

        /// <summary>The month-like headers of a table, in sheet order.</summary>
        public static List<string> MonthHeaders(SourceTable t) => t.Headers.Where(h => !string.IsNullOrWhiteSpace(h) && ParseMonth(h) > 0).ToList();

        // ---- Analysis ------------------------------------------------------------------------------------------

        public static BudgetResult Analyze(SourceTable actual, SourceTable budget, BudgetSpec spec, CancellationToken ct = default)
        {
            if (actual == null || budget == null) throw new UserFacingException("Choose the actual sheet and the budget sheet.");
            if (spec.Groups == null || spec.Groups.Count == 0 || spec.Groups.Any(g => string.IsNullOrWhiteSpace(g.A) || string.IsNullOrWhiteSpace(g.B)))
                throw new UserFacingException("Choose the column to compare by (e.g. Account head) in both sheets.");
            var result = new BudgetResult { Spec = spec };
            int[] ga = spec.Groups.Select(g => Col(actual, g.A, spec.ActualName, true)).ToArray();
            int[] gb = spec.Groups.Select(g => Col(budget, g.B, spec.BudgetName, true)).ToArray();
            int amtA = Col(actual, spec.ActualAmount, spec.ActualName, true, "actual amount");
            int dateA = Col(actual, spec.ActualDate, spec.ActualName, false);
            bool dated = dateA >= 0;
            if ((spec.FromMonth > 0) != (spec.ToMonth > 0) || spec.FromMonth > spec.ToMonth && spec.ToMonth > 0)
                throw new UserFacingException("Choose both the first and the last month of the period (the first one not after the last).");
            bool period = spec.FromMonth > 0;

            // Budget columns per layout.
            var monthCols = new List<(int Col, int Month)>();
            int amtB = -1, monthB = -1;
            switch (spec.Layout)
            {
                case BudgetLayout.SingleColumn:
                    amtB = Col(budget, spec.BudgetAmount, spec.BudgetName, true, "budget amount");
                    break;
                case BudgetLayout.MonthRows:
                    amtB = Col(budget, spec.BudgetAmount, spec.BudgetName, true, "budget amount");
                    monthB = Col(budget, spec.BudgetMonth, spec.BudgetName, true, "budget month");
                    break;
                default:
                    var names = spec.MonthColumns != null && spec.MonthColumns.Count > 0 ? spec.MonthColumns : MonthHeaders(budget);
                    foreach (var n in names)
                    {
                        int c = Col(budget, n, spec.BudgetName, true);
                        int k = ParseMonth(budget.Headers[c]);
                        if (k <= 0) throw new UserFacingException($"The column \"{n}\" of {spec.BudgetName} is not a month.");
                        monthCols.Add((c, k));
                    }
                    if (monthCols.Count == 0) throw new UserFacingException($"{spec.BudgetName} has no month columns (Apr, May... or Apr-26...). Choose another budget layout.");
                    break;
            }

            var lines = new Dictionary<string, BudgetLine>(StringComparer.Ordinal);
            var order = new List<string>();
            BudgetLine Line(SourceTable t, int r, int[] cols)
            {
                var parts = cols.Select(c => ColumnSplitter.KeyOf(t.Rows[r, c], false)).ToList();
                if (parts.All(p => p.Key.Length == 0)) return null;
                string key = string.Join("\u0001", parts.Select(p => p.Key));
                if (!lines.TryGetValue(key, out var line))
                {
                    line = new BudgetLine { Keys = parts.Select(p => p.Value.Length == 0 ? ColumnSplitter.BlankLabel : p.Value).ToArray() };
                    lines[key] = line;
                    order.Add(key);
                }
                return line;
            }
            void Add(Dictionary<int, double> d, int k, double v) => d[k] = (d.TryGetValue(k, out var x) ? x : 0) + v;

            // Actual.
            int undated = 0, outside = 0, textAmounts = 0, noGroupA = 0;
            for (int r = 0; r < actual.RowCount; r++)
            {
                if (r % 50_000 == 0) ct.ThrowIfCancellationRequested();
                var v = actual.Rows[r, amtA];
                var amount = Reconciler.NumberValue(v);
                if (!amount.HasValue || amount.Value == 0) continue;
                if (v is string) textAmounts++;
                int month = -1;
                if (dated)
                {
                    var serial = Reconciler.DateSerial(actual.Rows[r, dateA]);
                    if (serial.HasValue) month = Key(DateTime.FromOADate(serial.Value));
                    else undated++;
                    if (period && (month < 0 || month < spec.FromMonth || month > spec.ToMonth)) { if (month >= 0) outside++; continue; }
                }
                var line = Line(actual, r, ga);
                if (line == null) { noGroupA++; continue; }
                Add(line.ActualByMonth, month, amount.Value);
            }

            // Budget.
            int noGroupB = 0;
            for (int r = 0; r < budget.RowCount; r++)
            {
                switch (spec.Layout)
                {
                    case BudgetLayout.SingleColumn:
                    {
                        var amount = Reconciler.NumberValue(budget.Rows[r, amtB]);
                        if (!amount.HasValue || amount.Value == 0) continue;
                        var line = Line(budget, r, gb);
                        if (line == null) { noGroupB++; continue; }
                        Add(line.BudgetByMonth, -1, amount.Value);
                        break;
                    }
                    case BudgetLayout.MonthRows:
                    {
                        var amount = Reconciler.NumberValue(budget.Rows[r, amtB]);
                        int k = ParseMonth(budget.Rows[r, monthB]);
                        if (!amount.HasValue || amount.Value == 0 || k <= 0) continue;
                        var line = Line(budget, r, gb);
                        if (line == null) { noGroupB++; continue; }
                        Add(line.BudgetByMonth, k, amount.Value);
                        break;
                    }
                    default:
                    {
                        BudgetLine line = null;
                        foreach (var (c, k) in monthCols)
                        {
                            var amount = Reconciler.NumberValue(budget.Rows[r, c]);
                            if (!amount.HasValue || amount.Value == 0) continue;
                            line = line ?? Line(budget, r, gb);
                            if (line == null) { noGroupB++; break; }
                            Add(line.BudgetByMonth, k, amount.Value);
                        }
                        break;
                    }
                }
            }

            // The months of the period: chosen, or from the data (budget month-only columns follow the actual months).
            bool budgetMonths = spec.Layout != BudgetLayout.SingleColumn;
            bool monthOnly = lines.Values.SelectMany(l => l.BudgetByMonth.Keys).Any(k => k > 0 && k <= 12);
            List<int> months;
            if (period) months = Range(spec.FromMonth, spec.ToMonth).ToList();
            else
            {
                var full = lines.Values.SelectMany(l => l.ActualByMonth.Keys.Concat(l.BudgetByMonth.Keys)).Where(k => k > 12).Distinct().OrderBy(k => k).ToList();
                months = full.Count > 0 ? Range(full.First(), full.Last()).ToList() : new List<int>();
            }
            if (monthOnly && months.Count > 12) result.Warnings.Add($"The budget months have no year, and the period has {months.Count} months: each month's budget is counted once for every year in it.");
            if (monthOnly && months.Count == 0) result.Warnings.Add("The budget months have no year and the actual sheet has no dates: the whole year's budget is compared with all the actual amounts.");

            double BudgetIn(BudgetLine l, int ym) => (l.BudgetByMonth.TryGetValue(ym, out var full) ? full : 0) + (ym > 12 && l.BudgetByMonth.TryGetValue(ym % 100, out var m) ? m : 0);
            foreach (var key in order)
            {
                var l = lines[key];
                if (!budgetMonths) l.Budget = l.BudgetByMonth.Values.Sum();
                else if (months.Count == 0) l.Budget = l.BudgetByMonth.Values.Sum();
                else l.Budget = months.Sum(ym => BudgetIn(l, ym));
                l.Actual = l.ActualByMonth.Values.Sum();
                Classify(l, spec);
                result.Lines.Add(l);
            }
            result.Lines.RemoveAll(l => l.Budget == 0 && l.Actual == 0);
            result.Lines.Sort((x, y) =>
            {
                int c = y.Unfavourable.CompareTo(x.Unfavourable);
                return c != 0 ? c : Math.Abs(y.Variance).CompareTo(Math.Abs(x.Variance));
            });
            result.TotalBudget = result.Lines.Sum(l => l.Budget);
            result.TotalActual = result.Lines.Sum(l => l.Actual);

            if (dated && budgetMonths && months.Count > 0)
                foreach (var ym in months)
                    result.Months.Add(new BudgetMonthLine { Month = ym, Label = MonthLabel(ym), Budget = result.Lines.Sum(l => BudgetIn(l, ym)), Actual = result.Lines.Sum(l => l.ActualByMonth.TryGetValue(ym, out var a) ? a : 0) });

            result.PeriodText = period ? $"{MonthLabel(spec.FromMonth)} to {MonthLabel(spec.ToMonth)}" : months.Count > 0 ? $"{MonthLabel(months.First())} to {MonthLabel(months.Last())} (all data)" : "all data";
            if (outside > 0) result.Warnings.Add($"{outside:N0} actual row(s) are outside the period and were left out.");
            if (undated > 0) result.Warnings.Add(period ? $"{undated:N0} actual row(s) have no valid date and were left out of the period." : $"{undated:N0} actual row(s) have no valid date; they count in the totals but not month by month.");
            if (textAmounts > 0) result.Warnings.Add($"{textAmounts:N0} actual amount(s) are numbers stored as text; they were counted.");
            if (noGroupA + noGroupB > 0) result.Warnings.Add($"{noGroupA + noGroupB:N0} row(s) have an amount but no {string.Join(" / ", spec.Groups.Select(g => g.A))}; they were left out.");
            int noBudget = result.Lines.Count(l => l.Budget == 0), noActual = result.Lines.Count(l => l.Actual == 0);
            if (noBudget > 0) result.Warnings.Add($"{noBudget:N0} line(s) have actual amounts but no budget{(spec.Groups.Count > 0 ? " - check that the names are written the same way in both sheets" : string.Empty)}.");
            return result;
        }

        private static void Classify(BudgetLine l, BudgetSpec spec)
        {
            double t = Math.Max(0, spec.ThresholdPercent) / 100.0;
            bool expense = spec.Nature == BudgetNature.Expense;
            if (l.Budget == 0) { l.Status = expense ? "No budget" : "Not in target"; l.Unfavourable = expense; return; }
            if (l.Actual == 0) { l.Status = expense ? "Not spent" : "No income yet"; l.Unfavourable = !expense; return; }
            double pct = l.VariancePercent.Value;
            if (expense)
            {
                if (pct > t) { l.Status = "Over budget"; l.Unfavourable = true; }
                else if (pct < -t) l.Status = "Under budget";
                else l.Status = "On track";
            }
            else
            {
                if (pct < -t) { l.Status = "Below target"; l.Unfavourable = true; }
                else if (pct > t) l.Status = "Above target";
                else l.Status = "On track";
            }
        }

        private static int Col(SourceTable t, string name, string sheet, bool required, string what = null)
        {
            if (string.IsNullOrWhiteSpace(name)) { if (required) throw new UserFacingException($"Choose the {what ?? "column"} of {sheet}."); return -1; }
            int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {sheet}.");
            return c;
        }

        // ---- Suggestions -------------------------------------------------------------------------------------

        private static bool Numeric(SourceTable t, string h)
        {
            int c = Array.IndexOf(t.Headers, h), seen = 0, num = 0;
            for (int r = 0; r < t.RowCount && seen < 300; r++)
            {
                var v = t.Rows[r, c];
                if (v == null || v is string s && s.Trim().Length == 0) continue;
                seen++;
                if (Reconciler.NumberValue(v).HasValue) num++;
            }
            return seen > 0 && num * 10 >= seen * 7;
        }

        private static string Pick(SourceTable t, Func<string, bool> ok, params string[] patterns)
        {
            foreach (var p in patterns)
            {
                var rx = new Regex(p, RegexOptions.IgnoreCase);
                var h = t.Headers.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x) && rx.IsMatch(x) && ok(x));
                if (h != null) return h;
            }
            return null;
        }

        /// <summary>Group column pair, actual amount and date, budget layout and its columns.</summary>
        public static BudgetSpec Suggest(SourceTable actual, SourceTable budget)
        {
            var spec = new BudgetSpec { ActualName = actual.Name, BudgetName = budget.Name };
            var monthHeaders = new HashSet<string>(MonthHeaders(budget), StringComparer.OrdinalIgnoreCase);
            bool TextA(string h) => !Numeric(actual, h) && !Reconciler.IsDateColumn(actual, h);
            var pairs = Reconciler.SuggestPairs(actual.Headers, budget.Headers).Where(p => p.B != null && !monthHeaders.Contains(p.B) && TextA(p.A)).ToList();
            var rx = new Regex(@"account|head|ledger|\bgl\b|category|expense|department|dept|cost\s*cent|center|centre|branch|project|item|particular", RegexOptions.IgnoreCase);
            var group = pairs.FirstOrDefault(p => rx.IsMatch(p.A)) ?? pairs.FirstOrDefault();
            if (group == null)
            {
                // Different names: the first text column of each sheet that looks like a head.
                var a = Pick(actual, TextA, rx.ToString());
                var b = Pick(budget, h => !monthHeaders.Contains(h) && !Numeric(budget, h), rx.ToString());
                if (a != null && b != null) group = new ColumnPair(a, b);
            }
            if (group != null) spec.Groups.Add(group);
            spec.ActualDate = Pick(actual, h => Reconciler.IsDateColumn(actual, h), @"date|month|period|\bdt\b") ?? actual.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h) && Reconciler.IsDateColumn(actual, h));
            spec.ActualAmount = Pick(actual, h => Numeric(actual, h), @"actual|amount|amt|expense|spend|value|debit|total|net", @"revenue|income|sales|receipt|collection")
                                ?? actual.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h) && Numeric(actual, h) && !Reconciler.IsDateColumn(actual, h));
            if (monthHeaders.Count >= 2)
            {
                spec.Layout = BudgetLayout.MonthColumns;
                spec.MonthColumns = budget.Headers.Where(monthHeaders.Contains).ToList();
            }
            else
            {
                spec.BudgetAmount = Pick(budget, h => Numeric(budget, h), @"budget|plan|target|forecast", @"amount|amt|value|total");
                spec.BudgetMonth = Pick(budget, h => !Numeric(budget, h) || Reconciler.IsDateColumn(budget, h), @"month|period|\bdate\b");
                spec.Layout = spec.BudgetMonth != null ? BudgetLayout.MonthRows : BudgetLayout.SingleColumn;
            }
            if (Regex.IsMatch((spec.ActualAmount ?? string.Empty) + " " + actual.Name, @"revenue|income|sales|receipt|collection", RegexOptions.IgnoreCase)) spec.Nature = BudgetNature.Income;
            return spec;
        }

        /// <summary>Months offered for the period: from the actual dates and the budget month columns or rows.</summary>
        public static List<int> AvailableMonths(SourceTable actual, string dateColumn, SourceTable budget, BudgetSpec layout)
        {
            var set = new HashSet<int>();
            int c = string.IsNullOrWhiteSpace(dateColumn) ? -1 : Array.FindIndex(actual.Headers, h => string.Equals(h, dateColumn, StringComparison.OrdinalIgnoreCase));
            if (c >= 0)
                for (int r = 0; r < actual.RowCount; r++)
                {
                    var s = Reconciler.DateSerial(actual.Rows[r, c]);
                    if (s.HasValue) set.Add(Key(DateTime.FromOADate(s.Value)));
                }
            if (layout.Layout == BudgetLayout.MonthColumns)
                foreach (var h in layout.MonthColumns.Count > 0 ? layout.MonthColumns : MonthHeaders(budget)) { int k = ParseMonth(h); if (k > 12) set.Add(k); }
            if (layout.Layout == BudgetLayout.MonthRows)
            {
                int mc = Array.FindIndex(budget.Headers, h => string.Equals(h, layout.BudgetMonth, StringComparison.OrdinalIgnoreCase));
                if (mc >= 0) for (int r = 0; r < budget.RowCount; r++) { int k = ParseMonth(budget.Rows[r, mc]); if (k > 12) set.Add(k); }
            }
            if (set.Count == 0) return new List<int>();
            return Range(set.Min(), set.Max()).ToList();
        }
    }
}
