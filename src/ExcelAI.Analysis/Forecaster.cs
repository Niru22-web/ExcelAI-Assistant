using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using ExcelAI.Core.Models;

namespace ExcelAI.Analysis
{
    /// <summary>
    /// Offline time-series forecasting. The history is added up (or averaged) per day, week, month, quarter or year;
    /// then moving average, linear trend, exponential smoothing, Holt's trend and Holt-Winters seasonal are each
    /// tested by hiding the last part of the history, forecasting it and measuring the error. The most accurate
    /// method is refitted on the whole history and forecasts the requested periods with a low-high range.
    /// Everything is deterministic: the same data always gives the same forecast.
    /// </summary>
    public static class Forecaster
    {
        public const int MinPeriods = 4;

        /// <summary>Forecast from a sheet read as a table.</summary>
        public static ForecastResult Run(SourceTable t, ForecastSpec spec, CancellationToken ct = default)
        {
            if (t == null) throw new ArgumentNullException(nameof(t));
            int Col(string name, bool required)
            {
                if (string.IsNullOrWhiteSpace(name)) { if (required) throw new ArgumentException("Choose the column."); return -1; }
                int i = Array.FindIndex(t.Headers, h => string.Equals((h ?? string.Empty).Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
                if (i < 0) throw new ArgumentException($"{t.Name} has no column \"{name}\".");
                return i;
            }
            int dc = Col(spec.DateColumn, true), vc = Col(spec.ValueColumn, true), gc = Col(spec.GroupColumn, false);
            int n = t.RowCount;
            var dates = new object[n]; var values = new object[n]; var groups = gc >= 0 ? new object[n] : null;
            for (int r = 0; r < n; r++) { dates[r] = t.Rows[r, dc]; values[r] = t.Rows[r, vc]; if (groups != null) groups[r] = t.Rows[r, gc]; }
            if (spec.SourceName == null) spec.SourceName = t.Name;
            return Run(dates, values, groups, spec, ct);
        }

        /// <summary>Forecast from parallel columns of cell values (Value2: numbers, OLE dates, text).</summary>
        public static ForecastResult Run(IReadOnlyList<object> dates, IReadOnlyList<object> values, IReadOnlyList<object> groups, ForecastSpec spec, CancellationToken ct = default)
        {
            if (spec == null) throw new ArgumentNullException(nameof(spec));
            if (spec.Horizon < 1 || spec.Horizon > 120) throw new ArgumentException("Forecast between 1 and 120 periods ahead.");
            var result = new ForecastResult { Spec = spec };
            var points = new List<(DateTime d, double v, string g)>();
            for (int r = 0; r < dates.Count; r++)
            {
                var d = ToDate(dates[r]);
                var v = ToNumber(values[r]);
                if (d == null || v == null) { if (d != null || v != null) result.RowsSkipped++; continue; }
                string g = groups == null ? null : Text(groups[r]);
                points.Add((d.Value, v.Value, g));
            }
            result.RowsUsed = points.Count;
            if (points.Count == 0) throw new ArgumentException($"No row has both a date in {spec.DateColumn} and a number in {spec.ValueColumn}.");
            if (result.RowsSkipped > 0) result.Warnings.Add($"{result.RowsSkipped:N0} row(s) without a readable date or number were left out.");

            var period = spec.Period == ForecastPeriod.Auto ? ChoosePeriod(points.Select(p => p.d).ToList()) : spec.Period;
            result.Period = period;
            var first = Start(points.Min(p => p.d), period);
            var last = Start(points.Max(p => p.d), period);

            // A last period that has only started (data up to the 7th of the month while earlier months run to the end).
            if (period != ForecastPeriod.Day && IsPartial(points.Select(p => p.d).ToList(), period, last))
            {
                var maxDate = points.Max(p => p.d);
                if (spec.SkipPartialLast && last > first)
                {
                    result.Warnings.Add($"{ForecastResult.Label(last, period)} has data only up to {maxDate:dd-MMM-yyyy}, so it was left out as incomplete; the forecast starts there.");
                    points = points.Where(p => Start(p.d, period) < last).ToList();
                    last = Previous(last, period);
                }
                else result.Warnings.Add($"{ForecastResult.Label(last, period)} has data only up to {maxDate:dd-MMM-yyyy} and looks incomplete; it lowers the forecast unless it is left out.");
            }
            var buckets = new List<DateTime>();
            for (var d = first; d <= last; d = Next(d, period)) buckets.Add(d);
            if (buckets.Count > 5000) throw new ArgumentException($"The dates span {buckets.Count:N0} {ForecastResult.Plural(period, 2)}; choose a longer period (month, quarter or year).");

            ct.ThrowIfCancellationRequested();
            var total = Series(groups == null && spec.ValueColumn != null ? spec.ValueColumn : "Total", points, buckets, period, spec, true);
            result.Series.Add(total);
            if (groups != null)
            {
                var named = points.GroupBy(p => p.g ?? "(blank)", StringComparer.OrdinalIgnoreCase)
                    .Select(g => new { Name = g.First().g ?? "(blank)", Points = g.ToList(), Size = g.Sum(x => Math.Abs(x.v)) })
                    .OrderByDescending(g => g.Size).ToList();
                foreach (var g in named.Take(spec.MaxGroups))
                {
                    ct.ThrowIfCancellationRequested();
                    var gp = g.Points;
                    var gFirst = Start(gp.Min(p => p.d), period);
                    var gBuckets = buckets.Where(b => b >= gFirst).ToList();   // a group starts when it first has data
                    result.Series.Add(Series(g.Name, gp, gBuckets, period, spec, false));
                }
                if (named.Count > spec.MaxGroups)
                    result.Warnings.Add($"{named.Count:N0} {spec.GroupColumn} values: the {spec.MaxGroups} largest are forecast one by one; the total includes all of them.");
                int failed = result.Series.Count(s => s.Error != null);
                if (failed > 0) result.Warnings.Add($"{failed} {spec.GroupColumn} value(s) have fewer than {MinPeriods} {ForecastResult.Plural(period, 2)} of history and were not forecast.");
            }
            if (total.Error != null) throw new ArgumentException(total.Error);
            return result;
        }

        // ---- One series ---------------------------------------------------------------------------------

        private static ForecastSeries Series(string name, List<(DateTime d, double v, string g)> points, List<DateTime> buckets, ForecastPeriod period, ForecastSpec spec, bool isTotal)
        {
            var s = new ForecastSeries { Name = name, IsTotal = isTotal };
            var byBucket = points.GroupBy(p => Start(p.d, period)).ToDictionary(g => g.Key, g => spec.Sum ? g.Sum(x => x.v) : g.Average(x => x.v));
            double? previous = null;
            int filled = 0;
            foreach (var b in buckets)
            {
                double v;
                if (byBucket.TryGetValue(b, out var x)) v = x;
                else if (spec.Sum) v = 0;
                else { v = previous ?? 0; filled++; }
                s.Periods.Add(b);
                s.Actual.Add(Math.Round(v, 10));
                previous = v;
            }
            int n = s.Actual.Count;
            if (n < MinPeriods)
            {
                s.Error = $"{name}: {n} {ForecastResult.Plural(period, n)} of history; at least {MinPeriods} are needed for a forecast. Choose a shorter period (e.g. week or day) or add more history.";
                return s;
            }
            var y = s.Actual.ToArray();
            int season = SeasonLength(period);

            // Hold back the last part of the history, forecast it with each method and keep the most accurate.
            int hold = Math.Max(1, Math.Min(Math.Max(spec.Horizon, 3), n / 4));
            if (n - hold < 3) hold = Math.Max(1, n - 3);
            var train = y.Take(n - hold).ToArray();
            var test = y.Skip(n - hold).ToArray();
            double testSum = test.Sum(Math.Abs);
            var candidates = spec.Model == ForecastModel.Auto
                ? new[] { ForecastModel.MovingAverage, ForecastModel.LinearTrend, ForecastModel.ExponentialSmoothing, ForecastModel.HoltTrend, ForecastModel.Seasonal }
                : new[] { spec.Model };
            foreach (var m in candidates)
            {
                var score = new ModelScore { Model = m, Name = Name(m, season) };
                string need = Needs(m, train.Length, season, period);
                if (need != null && spec.Model == ForecastModel.Auto) { score.Skipped = need; s.Scores.Add(score); continue; }
                if (need == null)
                {
                    var fit = Fit(m, train, season);
                    var f = fit.Forecast(hold);
                    double abs = 0;
                    for (int i = 0; i < hold; i++) abs += Math.Abs(test[i] - f[i]);
                    score.Mae = abs / hold;
                    score.Wape = testSum > 0 ? abs / testSum : (abs > 0 ? 1 : 0);
                }
                else { score.Mae = double.NaN; score.Wape = double.NaN; score.Skipped = null; }
                s.Scores.Add(score);
            }
            var tried = s.Scores.Where(x => x.Skipped == null && !double.IsNaN(x.Mae)).ToList();
            var best = tried.OrderBy(x => Math.Round(x.Mae, 9)).ThenBy(x => (int)x.Model).FirstOrDefault()
                       ?? s.Scores.FirstOrDefault(x => x.Skipped == null);
            if (best == null)
            {
                best = s.Scores.First(x => x.Model == ForecastModel.LinearTrend);
                best.Skipped = null;
            }
            best.Chosen = true;

            // Refit the chosen method on the whole history.
            string needAll = Needs(best.Model, n, season, period);
            var model = needAll == null ? best.Model : ForecastModel.LinearTrend;
            var final = Fit(model, y, season);
            s.Model = model;
            s.ModelName = Name(model, season);
            s.ModelDetail = final.Detail;
            s.Fitted.AddRange(final.Fitted);
            var forecast = final.Forecast(spec.Horizon);

            // Range: the larger of the in-sample one-step error and the hold-back error, widening with the horizon.
            var residuals = Enumerable.Range(0, n).Where(i => final.Fitted[i].HasValue).Select(i => y[i] - final.Fitted[i].Value).ToList();
            double rmse = residuals.Count > 1 ? Math.Sqrt(residuals.Sum(e => e * e) / (residuals.Count - 1)) : 0;
            double sigma = Math.Max(rmse, double.IsNaN(best.Mae) ? 0 : best.Mae * 1.25);
            double z = Z(spec.Confidence);
            bool nonNegative = y.All(v => v >= 0);
            var next = Next(s.Periods[n - 1], period);
            for (int k = 0; k < spec.Horizon; k++)
            {
                double f = forecast[k], w = z * sigma * Math.Sqrt(k + 1);
                double lo = f - w, hi = f + w;
                if (nonNegative) { f = Math.Max(0, f); lo = Math.Max(0, lo); hi = Math.Max(0, hi); }
                s.FuturePeriods.Add(next);
                s.Forecast.Add(Math.Round(f, 6));
                s.Low.Add(Math.Round(lo, 6));
                s.High.Add(Math.Round(hi, 6));
                next = Next(next, period);
            }
            return s;
        }

        private static string Needs(ForecastModel m, int n, int season, ForecastPeriod period)
        {
            switch (m)
            {
                case ForecastModel.MovingAverage: return n >= 4 ? null : "needs 4 periods";
                case ForecastModel.LinearTrend: return n >= 3 ? null : "needs 3 periods";
                case ForecastModel.ExponentialSmoothing: return n >= 3 ? null : "needs 3 periods";
                case ForecastModel.HoltTrend: return n >= 4 ? null : "needs 4 periods";
                case ForecastModel.Seasonal:
                    if (season <= 1) return "no seasons in yearly data";
                    return n >= 2 * season ? null : $"needs {2 * season} {ForecastResult.Plural(period, 2)} (2 full {SeasonName(period)}) to learn the pattern; {n} available to test it";
            }
            return "unknown method";
        }

        public static string Name(ForecastModel m, int season = 12) => m switch
        {
            ForecastModel.MovingAverage => "Moving average (last 3 periods)",
            ForecastModel.LinearTrend => "Linear trend",
            ForecastModel.ExponentialSmoothing => "Exponential smoothing",
            ForecastModel.HoltTrend => "Trend smoothing (Holt)",
            ForecastModel.Seasonal => "Seasonal (Holt-Winters)",
            _ => "Auto (most accurate)"
        };

        private static int SeasonLength(ForecastPeriod p) => p switch
        {
            ForecastPeriod.Month => 12, ForecastPeriod.Quarter => 4, ForecastPeriod.Week => 52, ForecastPeriod.Day => 7, _ => 1
        };

        private static string SeasonName(ForecastPeriod p) => p == ForecastPeriod.Day ? "weeks" : "years";

        private static double Z(double confidence) => confidence >= 0.95 ? 1.96 : confidence >= 0.9 ? 1.6449 : confidence >= 0.8 ? 1.2816 : 0.6745;

        // ---- Methods ----------------------------------------------------------------------------------

        private sealed class FitResult
        {
            public double?[] Fitted;
            public Func<int, double[]> Forecast;
            public string Detail;
        }

        private static FitResult Fit(ForecastModel m, double[] y, int season)
        {
            switch (m)
            {
                case ForecastModel.MovingAverage: return MovingAverage(y, 3);
                case ForecastModel.ExponentialSmoothing: return Ses(y);
                case ForecastModel.HoltTrend: return Holt(y);
                case ForecastModel.Seasonal: return HoltWinters(y, season);
                default: return Linear(y);
            }
        }

        private static FitResult MovingAverage(double[] y, int w)
        {
            int n = y.Length;
            w = Math.Min(w, n);
            var fitted = new double?[n];
            for (int t = w; t < n; t++) fitted[t] = y.Skip(t - w).Take(w).Average();
            double level = y.Skip(n - w).Average();
            return new FitResult { Fitted = fitted, Forecast = h => Enumerable.Repeat(level, h).ToArray(), Detail = $"average of the last {w} periods" };
        }

        private static FitResult Linear(double[] y)
        {
            int n = y.Length;
            double mx = (n - 1) / 2.0, my = y.Average(), sxy = 0, sxx = 0;
            for (int t = 0; t < n; t++) { sxy += (t - mx) * (y[t] - my); sxx += (t - mx) * (t - mx); }
            double b = sxx == 0 ? 0 : sxy / sxx, a = my - b * mx;
            var fitted = Enumerable.Range(0, n).Select(t => (double?)(a + b * t)).ToArray();
            return new FitResult
            {
                Fitted = fitted,
                Forecast = h => Enumerable.Range(0, h).Select(k => a + b * (n + k)).ToArray(),
                Detail = $"{(b >= 0 ? "rising" : "falling")} by {Math.Abs(b).ToString("N2", CultureInfo.InvariantCulture)} per period"
            };
        }

        private static readonly double[] Grid = { 0.05, 0.1, 0.15, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9 };

        private static FitResult Ses(double[] y)
        {
            double bestA = 0.5, bestErr = double.MaxValue;
            foreach (var a in Grid)
            {
                double l = y[0], err = 0;
                for (int t = 1; t < y.Length; t++) { double e = y[t] - l; err += e * e; l += a * e; }
                if (err < bestErr - 1e-12) { bestErr = err; bestA = a; }
            }
            var fitted = new double?[y.Length];
            double level = y[0];
            for (int t = 1; t < y.Length; t++) { fitted[t] = level; level += bestA * (y[t] - level); }
            double final = level;
            return new FitResult { Fitted = fitted, Forecast = h => Enumerable.Repeat(final, h).ToArray(), Detail = $"recent periods weighted more (alpha {bestA.ToString("0.##", CultureInfo.InvariantCulture)})" };
        }

        private static FitResult Holt(double[] y)
        {
            const double phi = 0.98;   // a slightly damped trend: long forecasts flatten instead of running away
            double bestA = 0.5, bestB = 0.1, bestErr = double.MaxValue;
            foreach (var a in Grid)
                foreach (var b in Grid.Where(g => g <= 0.5))
                {
                    double l = y[0], tr = y[1] - y[0], err = 0;
                    for (int t = 1; t < y.Length; t++)
                    {
                        double f = l + phi * tr, e = y[t] - f;
                        err += e * e;
                        double nl = f + a * e;
                        tr = phi * tr + a * b * e;
                        l = nl;
                    }
                    if (err < bestErr - 1e-12) { bestErr = err; bestA = a; bestB = b; }
                }
            var fitted = new double?[y.Length];
            double level = y[0], trend = y[1] - y[0];
            for (int t = 1; t < y.Length; t++)
            {
                double f = level + phi * trend, e = y[t] - f;
                fitted[t] = f;
                level = f + bestA * e;
                trend = phi * trend + bestA * bestB * e;
            }
            double L = level, T = trend;
            return new FitResult
            {
                Fitted = fitted,
                Forecast = h =>
                {
                    var r = new double[h]; double damp = 0, p = 1;
                    for (int k = 0; k < h; k++) { p *= phi; damp += p; r[k] = L + damp * T; }
                    return r;
                },
                Detail = $"level and trend smoothed (trend {T.ToString("N2", CultureInfo.InvariantCulture)} per period)"
            };
        }

        private static FitResult HoltWinters(double[] y, int m)
        {
            int n = y.Length;
            double[] ga = { 0.1, 0.2, 0.3, 0.5, 0.7 }, gb = { 0.01, 0.05, 0.1, 0.2 }, gg = { 0.05, 0.1, 0.2, 0.4 };
            double bestErr = double.MaxValue, A = 0.3, B = 0.05, G = 0.1;
            foreach (var a in ga) foreach (var b in gb) foreach (var g in gg)
            {
                double err = Run(y, m, a, b, g, null, out _, out _, out _);
                if (err < bestErr - 1e-12) { bestErr = err; A = a; B = b; G = g; }
            }
            var fitted = new double?[n];
            Run(y, m, A, B, G, fitted, out double L, out double T, out double[] S);
            return new FitResult
            {
                Fitted = fitted,
                Forecast = h => Enumerable.Range(1, h).Select(k => L + k * T + S[(n + k - 1) % m]).ToArray(),
                Detail = $"trend plus a repeating {m}-period pattern"
            };
        }

        /// <summary>Additive Holt-Winters pass; returns the one-step squared error after the first season.</summary>
        private static double Run(double[] y, int m, double a, double b, double g, double?[] fitted, out double level, out double trend, out double[] seasonal)
        {
            int n = y.Length;
            double first = y.Take(m).Average(), second = y.Skip(m).Take(m).Average();
            level = first;
            trend = (second - first) / m;
            seasonal = new double[m];
            for (int i = 0; i < m; i++) seasonal[i] = y[i] - first;
            double err = 0;
            for (int t = m; t < n; t++)
            {
                int si = t % m;
                double f = level + trend + seasonal[si], e = y[t] - f;
                if (fitted != null) fitted[t] = f;
                err += e * e;
                double prevLevel = level;
                level = a * (y[t] - seasonal[si]) + (1 - a) * (level + trend);
                trend = b * (level - prevLevel) + (1 - b) * trend;
                seasonal[si] = g * (y[t] - level) + (1 - g) * seasonal[si];
            }
            return err;
        }

        // ---- Periods ----------------------------------------------------------------------------------

        /// <summary>The most useful bucket: month for most business data, else quarter / year / week / day, whichever is mostly filled.</summary>
        public static ForecastPeriod ChoosePeriod(IReadOnlyList<DateTime> dates)
        {
            if (dates.Count == 0) return ForecastPeriod.Month;
            var order = new[] { (ForecastPeriod.Month, 6), (ForecastPeriod.Quarter, 6), (ForecastPeriod.Year, 4), (ForecastPeriod.Week, 8), (ForecastPeriod.Day, 8) };
            DateTime min = dates.Min(), max = dates.Max();
            foreach (var (p, need) in order)
            {
                int total = 0;
                for (var d = Start(min, p); d <= max; d = Next(d, p)) { total++; if (total > 100000) break; }
                int used = dates.Select(d => Start(d, p)).Distinct().Count();
                if (total >= need && used >= need && (double)used / total >= 0.6) return p;
            }
            return ForecastPeriod.Month;
        }

        /// <summary>True when the last period has data only for its first part while earlier periods run (nearly) to their end.</summary>
        private static bool IsPartial(List<DateTime> dates, ForecastPeriod p, DateTime last)
        {
            double Coverage(DateTime start, DateTime maxInBucket) => ((maxInBucket.Date - start).TotalDays + 1) / (Next(start, p) - start).TotalDays;
            var byBucket = dates.GroupBy(d => Start(d, p)).ToDictionary(g => g.Key, g => g.Max());
            if (!byBucket.TryGetValue(last, out var lastMax)) return false;
            var earlier = byBucket.Where(kv => kv.Key < last).Select(kv => Coverage(kv.Key, kv.Value)).OrderBy(x => x).ToList();
            if (earlier.Count < 2) return false;
            double median = earlier[earlier.Count / 2];
            return median >= 0.75 && Coverage(last, lastMax) < 0.6;
        }

        public static DateTime Start(DateTime d, ForecastPeriod p) => PeriodMath.Start(d, p);
        public static DateTime Next(DateTime d, ForecastPeriod p) => PeriodMath.Next(d, p);
        private static DateTime Previous(DateTime d, ForecastPeriod p) => PeriodMath.Next(d, p, -1);

        // ---- Cell values ------------------------------------------------------------------------------

        private static readonly string[] DateFormats =
        {
            "dd-MM-yyyy", "d-M-yyyy", "dd/MM/yyyy", "d/M/yyyy", "dd.MM.yyyy", "yyyy-MM-dd", "yyyy/MM/dd", "d-MMM-yyyy", "dd-MMM-yyyy", "d MMM yyyy", "dd MMM yyyy",
            "d-MMM-yy", "dd-MMM-yy", "MMM d, yyyy", "MMMM d, yyyy", "MMM-yy", "MMM-yyyy", "MMM yyyy", "MMMM yyyy", "MMM yy", "yyyy-MM", "MM/yyyy", "MM-yyyy"
        };

        public static DateTime? ToDate(object v)
        {
            switch (v)
            {
                case null: return null;
                case DateTime d: return d;
                case double x when x >= 1 && x < 2958466: return DateTime.FromOADate(x);
                case string s:
                    s = s.Trim();
                    if (s.Length < 4) return null;
                    if (DateTime.TryParseExact(s, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var p)) return p;
                    if (int.TryParse(s, out int year) && year >= 1900 && year <= 2200) return new DateTime(year, 1, 1);
                    var fy = System.Text.RegularExpressions.Regex.Match(s, @"^(?:FY\s*)?(\d{4})\s*[-/]\s*(\d{2,4})$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                    if (fy.Success) return new DateTime(int.Parse(fy.Groups[1].Value, CultureInfo.InvariantCulture), 4, 1);   // FY 2025-26 starts in April
                    return null;
            }
            return null;
        }

        public static double? ToNumber(object v)
        {
            switch (v)
            {
                case double d when !double.IsNaN(d) && !double.IsInfinity(d): return d;
                case int i: return i;
                case decimal m: return (double)m;
                case string s:
                    s = s.Trim().Replace(",", string.Empty).Replace("₹", string.Empty).Replace("Rs.", string.Empty).Replace("Rs", string.Empty).Trim();
                    bool neg = s.StartsWith("(") && s.EndsWith(")");
                    if (neg) s = s.Trim('(', ')');
                    if (s.Length > 0 && double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double n)) return neg ? -n : n;
                    return null;
            }
            return null;
        }

        private static string Text(object v) => v switch
        {
            null => null,
            string s when s.Trim().Length == 0 => null,
            string s => s.Trim(),
            double d => d.ToString("G15", CultureInfo.InvariantCulture),
            _ => Convert.ToString(v, CultureInfo.InvariantCulture)
        };
    }
}
