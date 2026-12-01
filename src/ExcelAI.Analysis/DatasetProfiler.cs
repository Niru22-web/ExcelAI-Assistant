using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Analysis
{
    public sealed class ProfilerOptions
    {
        /// <summary>Distinct values tracked per column before counting stops growing (bounds memory).</summary>
        public int DistinctCap { get; set; } = 50000;
        /// <summary>Text columns with at most this many distinct values keep the full value list for natural-language matching.</summary>
        public int KnownValuesCap { get; set; } = 2000;
        /// <summary>IQR multiplier for outliers. 3.0 flags only extreme values.</summary>
        public double OutlierIqrFactor { get; set; } = 3.0;
        public int SampleRowsLimit { get; set; } = 25;
    }

    /// <summary>
    /// Single-pass-per-column profiler over a columnar snapshot. Pure CPU work, safe to run on a background thread.
    /// </summary>
    public sealed class DatasetProfiler
    {
        private readonly ProfilerOptions _options;

        public DatasetProfiler(ProfilerOptions options = null) => _options = options ?? new ProfilerOptions();

        public DatasetProfile Profile(DatasetSnapshot data, IProgress<OperationProgress> progress = null, CancellationToken ct = default)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            var sw = Stopwatch.StartNew();
            var profile = new DatasetProfile
            {
                Region = data.Region,
                RowCount = data.RowCount,
                ColumnCount = data.ColumnCount,
                Truncated = data.Truncated
            };

            for (int c = 0; c < data.ColumnCount; c++)
            {
                ct.ThrowIfCancellationRequested();
                progress?.Report(new OperationProgress($"Profiling column {c + 1} of {data.ColumnCount}: {data.Headers[c]}", 100.0 * c / (data.ColumnCount + 2)));
                profile.Columns.Add(ProfileColumn(data, c, ct));
            }

            progress?.Report(new OperationProgress("Checking rows for duplicates and blanks", 100.0 * data.ColumnCount / (data.ColumnCount + 2)));
            AnalyzeRows(data, profile, ct);

            foreach (var col in profile.Columns) RoleClassifier.Classify(col, profile.RowCount);
            FindIdentifierDuplicates(data, profile, ct);
            ComputeMonthlyTrend(data, profile, ct);

            progress?.Report(new OperationProgress("Generating insights", 98));
            profile.Insights.AddRange(InsightBuilder.Build(profile));
            sw.Stop();
            profile.Elapsed = sw.Elapsed;
            progress?.Report(new OperationProgress("Analysis complete", 100));
            return profile;
        }

        private ColumnProfile ProfileColumn(DatasetSnapshot data, int c, CancellationToken ct)
        {
            var values = data.Columns[c];
            int n = data.RowCount;
            string format = data.NumberFormats[c];
            bool dateFormat = NumberFormatInfo.IsDateFormat(format);
            var col = new ColumnProfile
            {
                Index = c,
                Name = data.Headers[c],
                ColumnLetter = ExcelAddress.ColumnLetter(data.Region.FirstColumn + c),
                NumberFormat = format
            };

            var counts = new Dictionary<object, int>();
            bool capped = false;
            var numbers = new List<double>(Math.Min(n, 1 << 20));
            var numberRows = new List<int>(Math.Min(n, 1 << 20));
            double kahanSum = 0, kahanC = 0;
            bool allIntegers = true;
            int negatives = 0, zeros = 0;
            DateTime? minDate = null, maxDate = null;
            var months = new HashSet<int>();
            var years = new HashSet<int>();

            for (int r = 0; r < n; r++)
            {
                if ((r & 0xFFF) == 0) ct.ThrowIfCancellationRequested();
                object v = values[r];
                switch (v)
                {
                    case null:
                        col.BlankCount++;
                        continue;
                    case string s:
                        if (s.Length == 0 || string.IsNullOrWhiteSpace(s)) { col.BlankCount++; continue; }
                        col.TextCount++;
                        if (s[0] == ' ' || s[s.Length - 1] == ' ' || s.Contains("  ")) col.ExtraSpacesCount++;
                        if (LooksNumeric(s)) col.NumbersStoredAsText++;
                        else if (LooksLikeDate(s)) col.DatesStoredAsText++;
                        break;
                    case double d:
                        if (dateFormat && d >= 1 && d < 2958466)
                        {
                            col.DateCount++;
                            var dt = DateTime.FromOADate(d);
                            if (minDate == null || dt < minDate) minDate = dt;
                            if (maxDate == null || dt > maxDate) maxDate = dt;
                            months.Add(dt.Year * 12 + dt.Month);
                            years.Add(dt.Year);
                        }
                        else
                        {
                            col.NumberCount++;
                            numbers.Add(d);
                            numberRows.Add(r);
                            double y = d - kahanC; double t = kahanSum + y; kahanC = (t - kahanSum) - y; kahanSum = t;
                            if (allIntegers && Math.Abs(d - Math.Round(d)) > 1e-9) allIntegers = false;
                            if (d < 0) negatives++;
                            else if (d == 0) zeros++;
                        }
                        break;
                    case bool _:
                        col.BooleanCount++;
                        break;
                    case int _:
                        col.ErrorCount++;
                        break;
                    case DateTime dtv:
                        col.DateCount++;
                        if (minDate == null || dtv < minDate) minDate = dtv;
                        if (maxDate == null || dtv > maxDate) maxDate = dtv;
                        months.Add(dtv.Year * 12 + dtv.Month);
                        years.Add(dtv.Year);
                        break;
                    default:
                        col.TextCount++;
                        v = Convert.ToString(v, CultureInfo.InvariantCulture);
                        break;
                }

                col.NonBlankCount++;
                if (counts.TryGetValue(v, out int existing)) counts[v] = existing + 1;
                else if (counts.Count < _options.DistinctCap) counts[v] = 1;
                else capped = true;
            }

            col.DistinctCount = counts.Count;
            col.DistinctCapped = capped;
            col.DuplicateValueCount = capped ? 0 : col.NonBlankCount - col.ErrorCount - counts.Count;
            col.TopValues = counts
                .OrderByDescending(kv => kv.Value)
                .Take(10)
                .Select(kv => new ValueCount(DisplayValue(kv.Key, dateFormat), kv.Value))
                .ToList();

            col.DataType = DecideType(col);

            if (col.DataType == ColumnDataType.Text || col.DataType == ColumnDataType.Mixed)
            {
                var texts = counts.Keys.OfType<string>().ToList();
                if (texts.Count <= _options.KnownValuesCap) col.KnownValues = texts.Select(t => t.Trim()).Distinct().ToList();
                if (!capped) col.InconsistentVariants = FindVariants(texts);
            }

            if (numbers.Count > 0)
                col.Numeric = ComputeNumericStats(numbers, numberRows, data, kahanSum, allIntegers, negatives, zeros);

            if (minDate.HasValue)
                col.Dates = new DateStats { Min = minDate.Value, Max = maxDate.Value, DistinctMonths = months.Count, DistinctYears = years.Count };

            return col;
        }

        private NumericStats ComputeNumericStats(List<double> numbers, List<int> rows, DatasetSnapshot data, double sum,
            bool allIntegers, int negatives, int zeros)
        {
            int count = numbers.Count;
            var stats = new NumericStats
            {
                Count = count,
                Sum = sum,
                Mean = sum / count,
                AllIntegers = allIntegers,
                NegativeCount = negatives,
                ZeroCount = zeros
            };

            int maxIdx = 0, minIdx = 0;
            double m2 = 0, mean = 0;
            for (int i = 0; i < count; i++)
            {
                double x = numbers[i];
                if (x > numbers[maxIdx]) maxIdx = i;
                if (x < numbers[minIdx]) minIdx = i;
                double delta = x - mean;
                mean += delta / (i + 1);
                m2 += delta * (x - mean);
            }
            stats.Max = numbers[maxIdx];
            stats.Min = numbers[minIdx];
            stats.MaxAt = new RowValue(data.WorksheetRow(rows[maxIdx]), stats.Max);
            stats.MinAt = new RowValue(data.WorksheetRow(rows[minIdx]), stats.Min);
            stats.StdDev = count > 1 ? Math.Sqrt(m2 / (count - 1)) : 0;

            var sorted = numbers.ToArray();
            Array.Sort(sorted);
            stats.Median = Percentile(sorted, 0.5);
            stats.Q1 = Percentile(sorted, 0.25);
            stats.Q3 = Percentile(sorted, 0.75);

            double iqr = stats.Q3 - stats.Q1;
            if (count >= 20 && iqr > 0)
            {
                stats.LowerFence = stats.Q1 - _options.OutlierIqrFactor * iqr;
                stats.UpperFence = stats.Q3 + _options.OutlierIqrFactor * iqr;
                var outliers = new List<RowValue>();
                for (int i = 0; i < count; i++)
                {
                    double x = numbers[i];
                    if (x < stats.LowerFence || x > stats.UpperFence)
                    {
                        stats.OutlierCount++;
                        outliers.Add(new RowValue(data.WorksheetRow(rows[i]), x));
                    }
                }
                double median = stats.Median;
                stats.OutlierSamples.AddRange(outliers.OrderByDescending(o => Math.Abs(o.Value - median)).Take(_options.SampleRowsLimit));
            }
            return stats;
        }

        /// <summary>Excel-compatible PERCENTILE.INC on a sorted array.</summary>
        public static double Percentile(double[] sorted, double p)
        {
            if (sorted.Length == 0) return double.NaN;
            double pos = p * (sorted.Length - 1);
            int lo = (int)Math.Floor(pos);
            int hi = Math.Min(lo + 1, sorted.Length - 1);
            return sorted[lo] + (pos - lo) * (sorted[hi] - sorted[lo]);
        }

        private static ColumnDataType DecideType(ColumnProfile c)
        {
            int nonBlank = c.NonBlankCount - c.ErrorCount;
            if (nonBlank <= 0) return ColumnDataType.Empty;
            double share(int k) => (double)k / nonBlank;
            if (share(c.DateCount) >= 0.9) return ColumnDataType.Date;
            if (share(c.NumberCount) >= 0.9) return ColumnDataType.Number;
            if (share(c.BooleanCount) >= 0.9) return ColumnDataType.Boolean;
            if (share(c.TextCount) >= 0.9) return ColumnDataType.Text;
            if (share(c.NumberCount + c.DateCount) >= 0.9 && c.DateCount > c.NumberCount) return ColumnDataType.Date;
            return ColumnDataType.Mixed;
        }

        private static List<List<string>> FindVariants(List<string> texts)
        {
            return texts
                .GroupBy(t => TextUtil.Compact(t))
                .Where(g => g.Key.Length > 0 && g.Count() > 1)
                .Select(g => g.OrderBy(x => x, StringComparer.Ordinal).ToList())
                .OrderByDescending(g => g.Count)
                .Take(20)
                .ToList();
        }

        private static string DisplayValue(object v, bool dateFormat)
        {
            switch (v)
            {
                case double d when dateFormat && d >= 1 && d < 2958466: return DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
                case double d: return d.ToString("G15", CultureInfo.CurrentCulture);
                case bool b: return b ? "TRUE" : "FALSE";
                case DateTime dt: return dt.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
                default: return Convert.ToString(v, CultureInfo.CurrentCulture);
            }
        }

        internal static bool LooksNumeric(string s)
        {
            s = s.Trim();
            if (s.Length == 0 || s.Length > 30) return false;
            char f = s[0];
            if (!(char.IsDigit(f) || f == '-' || f == '+' || f == '.' || f == '(' || f == '₹' || f == '$' || f == '€' || f == '£')) return false;
            var cleaned = s.Trim('(', ')').TrimStart('₹', '$', '€', '£').Replace(",", string.Empty).Trim();
            if (cleaned.EndsWith("%")) cleaned = cleaned.Substring(0, cleaned.Length - 1);
            return double.TryParse(cleaned, NumberStyles.Float, CultureInfo.InvariantCulture, out _);
        }

        private static readonly string[] DateFormats =
        {
            "dd-MM-yyyy", "d-M-yyyy", "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "yyyy/MM/dd", "MM/dd/yyyy", "M/d/yyyy",
            "dd-MMM-yyyy", "d-MMM-yyyy", "dd MMM yyyy", "d MMM yyyy", "dd-MMM-yy", "dd.MM.yyyy", "yyyy-MM-dd HH:mm:ss",
            "dd-MM-yyyy HH:mm", "dd/MM/yyyy HH:mm", "MMM yyyy", "MMMM yyyy", "dd-MM-yy", "dd/MM/yy"
        };

        internal static bool LooksLikeDate(string s)
        {
            s = s.Trim();
            if (s.Length < 6 || s.Length > 25) return false;
            bool digit = false, sep = false;
            foreach (char ch in s)
            {
                if (char.IsDigit(ch)) digit = true;
                else if (ch == '-' || ch == '/' || ch == '.' || ch == ' ') sep = true;
            }
            if (!digit || !sep) return false;
            return DateTime.TryParseExact(s, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out _);
        }

        // ---- Row level checks -------------------------------------------------------------

        private void AnalyzeRows(DatasetSnapshot data, DatasetProfile profile, CancellationToken ct)
        {
            int n = data.RowCount, cols = data.ColumnCount;
            var firstSeen = new Dictionary<long, int>(Math.Min(n, 1 << 20));
            List<KeyValuePair<long, int>> collisions = null;

            for (int r = 0; r < n; r++)
            {
                if ((r & 0xFFF) == 0) ct.ThrowIfCancellationRequested();
                bool blank = true;
                ulong h = 1469598103934665603UL;
                for (int c = 0; c < cols; c++)
                {
                    object v = data.Columns[c][r];
                    if (IsBlank(v)) { profile.BlankCellCount++; h = (h ^ 0x9E3779B97F4A7C15UL) * 1099511628211UL; continue; }
                    blank = false;
                    h = (h ^ (ulong)(uint)CellHash(v)) * 1099511628211UL;
                    h = (h ^ (ulong)c) * 1099511628211UL;
                }

                if (blank)
                {
                    profile.BlankRowCount++;
                    if (profile.BlankRowSamples.Count < _options.SampleRowsLimit) profile.BlankRowSamples.Add(data.WorksheetRow(r));
                    continue;
                }

                long key = (long)h;
                if (firstSeen.TryGetValue(key, out int first))
                {
                    if (RowsEqual(data, first, r)) RecordDuplicate(profile, data, r);
                    else
                    {
                        // Genuine hash collision: fall back to a linear check against the collision list.
                        collisions ??= new List<KeyValuePair<long, int>>();
                        bool dup = false;
                        foreach (var kv in collisions)
                            if (kv.Key == key && RowsEqual(data, kv.Value, r)) { dup = true; break; }
                        if (dup) RecordDuplicate(profile, data, r);
                        else collisions.Add(new KeyValuePair<long, int>(key, r));
                    }
                }
                else firstSeen[key] = r;
            }
        }

        private void RecordDuplicate(DatasetProfile profile, DatasetSnapshot data, int r)
        {
            profile.DuplicateRowCount++;
            if (profile.DuplicateRowSamples.Count < _options.SampleRowsLimit) profile.DuplicateRowSamples.Add(data.WorksheetRow(r));
        }

        private static bool RowsEqual(DatasetSnapshot data, int a, int b)
        {
            for (int c = 0; c < data.ColumnCount; c++)
            {
                object x = data.Columns[c][a], y = data.Columns[c][b];
                bool bx = IsBlank(x), by = IsBlank(y);
                if (bx && by) continue;
                if (bx != by || !x.Equals(y)) return false;
            }
            return true;
        }

        internal static bool IsBlank(object v) => v == null || (v is string s && string.IsNullOrWhiteSpace(s));

        private static int CellHash(object v) => v switch
        {
            string s => StringComparer.Ordinal.GetHashCode(s),
            double d => d.GetHashCode() * 31 + 7,
            bool b => b ? 1231 : 1237,
            _ => v.GetHashCode()
        };

        private void FindIdentifierDuplicates(DatasetSnapshot data, DatasetProfile profile, CancellationToken ct)
        {
            foreach (var col in profile.Columns.Where(c => c.Role == ColumnRole.Identifier && c.DuplicateValueCount > 0))
            {
                ct.ThrowIfCancellationRequested();
                var seen = new HashSet<object>();
                var rows = new List<int>();
                var values = data.Columns[col.Index];
                for (int r = 0; r < data.RowCount && rows.Count < _options.SampleRowsLimit; r++)
                {
                    var v = values[r];
                    if (IsBlank(v) || v is int) continue;
                    if (!seen.Add(v)) rows.Add(data.WorksheetRow(r));
                }
                col.TopValues = col.TopValues.Where(t => t.Count > 1).ToList();
                profile.Insights.Add(new Insight
                {
                    Severity = InsightSeverity.Warning,
                    Category = InsightCategory.DataQuality,
                    ColumnName = col.Name,
                    Title = $"{col.DuplicateValueCount:N0} repeated {col.Name} value(s)",
                    Detail = $"{col.Name} looks like an identifier but {col.DuplicateValueCount:N0} value(s) occur more than once." +
                             (col.TopValues.Count > 0 ? " Most repeated: " + string.Join(", ", col.TopValues.Take(5)) + "." : string.Empty),
                    Rows = rows
                });
            }
        }

        private static void ComputeMonthlyTrend(DatasetSnapshot data, DatasetProfile profile, CancellationToken ct)
        {
            var date = profile.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null)
                .OrderByDescending(c => c.DateCount).FirstOrDefault();
            var measure = RoleClassifier.PrimaryMeasure(profile);
            if (date == null || measure == null || date.Dates.DistinctMonths < 2) return;

            var dates = data.Columns[date.Index];
            var vals = data.Columns[measure.Index];
            var buckets = new SortedDictionary<int, (double total, int count)>();
            for (int r = 0; r < data.RowCount; r++)
            {
                if ((r & 0xFFF) == 0) ct.ThrowIfCancellationRequested();
                DateTime dt;
                if (dates[r] is double d && d >= 1 && d < 2958466) dt = DateTime.FromOADate(d);
                else if (dates[r] is DateTime x) dt = x;
                else continue;
                if (!(vals[r] is double amount)) continue;
                int key = dt.Year * 12 + dt.Month - 1;
                buckets.TryGetValue(key, out var b);
                buckets[key] = (b.total + amount, b.count + 1);
            }
            profile.MonthlyTrend = buckets.Select(kv => new MonthlyPoint(kv.Key / 12, kv.Key % 12 + 1, kv.Value.total, kv.Value.count)).ToList();
            profile.TrendDate = date.Name;
            profile.TrendMeasure = measure.Name;
        }
    }

    /// <summary>Recognises Excel number formats that display dates.</summary>
    public static class NumberFormatInfo
    {
        public static bool IsDateFormat(string format)
        {
            if (string.IsNullOrEmpty(format) || format == "General" || format == "@") return false;
            var sb = new System.Text.StringBuilder();
            bool inQuote = false;
            for (int i = 0; i < format.Length; i++)
            {
                char ch = format[i];
                if (ch == '"') { inQuote = !inQuote; continue; }
                if (inQuote) continue;
                if (ch == '\\' || ch == '_' || ch == '*') { i++; continue; }
                if (ch == '[')
                {
                    int end = format.IndexOf(']', i);
                    if (end < 0) break;
                    i = end;
                    continue;
                }
                if (ch == ';') break; // only the first (positive) section matters
                sb.Append(char.ToLowerInvariant(ch));
            }
            var f = sb.ToString();
            return f.Contains("y") || f.Contains("d") || (f.Contains("m") && !f.Contains("h") && !f.Contains("s") && !f.Contains("0") && !f.Contains("#"));
        }
    }
}
