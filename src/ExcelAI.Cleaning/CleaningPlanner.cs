using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Computes every change a cleaning run would make on an in-memory copy of the data. Nothing is written:
    /// the plan is shown to the user, and only after confirmation does the Excel layer apply it.
    /// Operations run in a fixed order so the preview matches the result:
    /// trim, unify spellings, case, numbers from text, dates from text, then blank rows, then duplicates.
    /// </summary>
    public sealed class CleaningPlanner
    {
        public const string OpTrim = "Trimmed spaces";
        public const string OpUnify = "Unified spellings";
        public const string OpCase = "Changed case";
        public const string OpNumber = "Converted text to numbers";
        public const string OpDate = "Converted text to dates";
        public const string OpBlank = "Blank rows removed";
        public const string OpDuplicate = "Duplicate rows removed";

        private static readonly Regex Spaces = new Regex(@"[  \t]{2,}", RegexOptions.Compiled);

        public CleaningPlan Plan(DatasetSnapshot data, CleaningOptions options, CancellationToken ct = default)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            options ??= new CleaningOptions();
            var plan = new CleaningPlan { Region = data.Region, Headers = data.Headers, DateFormat = options.DateFormat, BackupSheet = options.BackupSheet };
            int n = data.RowCount;
            var cols = data.Columns.Select(c => (object[])c.Clone()).ToArray();
            var changes = new Dictionary<long, CellChange>();

            int Index(string name)
            {
                int i = Array.FindIndex(data.Headers, h => string.Equals(h, name, StringComparison.OrdinalIgnoreCase));
                if (i < 0) throw new UserFacingException($"The column \"{name}\" is not in the analyzed data. Analyze the data again.");
                return i;
            }
            void Change(int r, int c, object after, string op)
            {
                long key = ((long)c << 32) | (uint)r;
                if (changes.TryGetValue(key, out var existing))
                {
                    if (Equals(existing.Before, after)) changes.Remove(key);     // net effect cancelled out
                    else existing.Update(after, op);
                }
                else changes[key] = new CellChange(r, c, data.Columns[c][r], after, op);
                cols[c][r] = after;
                plan.Counts[op] = plan.Counts.TryGetValue(op, out int k) ? k + 1 : 1;
            }

            foreach (var c in options.TrimColumns.Select(Index).Distinct())
                for (int r = 0; r < n; r++)
                {
                    if ((r & 0xFFF) == 0) ct.ThrowIfCancellationRequested();
                    if (!(cols[c][r] is string s)) continue;
                    string t = TrimText(s);
                    if (t != s) Change(r, c, t.Length == 0 ? null : t, OpTrim);
                }

            foreach (var c in options.UnifyColumns.Select(Index).Distinct())
            {
                var canonical = CanonicalSpellings(cols[c], n);
                for (int r = 0; r < n; r++)
                    if (cols[c][r] is string s && canonical.TryGetValue(s, out var target) && target != s)
                        Change(r, c, target, OpUnify);
            }

            foreach (var kv in options.CaseColumns.Where(kv => kv.Value != TextCase.None))
            {
                int c = Index(kv.Key);
                for (int r = 0; r < n; r++)
                {
                    if (!(cols[c][r] is string s)) continue;
                    string t = ApplyCase(s, kv.Value);
                    if (t != s) Change(r, c, t, OpCase);
                }
            }

            foreach (var c in options.NumberColumns.Select(Index).Distinct())
                for (int r = 0; r < n; r++)
                    if (cols[c][r] is string s && TryParseNumber(s, out double v)) Change(r, c, v, OpNumber);

            foreach (var c in options.TextDateColumns.Select(Index).Distinct())
            {
                var order = DetectDateOrder(cols[c], n);
                int converted = 0;
                for (int r = 0; r < n; r++)
                    if (cols[c][r] is string s && TryParseDate(s, order, out var dt)) { Change(r, c, dt.ToOADate(), OpDate); converted++; }
                if (converted > 0)
                {
                    if (!plan.DateFormatColumns.Contains(c)) plan.DateFormatColumns.Add(c);
                    if (order == DateOrder.Ambiguous)
                        plan.Warnings.Add($"Every date in {data.Headers[c]} could be read either as day/month or month/day; they were read as {(DayFirstCulture ? "day/month" : "month/day")} (your Windows setting). Check a few values in the preview.");
                }
            }

            if (options.FormatDateColumns)
                for (int c = 0; c < cols.Length; c++)
                {
                    if (plan.DateFormatColumns.Contains(c) || !NumberFormatLooksLikeDate(data.NumberFormats[c])) continue;
                    bool hasNumbers = false;
                    for (int r = 0; r < n && !hasNumbers; r++) hasNumbers = cols[c][r] is double;
                    if (hasNumbers) plan.DateFormatColumns.Add(c);
                }

            plan.Changes.AddRange(changes.Values.OrderBy(x => x.Column).ThenBy(x => x.Row));

            // Blank rows (after the cell changes, e.g. cells that only held spaces).
            var blank = new HashSet<int>();
            if (options.RemoveBlankRows)
                for (int r = 0; r < n; r++)
                {
                    bool empty = true;
                    for (int c = 0; c < cols.Length && empty; c++) if (!IsBlank(cols[c][r])) empty = false;
                    if (empty) { blank.Add(r); plan.BlankRows.Add(r); }
                }
            if (plan.BlankRows.Count > 0) plan.Counts[OpBlank] = plan.BlankRows.Count;

            // Duplicates with Excel's Remove Duplicates semantics: case-insensitive text, first occurrence kept.
            if (options.RemoveDuplicates)
            {
                var keys = options.DuplicateKeyColumns.Count == 0 ? Enumerable.Range(0, cols.Length).ToList() : options.DuplicateKeyColumns.Select(Index).Distinct().ToList();
                plan.DuplicateKeyColumns.AddRange(keys);
                var seen = new HashSet<string>();
                var sb = new StringBuilder();
                for (int r = 0; r < n; r++)
                {
                    if ((r & 0xFFF) == 0) ct.ThrowIfCancellationRequested();
                    if (blank.Contains(r)) continue;
                    sb.Clear();
                    foreach (int c in keys) sb.Append(Key(cols[c][r])).Append('\u001F');
                    if (!seen.Add(sb.ToString())) plan.DuplicateRows.Add(r);
                }
                if (plan.DuplicateRows.Count > 0) plan.Counts[OpDuplicate] = plan.DuplicateRows.Count;
            }
            return plan;
        }

        // ---- individual transforms ----------------------------------------------------------------------

        /// <summary>Like Excel's TRIM, and also treats non-breaking spaces and tabs as spaces.</summary>
        public static string TrimText(string s) => Spaces.Replace(s.Replace(' ', ' ').Replace('\t', ' '), " ").Trim();

        public static string ApplyCase(string s, TextCase c)
        {
            switch (c)
            {
                case TextCase.Upper: return s.ToUpper(CultureInfo.CurrentCulture);
                case TextCase.Lower: return s.ToLower(CultureInfo.CurrentCulture);
                case TextCase.Proper:
                {
                    // Excel PROPER: capitalise the first letter of every run of letters.
                    var chars = s.ToLower(CultureInfo.CurrentCulture).ToCharArray();
                    bool start = true;
                    for (int i = 0; i < chars.Length; i++)
                    {
                        if (char.IsLetter(chars[i])) { if (start) chars[i] = char.ToUpper(chars[i], CultureInfo.CurrentCulture); start = false; }
                        else start = true;
                    }
                    return new string(chars);
                }
                default: return s;
            }
        }

        /// <summary>Maps every spelling variant to the most frequent one ("pune ", "PUNE" -> "Pune").</summary>
        public static Dictionary<string, string> CanonicalSpellings(object[] values, int n)
        {
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            var order = new List<string>();
            for (int r = 0; r < n; r++)
                if (values[r] is string s && s.Trim().Length > 0)
                {
                    if (counts.TryGetValue(s, out int k)) counts[s] = k + 1;
                    else { counts[s] = 1; order.Add(s); }
                }
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var group in order.GroupBy(TextUtil.Compact).Where(g => g.Key.Length > 0 && g.Count() > 1))
            {
                string best = group.OrderByDescending(x => counts[x]).ThenBy(x => x != TrimText(x) ? 1 : 0).First();
                best = TrimText(best);
                foreach (var v in group) map[v] = best;
            }
            return map;
        }

        public static bool TryParseNumber(string s, out double value)
        {
            value = 0;
            var t = s.Trim().Replace(" ", string.Empty).Replace(" ", string.Empty);
            if (t.Length == 0 || t.Length > 30) return false;
            bool negative = false, percent = false;
            if (t.StartsWith("(") && t.EndsWith(")")) { negative = true; t = t.Substring(1, t.Length - 2); }
            if (t.EndsWith("%")) { percent = true; t = t.Substring(0, t.Length - 1); }
            t = t.TrimStart('₹', '$', '€', '£').Replace("Rs.", string.Empty).Replace("Rs", string.Empty).Replace("INR", string.Empty);
            if (t.EndsWith("-")) { negative = !negative; t = t.Substring(0, t.Length - 1); }  // accounting "1,250-"
            if (t.Length == 0 || !(char.IsDigit(t[0]) || t[0] == '-' || t[0] == '+' || t[0] == '.')) return false;
            // Commas are thousands (or Indian lakh) separators; a single trailing comma group of 1-2 digits is not supported as decimals.
            if (!Regex.IsMatch(t, @"^[+-]?(\d{1,3}(,\d{2,3})*|\d+)(\.\d+)?([eE][+-]?\d+)?$")) return false;
            if (!double.TryParse(t.Replace(",", string.Empty), NumberStyles.Float, CultureInfo.InvariantCulture, out value)) return false;
            if (negative) value = -value;
            if (percent) value /= 100;
            return true;
        }

        public enum DateOrder { DayFirst, MonthFirst, Ambiguous }

        private static bool DayFirstCulture
        {
            get
            {
                var p = CultureInfo.CurrentCulture.DateTimeFormat.ShortDatePattern.ToLowerInvariant();
                return p.IndexOf('d') < p.IndexOf('m');
            }
        }

        private static readonly Regex Numeric = new Regex(@"^\s*(\d{1,4})[\-/\.](\d{1,2})[\-/\.](\d{2,4})(\s+\d{1,2}:\d{2}(:\d{2})?)?\s*$", RegexOptions.Compiled);

        /// <summary>Decides day/month order for numeric dates from values whose first or second part exceeds 12.</summary>
        public static DateOrder DetectDateOrder(object[] values, int n)
        {
            int dayFirst = 0, monthFirst = 0;
            for (int r = 0; r < n; r++)
            {
                if (!(values[r] is string s)) continue;
                var m = Numeric.Match(s);
                if (!m.Success || m.Groups[1].Value.Length == 4) continue;
                int a = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), b = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                if (a > 12 && b <= 12) dayFirst++;
                else if (b > 12 && a <= 12) monthFirst++;
            }
            if (dayFirst > 0 && monthFirst == 0) return DateOrder.DayFirst;
            if (monthFirst > 0 && dayFirst == 0) return DateOrder.MonthFirst;
            if (dayFirst == 0 && monthFirst == 0) return DateOrder.Ambiguous;
            return dayFirst >= monthFirst ? DateOrder.DayFirst : DateOrder.MonthFirst;
        }

        private static readonly string[] NamedFormats =
        {
            "d-MMM-yyyy", "d-MMM-yy", "d MMM yyyy", "d MMM yy", "d MMMM yyyy", "MMM d, yyyy", "MMMM d, yyyy", "d-MMMM-yyyy",
            "d/MMM/yyyy", "d.MMM.yyyy", "MMM-yyyy", "MMM yyyy", "MMMM yyyy", "yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd",
            "yyyy-MM-dd HH:mm:ss", "yyyy-MM-ddTHH:mm:ss", "yyyyMMdd"
        };

        public static bool TryParseDate(string s, DateOrder order, out DateTime date)
        {
            date = default;
            var t = s.Trim();
            if (t.Length < 6 || t.Length > 30) return false;
            var m = Numeric.Match(t);
            if (m.Success && m.Groups[1].Value.Length <= 2)
            {
                int a = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), b = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                int y = int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture);
                if (y < 100) y += y < 50 ? 2000 : 1900;
                bool dayFirst = order == DateOrder.DayFirst || order == DateOrder.Ambiguous && DayFirstCulture;
                int day = dayFirst ? a : b, month = dayFirst ? b : a;
                if (month < 1 || month > 12 || day < 1 || day > DateTime.DaysInMonth(Math.Max(1, Math.Min(9999, y)), month)) return false;
                date = new DateTime(y, month, day);
                if (m.Groups[4].Success && TimeSpan.TryParse(m.Groups[4].Value.Trim(), CultureInfo.InvariantCulture, out var time)) date = date.Add(time);
                return y >= 1900 && y <= 9999;
            }
            if (DateTime.TryParseExact(t, NamedFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out date) && date.Year >= 1900) return true;
            return false;
        }

        private static bool NumberFormatLooksLikeDate(string f)
        {
            if (string.IsNullOrEmpty(f) || f == "General" || f == "@") return false;
            var lower = Regex.Replace(f, "\"[^\"]*\"|\\[[^\\]]*\\]", string.Empty).ToLowerInvariant();
            return lower.Contains("y") || lower.Contains("d");
        }

        private static bool IsBlank(object v) => v == null || v is string s && s.Trim().Length == 0;

        private static string Key(object v) => v switch
        {
            null => string.Empty,
            string s => s.Length == 0 ? string.Empty : "s" + s.ToLowerInvariant(),
            double d => "n" + d.ToString("R", CultureInfo.InvariantCulture),
            bool b => b ? "b1" : "b0",
            _ => "o" + Convert.ToString(v, CultureInfo.InvariantCulture)
        };
    }

    /// <summary>Merges tables from several sheets or files into one, matching columns by header name.</summary>
    public static class CombinePlanner
    {
        public const string SourceColumn = "Source";

        public static CombinedTable Combine(IReadOnlyList<SourceTable> sources, int maxRows = 1_048_575)
        {
            if (sources == null || sources.Count == 0) throw new UserFacingException("Choose at least one sheet or file to combine.");
            var headers = new List<string> { SourceColumn };
            var lookup = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase) { [SourceColumn] = 0 };
            var result = new CombinedTable();
            foreach (var s in sources)
                for (int i = 0; i < s.Headers.Length; i++)
                {
                    string h = string.IsNullOrWhiteSpace(s.Headers[i]) ? "Column " + ExcelAddress.ColumnLetter(i + 1) : s.Headers[i].Trim();
                    if (!lookup.ContainsKey(h)) { lookup[h] = headers.Count; headers.Add(h); }
                }
            if (lookup.ContainsKey(SourceColumn) && sources.Any(s => s.Headers.Any(h => string.Equals(h?.Trim(), SourceColumn, StringComparison.OrdinalIgnoreCase))))
                result.Warnings.Add($"The data already has a \"{SourceColumn}\" column; the sheet/file name was written into it.");

            long total = sources.Sum(s => (long)s.RowCount);
            if (total > maxRows) throw new UserFacingException($"The combined data would have {total:N0} rows, more than an Excel sheet can hold ({maxRows:N0}).");
            var rows = new object[total, headers.Count];
            var formats = new string[headers.Count];
            int outRow = 0;
            foreach (var s in sources)
            {
                var map = new int[s.Headers.Length];
                for (int i = 0; i < s.Headers.Length; i++)
                {
                    string h = string.IsNullOrWhiteSpace(s.Headers[i]) ? "Column " + ExcelAddress.ColumnLetter(i + 1) : s.Headers[i].Trim();
                    map[i] = lookup[h];
                    if (formats[map[i]] == null && s.NumberFormats != null && i < s.NumberFormats.Length && s.NumberFormats[i] != "General") formats[map[i]] = s.NumberFormats[i];
                }
                var missing = headers.Skip(1).Where(h => !s.Headers.Any(x => string.Equals(x?.Trim(), h, StringComparison.OrdinalIgnoreCase))).ToList();
                if (missing.Count > 0) result.Warnings.Add($"{s.Name} has no {string.Join(", ", missing.Take(5))}{(missing.Count > 5 ? ", ..." : string.Empty)}; those cells are left blank.");
                for (int r = 0; r < s.RowCount; r++, outRow++)
                {
                    rows[outRow, 0] = s.Name;
                    for (int i = 0; i < s.Headers.Length; i++) rows[outRow, map[i]] = s.Rows[r, i];
                }
            }
            result.Headers = headers.ToArray();
            result.Rows = rows;
            result.NumberFormats = formats;
            return result;
        }
    }
}
