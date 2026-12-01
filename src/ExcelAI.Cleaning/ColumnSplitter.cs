using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Groups the rows of a table by the values of one column and chooses a safe worksheet name and file name for
    /// every group. Values that differ only in case or surrounding spaces form one group. Pure C#.
    /// </summary>
    public static class ColumnSplitter
    {
        public const string BlankLabel = "(blank)";
        private static readonly string[] ReservedFiles = { "CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9" };

        /// <summary>Distinct values of a column with their row counts (for the preview and the value checklist).</summary>
        public static List<(string Key, string Value, int Count)> DistinctValues(SourceTable table, string column)
        {
            int c = RuleMatcher.Find(table.Headers, column);
            if (c < 0) return new List<(string, string, int)>();
            bool date = IsDateFormat(table.NumberFormats?[c]);
            var order = new List<string>();
            var map = new Dictionary<string, (string Value, int Count)>(StringComparer.Ordinal);
            for (int r = 0; r < table.RowCount; r++)
            {
                var (key, value) = KeyOf(table.Rows[r, c], date);
                if (map.TryGetValue(key, out var e)) map[key] = (e.Value, e.Count + 1);
                else { map[key] = (value, 1); order.Add(key); }
            }
            return order.Select(k => (k, map[k].Value, map[k].Count)).OrderBy(x => x.k.Length == 0 ? 1 : 0).ThenBy(x => x.Value, NaturalComparer.Instance).ToList();
        }

        public static SplitPlan Plan(SourceTable table, SplitSpec spec)
        {
            if (table == null || table.RowCount == 0) throw new UserFacingException("The sheet has no data rows to split.");
            int c = RuleMatcher.Find(table.Headers, spec.Column);
            if (c < 0) throw new UserFacingException($"Choose the column to split by (\"{spec.Column}\" was not found).");
            bool date = IsDateFormat(table.NumberFormats?[c]);
            var plan = new SplitPlan { Source = table, Spec = spec, ColumnIndex = c, TotalRows = table.RowCount };
            var groups = new Dictionary<string, SplitGroup>(StringComparer.Ordinal);
            bool chosen = spec.Values != null && spec.Values.Count > 0;
            for (int r = 0; r < table.RowCount; r++)
            {
                if (spec.ExcludedSheetRows != null && spec.ExcludedSheetRows.Contains(table.SheetRow(r))) { plan.FilteredOut++; continue; }
                var (key, value) = KeyOf(table.Rows[r, c], date);
                if (key.Length == 0) { plan.BlankRows++; if (!spec.IncludeBlanks) continue; }
                if (chosen && !spec.Values.Contains(key)) continue;
                if (!groups.TryGetValue(key, out var g))
                    groups[key] = g = new SplitGroup { Key = key, Value = value, IsBlank = key.Length == 0 };
                g.Rows.Add(r);
            }
            plan.Groups.AddRange(groups.Values.OrderBy(g => g.IsBlank ? 1 : 0).ThenBy(g => g.Value, NaturalComparer.Instance));
            if (plan.Groups.Count == 0) throw new UserFacingException("No rows are left to split with the current choices.");

            var sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var fileNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var g in plan.Groups)
            {
                string label = g.IsBlank ? "Blank" : g.Value;
                g.SheetName = Unique(SheetName((spec.NamePrefix ?? string.Empty) + label), sheetNames, 31);
                g.FileName = Unique(FileName((spec.NamePrefix ?? string.Empty) + label), fileNames, 120) + ".xlsx";
            }
            if (plan.BlankRows > 0 && !spec.IncludeBlanks) plan.Warnings.Add($"{plan.BlankRows:N0} row(s) with a blank {table.Headers[c]} are left out.");
            if (plan.FilteredOut > 0) plan.Warnings.Add($"{plan.FilteredOut:N0} row(s) hidden by the sheet's filter are left out.");
            if (plan.Groups.Count > 250) plan.Warnings.Add($"{plan.Groups.Count:N0} values means {plan.Groups.Count:N0} sheets or files; consider ticking only the values you need.");
            return plan;
        }

        /// <summary>Group key (trimmed, single-spaced, upper case) and display text of a cell value.</summary>
        public static (string Key, string Value) KeyOf(object v, bool date)
        {
            string text = v switch
            {
                null => string.Empty,
                int _ => "#Error",
                double d when date && d >= 1 && d < 2958466 => DateTime.FromOADate(d).ToString(d % 1 == 0 ? "dd-MMM-yyyy" : "dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture),
                double d => d.ToString("G15", CultureInfo.CurrentCulture),
                bool b => b ? "TRUE" : "FALSE",
                _ => Convert.ToString(v, CultureInfo.CurrentCulture)
            };
            text = Regex.Replace(text ?? string.Empty, @"\s+", " ").Trim();
            return (text.ToUpperInvariant(), text);
        }

        /// <summary>A valid worksheet name: no [ ] : * ? / \, no leading/trailing apostrophe, at most 31 characters, not "History".</summary>
        public static string SheetName(string s)
        {
            var cleaned = Regex.Replace(s ?? string.Empty, @"[\[\]\:\*\?\/\\]", "-");
            cleaned = Regex.Replace(cleaned, @"[\x00-\x1F]", " ");
            cleaned = Regex.Replace(cleaned, @"\s+", " ").Trim().Trim('\'').Trim();
            if (cleaned.Length == 0) cleaned = "Sheet";
            if (string.Equals(cleaned, "History", StringComparison.OrdinalIgnoreCase)) cleaned += " data";
            return cleaned.Length > 31 ? cleaned.Substring(0, 31).TrimEnd() : cleaned;
        }

        /// <summary>A valid file name (without extension): invalid characters replaced, no reserved device names.</summary>
        public static string FileName(string s)
        {
            var invalid = new HashSet<char>(Path.GetInvalidFileNameChars());
            var sb = new StringBuilder();
            foreach (char ch in s ?? string.Empty) sb.Append(invalid.Contains(ch) || ch < 32 ? '_' : ch);
            var cleaned = Regex.Replace(sb.ToString(), @"\s+", " ").Trim().TrimEnd('.').Trim();
            if (cleaned.Length == 0) cleaned = "Blank";
            if (ReservedFiles.Contains(cleaned.Split('.')[0].ToUpperInvariant())) cleaned = "_" + cleaned;
            return cleaned.Length > 120 ? cleaned.Substring(0, 120).TrimEnd('.', ' ') : cleaned;
        }

        /// <summary>Makes a name unique (case-insensitively) by adding " (2)", " (3)"... within the length limit.</summary>
        public static string Unique(string name, HashSet<string> used, int maxLength)
        {
            string candidate = name;
            for (int n = 2; !used.Add(candidate); n++)
            {
                string suffix = $" ({n})";
                string stem = name.Length + suffix.Length > maxLength ? name.Substring(0, maxLength - suffix.Length).TrimEnd() : name;
                candidate = stem + suffix;
            }
            return candidate;
        }

        private static bool IsDateFormat(string f)
        {
            if (string.IsNullOrEmpty(f) || f == "General" || f == "@") return false;
            var stripped = Regex.Replace(f, "\"[^\"]*\"|\\[[^\\]]*\\]|\\\\.", string.Empty);
            return Regex.IsMatch(stripped, "[dDyY]") || Regex.IsMatch(stripped, "[mM]") && !stripped.Contains("0") && !stripped.Contains("#");
        }

        /// <summary>Orders "Item 2" before "Item 10".</summary>
        private sealed class NaturalComparer : IComparer<string>
        {
            public static readonly NaturalComparer Instance = new NaturalComparer();
            private static readonly Regex Parts = new Regex(@"\d+|\D+", RegexOptions.Compiled);
            public int Compare(string x, string y)
            {
                var a = Parts.Matches(x ?? string.Empty);
                var b = Parts.Matches(y ?? string.Empty);
                for (int i = 0; i < Math.Min(a.Count, b.Count); i++)
                {
                    string p = a[i].Value, q = b[i].Value;
                    int c = char.IsDigit(p[0]) && char.IsDigit(q[0]) && p.Length < 18 && q.Length < 18
                        ? long.Parse(p, CultureInfo.InvariantCulture).CompareTo(long.Parse(q, CultureInfo.InvariantCulture))
                        : string.Compare(p, q, StringComparison.CurrentCultureIgnoreCase);
                    if (c != 0) return c;
                }
                return a.Count.CompareTo(b.Count);
            }
        }
    }
}
