using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    public enum LookupMultiple { First, Last, Sum, Count, Join }

    public sealed class LookupSpec
    {
        public string TargetName { get; set; }
        public string SourceName { get; set; }
        /// <summary>Match conditions: target column (A) equals source column (B); all must hold.</summary>
        public List<ColumnPair> Keys { get; set; } = new List<ColumnPair>();
        /// <summary>Optional "as of": the source row with the latest date (B) on or before the target date (A), e.g. the rate in force on the bill date.</summary>
        public ColumnPair AsOfDate { get; set; }
        /// <summary>Source columns to bring over.</summary>
        public List<string> Bring { get; set; } = new List<string>();
        public LookupMultiple Multiple { get; set; } = LookupMultiple.First;
        /// <summary>Written when nothing matches (null = blank).</summary>
        public string NotFound { get; set; }
        /// <summary>Write live XLOOKUP formulas instead of values (exact match, first match only).</summary>
        public bool Formulas { get; set; }
        /// <summary>Columns of the target with the same names may be replaced (the user confirmed).</summary>
        public bool ReplaceExisting { get; set; }
    }

    public sealed class LookupResult
    {
        public LookupSpec Spec { get; set; }
        public SourceTable Target { get; set; }
        public SourceTable Source { get; set; }
        public List<ExtractField> Fields { get; } = new List<ExtractField>();
        public object[,] Values { get; set; }
        public int Matched { get; set; }
        public int NotMatched { get; set; }
        public int SeveralMatches { get; set; }
        public int RowsChecked { get; set; }
        public List<int> MissingRows { get; } = new List<int>();
        public List<string> Warnings { get; } = new List<string>();
    }

    /// <summary>
    /// Brings columns from a source sheet into a target sheet where several conditions match (e.g. Center + Item,
    /// or Customer + Month), optionally the source row in force on the target's date. Text matches ignore case and
    /// extra spaces; numbers stored as text match numbers. Several matches: first, last, sum, count or joined.
    /// </summary>
    public static class LookupMerger
    {
        public static string Norm(object v)
        {
            switch (v)
            {
                case null: return string.Empty;
                case double d: return Math.Round(d, 9).ToString("R", CultureInfo.InvariantCulture);
                case string s:
                    var t = string.Join(" ", s.Split(new[] { ' ', '\t', ' ' }, StringSplitOptions.RemoveEmptyEntries)).ToUpperInvariant();
                    var n = Reconciler.NumberValue(t);
                    return n.HasValue && !t.StartsWith("0", StringComparison.Ordinal) ? Math.Round(n.Value, 9).ToString("R", CultureInfo.InvariantCulture) : t;
                default: return Convert.ToString(v, CultureInfo.InvariantCulture)?.ToUpperInvariant() ?? string.Empty;
            }
        }

        private static int Col(SourceTable t, string name, string sheet)
        {
            int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name?.Trim(), StringComparison.OrdinalIgnoreCase));
            if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {sheet}.");
            return c;
        }

        public static LookupResult Lookup(SourceTable target, SourceTable source, LookupSpec spec)
        {
            if (target == null || source == null) throw new UserFacingException("Choose both sheets.");
            if (spec.Keys == null || spec.Keys.Count == 0 || spec.Keys.Any(k => string.IsNullOrWhiteSpace(k.A) || string.IsNullOrWhiteSpace(k.B)))
                throw new UserFacingException("Add at least one match condition (a column of each sheet).");
            if (spec.Bring == null || spec.Bring.Count == 0) throw new UserFacingException("Tick the columns to bring over.");
            var ta = spec.Keys.Select(k => Col(target, k.A, spec.TargetName)).ToArray();
            var sb = spec.Keys.Select(k => Col(source, k.B, spec.SourceName)).ToArray();
            var bring = spec.Bring.Select(b => Col(source, b, spec.SourceName)).ToArray();
            int dateA = spec.AsOfDate != null ? Col(target, spec.AsOfDate.A, spec.TargetName) : -1;
            int dateB = spec.AsOfDate != null ? Col(source, spec.AsOfDate.B, spec.SourceName) : -1;
            if (spec.Formulas && (dateA >= 0 || spec.Multiple != LookupMultiple.First))
                throw new UserFacingException("Formulas can only bring the first match without an as-of date. Choose values, or switch those options off.");

            // Index of the source rows by the combined key.
            var index = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            for (int r = 0; r < source.RowCount; r++)
            {
                var key = string.Join("\u0001", sb.Select(c => Norm(source.Rows[r, c])));
                if (key.Replace("\u0001", string.Empty).Length == 0) continue;
                if (!index.TryGetValue(key, out var l)) index[key] = l = new List<int>();
                l.Add(r);
            }
            var result = new LookupResult { Spec = spec, Target = target, Source = source, Values = new object[target.RowCount, bring.Length] };
            for (int i = 0; i < bring.Length; i++)
            {
                string f = source.NumberFormats != null && bring[i] < source.NumberFormats.Length ? source.NumberFormats[bring[i]] : null;
                bool numericOut = spec.Multiple == LookupMultiple.Sum || spec.Multiple == LookupMultiple.Count;
                result.Fields.Add(new ExtractField
                {
                    Kind = ExtractKind.Pattern, Name = source.Headers[bring[i]] + (spec.Multiple == LookupMultiple.Count ? " (count)" : spec.Multiple == LookupMultiple.Sum ? " (total)" : string.Empty),
                    NumberFormat = !spec.Formulas && numericOut ? (spec.Multiple == LookupMultiple.Count ? "0" : "#,##0.00") : string.IsNullOrEmpty(f) ? "General" : f,
                    IsFormula = spec.Formulas
                });
            }
            for (int r = 0; r < target.RowCount; r++)
            {
                bool empty = Enumerable.Range(0, target.Headers.Length).All(c => target.Rows[r, c] == null || target.Rows[r, c] is string s && s.Trim().Length == 0);
                if (empty) continue;
                result.RowsChecked++;
                var key = string.Join("\u0001", ta.Select(c => Norm(target.Rows[r, c])));
                index.TryGetValue(key, out var hits);
                hits = hits ?? new List<int>();
                if (dateA >= 0 && hits.Count > 0)
                {
                    var when = Reconciler.DateSerial(target.Rows[r, dateA]);
                    hits = when.HasValue
                        ? hits.Select(h => (Row: h, Date: Reconciler.DateSerial(source.Rows[h, dateB]))).Where(x => x.Date.HasValue && x.Date.Value <= when.Value + 1e-9)
                              .OrderByDescending(x => x.Date.Value).ThenByDescending(x => x.Row).Take(1).Select(x => x.Row).ToList()
                        : new List<int>();
                }
                if (spec.Formulas)
                {
                    for (int i = 0; i < bring.Length; i++) result.Values[r, i] = Formula(target, source, spec, ta, sb, bring[i], r);
                    if (hits.Count > 0) result.Matched++; else { result.NotMatched++; result.MissingRows.Add(r); }
                    continue;
                }
                if (hits.Count == 0)
                {
                    result.NotMatched++;
                    result.MissingRows.Add(r);
                    if (spec.NotFound != null) for (int i = 0; i < bring.Length; i++) result.Values[r, i] = spec.NotFound;
                    continue;
                }
                result.Matched++;
                if (hits.Count > 1) result.SeveralMatches++;
                for (int i = 0; i < bring.Length; i++)
                {
                    int c = bring[i];
                    switch (spec.Multiple)
                    {
                        case LookupMultiple.Last: result.Values[r, i] = Clean(source.Rows[hits[hits.Count - 1], c]); break;
                        case LookupMultiple.Sum: result.Values[r, i] = hits.Sum(h => Reconciler.NumberValue(source.Rows[h, c]) ?? 0); break;
                        case LookupMultiple.Count: result.Values[r, i] = (double)hits.Count; break;
                        case LookupMultiple.Join:
                            result.Values[r, i] = string.Join(", ", hits.Select(h => TextExtractor.CellText(source.Rows[h, c])).Where(x => !string.IsNullOrWhiteSpace(x)).Distinct(StringComparer.OrdinalIgnoreCase));
                            break;
                        default: result.Values[r, i] = Clean(source.Rows[hits[0], c]); break;
                    }
                }
            }
            if (result.NotMatched > 0) result.Warnings.Add($"{result.NotMatched:N0} of {result.RowsChecked:N0} row(s) have no match in {spec.SourceName}" + (spec.NotFound != null ? $" and show \"{spec.NotFound}\"." : " and are left blank."));
            if (result.SeveralMatches > 0 && spec.Multiple == LookupMultiple.First) result.Warnings.Add($"{result.SeveralMatches:N0} row(s) match more than one row of {spec.SourceName}; the first was taken (choose Sum, Count, Last or Join if needed).");
            if (spec.Formulas) result.Warnings.Add("The formulas update when either sheet changes. They match the text exactly (ignoring upper / lower case but not extra spaces).");
            return result;
        }

        private static object Clean(object v) => v is int ? null : v;

        /// <summary>=XLOOKUP(1, (Source!B=B5)*(Source!C=C5), Source!E, "") - or a plain XLOOKUP for one condition.</summary>
        private static string Formula(SourceTable target, SourceTable source, LookupSpec spec, int[] ta, int[] sb, int bringCol, int r)
        {
            if (target.SheetColumns == null || source.SheetColumns == null) throw new UserFacingException("Formulas need both tables on sheets of this workbook.");
            int first = source.FirstDataRow, last = source.FirstDataRow + source.RowCount - 1, row = target.SheetRow(r);
            string sheet = Core.Utilities.ExcelAddress.SheetPrefix(spec.SourceName);
            string Src(int c) => $"{sheet}${Core.Utilities.ExcelAddress.ColumnLetter(source.SheetColumns[c])}${first}:${Core.Utilities.ExcelAddress.ColumnLetter(source.SheetColumns[c])}${last}";
            string Tgt(int c) => "$" + Core.Utilities.ExcelAddress.ColumnLetter(target.SheetColumns[c]) + row.ToString(CultureInfo.InvariantCulture);
            string notFound = "\"" + (spec.NotFound ?? string.Empty).Replace("\"", "\"\"") + "\"";
            if (ta.Length == 1) return $"=XLOOKUP({Tgt(ta[0])},{Src(sb[0])},{Src(bringCol)},{notFound})";
            var cond = string.Join("*", ta.Select((c, i) => $"({Src(sb[i])}={Tgt(c)})"));
            return $"=XLOOKUP(1,{cond},{Src(bringCol)},{notFound})";
        }

        /// <summary>Match conditions suggested from columns with the same (or similar) names that hold identifiers or categories.</summary>
        public static List<ColumnPair> SuggestKeys(SourceTable target, SourceTable source)
        {
            var pairs = Reconciler.SuggestPairs(target.Headers, source.Headers).Where(p => p.B != null && !string.IsNullOrWhiteSpace(p.A)).ToList();
            var rx = new System.Text.RegularExpressions.Regex(@"\b(id|code|no|number|sku|item|product|center|centre|branch|customer|party|vendor|supplier|employee|emp|gstin|pan|account|ledger|month|region|state|city)\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            var keys = pairs.Where(p => rx.IsMatch(p.A) && !Reconciler.IsDateColumn(target, p.A)).Take(2).ToList();
            if (keys.Count == 0 && pairs.Count > 0) keys.Add(pairs[0]);
            return keys;
        }
    }
}
