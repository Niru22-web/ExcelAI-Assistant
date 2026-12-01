using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Reconciles two tables (for example a ledger and a bank statement, or this month's and last month's data).
    /// Records are matched on one or more key columns; for records found in both tables the chosen columns are
    /// compared value by value (numbers within a tolerance). Duplicate keys are paired in order of appearance.
    /// Pure C#: the result lists every record with its status plus column-wise and optional group-wise totals.
    /// </summary>
    public static class Reconciler
    {
        private const char KeySeparator = '\u001F';

        private enum Kind { Text, Number, Date }

        public static ReconResult Reconcile(SourceTable a, SourceTable b, ReconSpec spec, CancellationToken ct = default)
        {
            if (a == null || b == null) throw new UserFacingException("Choose two sheets to reconcile.");
            if (spec.Keys == null || spec.Keys.Count == 0) throw new UserFacingException("Choose at least one key column that identifies a record (for example Invoice No).");

            int allA = a.RowCount, allB = b.RowCount;
            if (spec.IsFiltered)
            {
                // Reconcile only the chosen items (e.g. 3 descriptions of the Item column).
                var wanted = new HashSet<string>(spec.FilterValues.Select(v => GroupKey(v, spec)), StringComparer.Ordinal);
                a = FilterRows(a, Column(a, spec.FilterColumn.A, spec.NameA), wanted, spec);
                b = FilterRows(b, Column(b, spec.FilterColumn.B ?? spec.FilterColumn.A, spec.NameB), wanted, spec);
            }
            var keyA = spec.Keys.Select(k => Column(a, k.A, spec.NameA)).ToArray();
            var keyB = spec.Keys.Select(k => Column(b, k.B, spec.NameB)).ToArray();
            var compare = spec.Compare
                .Where(c => !spec.Keys.Any(k => Same(k.A, c.A) && Same(k.B, c.B)))
                .GroupBy(c => c.A + "\u0001" + c.B, StringComparer.OrdinalIgnoreCase).Select(g => g.First())
                .ToList();
            spec.Compare = compare;
            var cmpA = compare.Select(c => Column(a, c.A, spec.NameA)).ToArray();
            var cmpB = compare.Select(c => Column(b, c.B, spec.NameB)).ToArray();
            var kinds = compare.Select((c, i) => KindOf(a, cmpA[i], b, cmpB[i], spec)).ToArray();
            // A shown column may exist in one sheet only (A null = only in sheet B, B null = only in sheet A).
            var show = (spec.Show ?? new List<ColumnPair>()).Where(s => !string.IsNullOrWhiteSpace(s.A) || !string.IsNullOrWhiteSpace(s.B))
                .Select(s => new ColumnPair { A = string.IsNullOrWhiteSpace(s.A) ? null : s.A, B = string.IsNullOrWhiteSpace(s.B) ? null : s.B }).ToList();
            spec.Show = show;
            var showA = show.Select(s => s.A == null ? -1 : Column(a, s.A, spec.NameA)).ToArray();
            var showB = show.Select(s => s.B == null ? -1 : Array.FindIndex(b.Headers, h => Same(h, s.B))).ToArray();
            int groupA = spec.GroupBy != null ? Column(a, spec.GroupBy.A, spec.NameA) : -1;
            int groupB = spec.GroupBy != null ? Column(b, spec.GroupBy.B ?? spec.GroupBy.A, spec.NameB) : -1;

            var result = new ReconResult
            {
                Spec = spec, RowsA = a.RowCount, RowsB = b.RowCount,
                KeyFormats = keyA.Select(c => Format(a, c)).ToArray(),
                ShowFormatsA = showA.Select(c => c < 0 ? null : Format(a, c)).ToArray(),
                ShowFormatsB = showB.Select(c => c < 0 ? null : Format(b, c)).ToArray()
            };
            for (int i = 0; i < compare.Count; i++)
            {
                result.Columns.Add(new ReconColumnSummary
                {
                    Column = compare[i], Numeric = kinds[i] == Kind.Number, IsDate = kinds[i] == Kind.Date,
                    NumberFormat = Format(a, cmpA[i]), NumberFormatB = Format(b, cmpB[i])
                });
                if (kinds[i] == Kind.Number) result.NumericColumns.Add(i);
            }

            // Index B by key; duplicate keys queue up and are paired with A's duplicates in order.
            var index = new Dictionary<string, Queue<int>>(StringComparer.Ordinal);
            int blankKeysA = 0, blankKeysB = 0;
            for (int r = 0; r < b.RowCount; r++)
            {
                if (r % 50_000 == 0) ct.ThrowIfCancellationRequested();
                var k = Key(b, r, keyB, spec);
                if (k == null) { blankKeysB++; continue; }
                if (!index.TryGetValue(k, out var q)) index[k] = q = new Queue<int>();
                q.Enqueue(r);
            }
            int duplicateKeysB = index.Count(kv => kv.Value.Count > 1);
            var usedB = new bool[b.RowCount];
            var seenA = new Dictionary<string, int>(StringComparer.Ordinal);
            object[] Pick(SourceTable t, int r, int[] cols) => cols.Select(c => c < 0 ? null : t.Rows[r, c]).ToArray();

            for (int r = 0; r < a.RowCount; r++)
            {
                if (r % 50_000 == 0) ct.ThrowIfCancellationRequested();
                var k = Key(a, r, keyA, spec);
                if (k == null) { blankKeysA++; continue; }
                seenA[k] = seenA.TryGetValue(k, out int n) ? n + 1 : 1;
                var row = new ReconRow
                {
                    Keys = Pick(a, r, keyA),
                    ValuesA = Pick(a, r, cmpA),
                    ValuesB = new object[compare.Count],
                    Differs = new bool[compare.Count],
                    Differences = new double?[compare.Count],
                    ShowA = Pick(a, r, showA),
                    ShowB = new object[show.Count],
                    Group = groupA >= 0 ? GroupKey(a.Rows[r, groupA], spec) : null,
                    RowA = a.SheetRow(r)
                };
                if (index.TryGetValue(k, out var q) && q.Count > 0)
                {
                    int j = q.Dequeue();
                    usedB[j] = true;
                    row.RowB = b.SheetRow(j);
                    row.ShowB = Pick(b, j, showB);
                    for (int i = 0; i < compare.Count; i++)
                    {
                        object va = a.Rows[r, cmpA[i]], vb = b.Rows[j, cmpB[i]];
                        row.ValuesB[i] = vb;
                        var col = result.Columns[i];
                        col.Compared++;
                        bool same;
                        switch (kinds[i])
                        {
                            case Kind.Number:
                                double? na = Number(va, spec), nb = Number(vb, spec);
                                if (na.HasValue || nb.HasValue)
                                {
                                    double diff = Math.Round(Diff(na ?? 0, nb ?? 0, spec.Signs), 10);
                                    row.Differences[i] = diff;
                                    col.MatchedRecordsDifference += diff;
                                    same = na.HasValue && nb.HasValue && Math.Abs(diff) <= spec.Tolerance + 1e-9;
                                }
                                else same = true;
                                break;
                            case Kind.Date:
                                double? da = DateValue(va, spec), db = DateValue(vb, spec);
                                same = da.HasValue && db.HasValue ? Math.Abs(da.Value - db.Value) < 1e-6 : da.HasValue == db.HasValue && Norm(va, spec) == Norm(vb, spec);
                                break;
                            default:
                                same = Norm(va, spec) == Norm(vb, spec);
                                break;
                        }
                        row.Differs[i] = !same;
                        if (same) col.Matched++; else col.Mismatched++;
                    }
                    row.Status = row.Differs.Any(d => d) ? ReconStatus.Mismatched : ReconStatus.Matched;
                }
                else row.Status = ReconStatus.OnlyInA;
                result.Rows.Add(row);
            }
            for (int j = 0; j < b.RowCount; j++)
            {
                if (usedB[j] || Key(b, j, keyB, spec) == null) continue;
                result.Rows.Add(new ReconRow
                {
                    Status = ReconStatus.OnlyInB,
                    Keys = Pick(b, j, keyB),
                    ValuesA = new object[compare.Count],
                    ValuesB = Pick(b, j, cmpB),
                    Differs = new bool[compare.Count],
                    Differences = new double?[compare.Count],
                    ShowA = new object[show.Count],
                    ShowB = Pick(b, j, showB),
                    Group = groupB >= 0 ? GroupKey(b.Rows[j, groupB], spec) : null,
                    RowB = b.SheetRow(j)
                });
            }

            // Column totals over every row of each table; the difference follows the sign rule.
            foreach (int i in result.NumericColumns)
            {
                double ta = 0, tb = 0, absA = 0, absB = 0;
                for (int r = 0; r < a.RowCount; r++) { double v = Number(a.Rows[r, cmpA[i]], spec) ?? 0; ta += v; absA += Math.Abs(v); }
                for (int r = 0; r < b.RowCount; r++) { double v = Number(b.Rows[r, cmpB[i]], spec) ?? 0; tb += v; absB += Math.Abs(v); }
                var col = result.Columns[i];
                col.TotalA = Math.Round(ta, 10);
                col.TotalB = Math.Round(tb, 10);
                col.Difference = Math.Round(spec.Signs == ReconSignMode.IgnoreSign ? absA - absB : Diff(ta, tb, spec.Signs), 10);
                col.MatchedRecordsDifference = Math.Round(col.MatchedRecordsDifference, 10);
            }

            if (spec.GroupBy != null) BuildGroups(a, b, spec, cmpA, cmpB, groupA, groupB, result);

            // Problems first, original order kept within each status (OrderBy is stable).
            var ordered = result.Rows.OrderBy(r => (int)r.Status).ToList();
            result.Rows.Clear();
            result.Rows.AddRange(ordered);

            if (spec.IsFiltered)
                result.Warnings.Insert(0, $"Only {spec.FilterColumn.A} = {string.Join(", ", spec.FilterValues.Take(10))}{(spec.FilterValues.Count > 10 ? ", ..." : string.Empty)} was reconciled: {a.RowCount:N0} of {allA:N0} rows in {spec.NameA}, {b.RowCount:N0} of {allB:N0} in {spec.NameB}.");
            int duplicateKeysA = seenA.Count(kv => kv.Value > 1);
            if (duplicateKeysA > 0) result.Warnings.Add($"{duplicateKeysA:N0} key value(s) appear more than once in {spec.NameA}; duplicates were paired in order of appearance. Add another key column if that is not right.");
            if (duplicateKeysB > 0) result.Warnings.Add($"{duplicateKeysB:N0} key value(s) appear more than once in {spec.NameB}; duplicates were paired in order of appearance.");
            if (blankKeysA + blankKeysB > 0) result.Warnings.Add($"{blankKeysA + blankKeysB:N0} row(s) with an empty key were skipped ({blankKeysA:N0} in {spec.NameA}, {blankKeysB:N0} in {spec.NameB}).");
            if (compare.Count == 0) result.Warnings.Add("No columns were chosen to compare, so only the presence of each record was checked.");
            for (int i = 0; i < compare.Count; i++)
                if (kinds[i] == Kind.Text && (IsNumeric(a, cmpA[i], spec) != IsNumeric(b, cmpB[i], spec)))
                    result.Warnings.Add($"{compare[i].Label} holds numbers in one sheet and text in the other, so it was compared as text.");
            if (spec.Signs == ReconSignMode.Same)
            {
                // Hint when most differences are the same amount with the opposite sign (debit/credit data).
                foreach (int i in result.NumericColumns)
                {
                    int differing = 0, opposite = 0;
                    foreach (var row in result.Rows)
                    {
                        if (row.Status != ReconStatus.Mismatched || !row.Differs[i]) continue;
                        differing++;
                        double? na = Number(row.ValuesA[i], spec), nb = Number(row.ValuesB[i], spec);
                        if (na.HasValue && nb.HasValue && Math.Abs(na.Value + nb.Value) <= spec.Tolerance + 1e-9) opposite++;
                    }
                    if (differing >= 3 && opposite * 2 >= differing)
                        result.Warnings.Add($"{opposite:N0} of the {differing:N0} {compare[i].Label} differences are the same amount with the opposite sign (e.g. -604.65 and 604.65). If sheet B records amounts with the opposite sign, choose \"Opposite signs\" under Matching rules.");
                }
            }
            return result;
        }

        /// <summary>Record/total difference under the sign rule: A - B, A + B (opposite signs) or |A| - |B|.</summary>
        private static double Diff(double a, double b, ReconSignMode mode) => mode switch
        {
            ReconSignMode.Opposite => a + b,
            ReconSignMode.IgnoreSign => Math.Abs(a) - Math.Abs(b),
            _ => a - b
        };

        private static string GroupKey(object v, ReconSpec spec)
        {
            string key = Norm(v, spec);
            return key.Length == 0 ? "(blank)" : key;
        }

        private static void BuildGroups(SourceTable a, SourceTable b, ReconSpec spec, int[] cmpA, int[] cmpB, int ga, int gb, ReconResult result)
        {
            var numeric = result.NumericColumns;
            var groups = new Dictionary<string, ReconGroupSummary>(StringComparer.Ordinal);
            var absA = new Dictionary<string, double[]>(StringComparer.Ordinal);
            var absB = new Dictionary<string, double[]>(StringComparer.Ordinal);
            ReconGroupSummary Get(object v, out string key)
            {
                key = GroupKey(v, spec);
                if (!groups.TryGetValue(key, out var g))
                {
                    groups[key] = g = new ReconGroupSummary { Group = key == "(blank)" ? key : Display(v), TotalsA = new double[numeric.Count], TotalsB = new double[numeric.Count], Differences = new double[numeric.Count] };
                    absA[key] = new double[numeric.Count];
                    absB[key] = new double[numeric.Count];
                }
                return g;
            }
            for (int r = 0; r < a.RowCount; r++)
            {
                var g = Get(a.Rows[r, ga], out var key);
                g.RowsA++;
                for (int k = 0; k < numeric.Count; k++) { double v = Number(a.Rows[r, cmpA[numeric[k]]], spec) ?? 0; g.TotalsA[k] += v; absA[key][k] += Math.Abs(v); }
            }
            for (int r = 0; r < b.RowCount; r++)
            {
                var g = Get(b.Rows[r, gb], out var key);
                g.RowsB++;
                for (int k = 0; k < numeric.Count; k++) { double v = Number(b.Rows[r, cmpB[numeric[k]]], spec) ?? 0; g.TotalsB[k] += v; absB[key][k] += Math.Abs(v); }
            }
            foreach (var row in result.Rows)
            {
                if (row.Group == null || !groups.TryGetValue(row.Group, out var g)) continue;
                switch (row.Status)
                {
                    case ReconStatus.Matched: g.Matched++; break;
                    case ReconStatus.Mismatched: g.Mismatched++; break;
                    case ReconStatus.OnlyInA: g.OnlyInA++; break;
                    default: g.OnlyInB++; break;
                }
            }
            foreach (var kv in groups)
            {
                var g = kv.Value;
                for (int k = 0; k < numeric.Count; k++)
                {
                    g.TotalsA[k] = Math.Round(g.TotalsA[k], 10);
                    g.TotalsB[k] = Math.Round(g.TotalsB[k], 10);
                    g.Differences[k] = Math.Round(spec.Signs == ReconSignMode.IgnoreSign ? absA[kv.Key][k] - absB[kv.Key][k] : Diff(g.TotalsA[k], g.TotalsB[k], spec.Signs), 10);
                }
            }
            result.Groups.AddRange(groups.Values.OrderBy(g => g.Group == "(blank)").ThenBy(g => g.Group, StringComparer.CurrentCultureIgnoreCase));
        }

        // ---- Column kinds and dates ---------------------------------------------------------------------

        private static Kind KindOf(SourceTable a, int ca, SourceTable b, int cb, ReconSpec spec)
        {
            bool dateA = IsDateFormat(Format(a, ca)) || TextDates(a, ca), dateB = IsDateFormat(Format(b, cb)) || TextDates(b, cb);
            if ((dateA || dateB) && DateCompatible(a, ca) && DateCompatible(b, cb)) return Kind.Date;
            if (!dateA && !dateB && IsNumeric(a, ca, spec) && IsNumeric(b, cb, spec) && (HasNumber(a, ca, spec) || HasNumber(b, cb, spec))) return Kind.Number;
            return Kind.Text;
        }

        /// <summary>True when the column holds dates typed as text ("10/27/2026", "27-10-2026").</summary>
        private static bool TextDates(SourceTable t, int c)
        {
            int dates = 0;
            for (int r = 0; r < t.RowCount; r++)
            {
                var v = t.Rows[r, c];
                if (Blank(v)) continue;
                if (!(v is string s) || TryNumber(s, out _) || !TryDate(s, out _)) return false;
                dates++;
            }
            return dates > 0;
        }

        /// <summary>Every value is a date serial, a date typed as text, or blank.</summary>
        private static bool DateCompatible(SourceTable t, int c)
        {
            for (int r = 0; r < t.RowCount; r++)
            {
                var v = t.Rows[r, c];
                if (Blank(v) || v is double) continue;
                if (v is string s && TryDate(s, out _)) continue;
                return false;
            }
            return true;
        }

        private static readonly string[] DateFormats =
        {
            "dd-MM-yyyy", "d-M-yyyy", "dd/MM/yyyy", "d/M/yyyy", "dd.MM.yyyy", "yyyy-MM-dd", "yyyy/MM/dd",
            "dd-MMM-yyyy", "d-MMM-yyyy", "dd-MMM-yy", "d-MMM-yy", "dd MMM yyyy", "d MMM yyyy", "MMM d, yyyy",
            "MM/dd/yyyy", "M/d/yyyy", "yyyy-MM-dd HH:mm:ss", "dd-MM-yyyy HH:mm", "M/d/yyyy h:mm:ss tt"
        };

        private static bool TryDate(string s, out DateTime d)
        {
            var t = s.Trim();
            d = default;
            if (t.Length < 6 || !char.IsLetterOrDigit(t[0])) return false;
            return DateTime.TryParse(t, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out d)
                || DateTime.TryParseExact(t, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out d);
        }

        /// <summary>Excel date serial (whole days) of a date cell or a date typed as text; null for anything else.</summary>
        public static double? DateSerial(object v) => v switch
        {
            double d when d > 0 && d < 2958466 => Math.Floor(d + 1e-9),
            string s when !TryNumber(s, out _) && TryDate(s, out var dt) => dt.Date.ToOADate(),
            _ => null
        };

        /// <summary>A number, or a number stored as text ("1,250.50", "(300)", "₹ 99"); null for anything else.</summary>
        public static double? NumberValue(object v) => v switch
        {
            double d => d,
            string s when TryNumber(s, out double x) => x,
            _ => null
        };

        /// <summary>Excel date serial of a value (dates typed as text are converted), by day when DatesByDay.</summary>
        private static double? DateValue(object v, ReconSpec spec)
        {
            double? serial = v switch
            {
                double d => d,
                string s when TryDate(s, out var dt) => dt.ToOADate(),
                _ => null
            };
            return serial.HasValue && spec.DatesByDay ? Math.Floor(serial.Value + 1e-9) : serial;
        }

        private static SourceTable FilterRows(SourceTable t, int col, HashSet<string> wanted, ReconSpec spec)
        {
            var keep = new List<int>();
            for (int r = 0; r < t.RowCount; r++) if (wanted.Contains(GroupKey(t.Rows[r, col], spec))) keep.Add(r);
            return Subset(t, keep);
        }

        /// <summary>Copy of a table with only the given rows (0-based); worksheet row numbers are kept.</summary>
        public static SourceTable Subset(SourceTable t, IList<int> keep)
        {
            var copy = new SourceTable
            {
                Name = t.Name, Headers = t.Headers, NumberFormats = t.NumberFormats, FirstDataRow = t.FirstDataRow, SheetColumns = t.SheetColumns,
                Rows = new object[keep.Count, t.Headers.Length], SheetRows = keep.Select(t.SheetRow).ToArray()
            };
            for (int i = 0; i < keep.Count; i++)
                for (int c = 0; c < t.Headers.Length; c++) copy.Rows[i, c] = t.Rows[keep[i], c];
            return copy;
        }

        /// <summary>The rows of B whose key (spec.Keys, matched as the reconciliation matches) occurs in A.</summary>
        public static SourceTable KeepKeysOf(SourceTable b, SourceTable a, ReconSpec spec)
        {
            int[] ka = spec.Keys.Select(k => Column(a, k.A, spec.NameA)).ToArray();
            int[] kb = spec.Keys.Select(k => Column(b, k.B ?? k.A, spec.NameB)).ToArray();
            var keys = new HashSet<string>(StringComparer.Ordinal);
            for (int r = 0; r < a.RowCount; r++) { var k = Key(a, r, ka, spec); if (k != null) keys.Add(k); }
            var keep = new List<int>();
            for (int r = 0; r < b.RowCount; r++) { var k = Key(b, r, kb, spec); if (k != null && keys.Contains(k)) keep.Add(r); }
            return Subset(b, keep);
        }

        /// <summary>One distinct item of a column with how often it occurs in sheet A and in sheet B.</summary>
        public sealed class ItemCount
        {
            public string Value { get; set; }
            public int CountA { get; set; }
            public int CountB { get; set; }
        }

        /// <summary>Distinct values of a column in both sheets (matched the way the reconciliation matches text), most frequent first.</summary>
        public static List<ItemCount> DistinctItems(SourceTable a, string columnA, SourceTable b, string columnB, ReconSpec spec)
        {
            var items = new Dictionary<string, ItemCount>(StringComparer.Ordinal);
            void Count(SourceTable t, string column, bool isA)
            {
                if (t == null || column == null) return;
                int c = Array.FindIndex(t.Headers, h => Same(h, column));
                if (c < 0) return;
                for (int r = 0; r < t.RowCount; r++)
                {
                    var v = t.Rows[r, c];
                    string key = GroupKey(v, spec);
                    if (!items.TryGetValue(key, out var item)) items[key] = item = new ItemCount { Value = key == "(blank)" ? key : Display(v) };
                    if (isA) item.CountA++; else item.CountB++;
                }
            }
            Count(a, columnA, true);
            Count(b, columnB, false);
            return items.Values.OrderByDescending(i => i.CountA + i.CountB).ThenBy(i => i.Value, StringComparer.CurrentCultureIgnoreCase).ToList();
        }

        // ---- Suggestions for the UI ------------------------------------------------------------------

        /// <summary>Pairs each column of A with the column of B that has the same name (ignoring case, spaces and punctuation).</summary>
        public static List<ColumnPair> SuggestPairs(IReadOnlyList<string> headersA, IReadOnlyList<string> headersB)
        {
            var byName = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var h in headersB) { var n = Simplify(h); if (n.Length > 0 && !byName.ContainsKey(n)) byName[n] = h; }
            var pairs = headersA.Select(h => new ColumnPair { A = h, B = byName.TryGetValue(Simplify(h), out var m) ? m : null }).ToList();

            // Second pass: abbreviations ("Inv No" = "Invoice Number", "Amt" = "Amount", "Txn Dt" = "Transaction Date").
            var used = new HashSet<string>(pairs.Where(p => p.B != null).Select(p => p.B), StringComparer.OrdinalIgnoreCase);
            foreach (var p in pairs.Where(p => p.B == null && !string.IsNullOrWhiteSpace(p.A)))
            {
                var match = headersB.Where(h => !string.IsNullOrWhiteSpace(h) && !used.Contains(h) && Abbreviates(p.A, h)).ToList();
                if (match.Count == 1) { p.B = match[0]; used.Add(match[0]); }
            }
            return pairs;
        }

        private static readonly Dictionary<string, string> Synonyms = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["no"] = "number", ["num"] = "number", ["nbr"] = "number", ["nr"] = "number",
            ["amt"] = "amount", ["qty"] = "quantity", ["dt"] = "date", ["txn"] = "transaction", ["trx"] = "transaction",
            ["desc"] = "description", ["cust"] = "customer", ["acct"] = "account", ["acc"] = "account", ["ref"] = "reference",
            ["inv"] = "invoice", ["chq"] = "cheque", ["dept"] = "department", ["emp"] = "employee"
        };

        private static bool Abbreviates(string x, string y)
        {
            string Canon(string w) => Synonyms.TryGetValue(w, out var s) ? s : w;
            var a = Words(x).Select(Canon).ToList();
            var b = Words(y).Select(Canon).ToList();
            if (a.Count == 0 || a.Count != b.Count) return false;
            for (int i = 0; i < a.Count; i++)
            {
                string s = a[i].Length <= b[i].Length ? a[i] : b[i], l = a[i].Length <= b[i].Length ? b[i] : a[i];
                if (!(s == l || s.Length >= 3 && l.StartsWith(s, StringComparison.Ordinal))) return false;
            }
            return true;
        }

        private static readonly string[] KeyHints = { "id", "no", "num", "number", "code", "ref", "reference", "invoice", "inv", "bill", "voucher", "txn", "transaction", "account", "acc", "receipt", "order", "doc", "utr", "cheque", "chq" };

        /// <summary>Best guess for the key: a paired column named like an identifier whose values are unique in A.</summary>
        public static string SuggestKey(SourceTable a, IEnumerable<ColumnPair> pairs)
        {
            var candidates = pairs.Where(p => p.B != null).ToList();
            double Uniqueness(string col)
            {
                int c = Array.FindIndex(a.Headers, h => Same(h, col));
                if (c < 0 || a.RowCount == 0) return 0;
                int n = Math.Min(a.RowCount, 50_000);
                var set = new HashSet<string>(StringComparer.Ordinal);
                int filled = 0;
                for (int r = 0; r < n; r++)
                {
                    var v = a.Rows[r, c];
                    if (v == null || v is string s && s.Trim().Length == 0) continue;
                    filled++;
                    set.Add(Convert.ToString(v, CultureInfo.InvariantCulture).Trim().ToUpperInvariant());
                }
                return filled == 0 ? 0 : (double)set.Count / n;
            }
            bool Hinted(string h) => Words(h).Any(w => KeyHints.Contains(w));
            return candidates.Where(p => Hinted(p.A)).OrderByDescending(p => Uniqueness(p.A)).FirstOrDefault(p => Uniqueness(p.A) >= 0.9)?.A
                ?? candidates.FirstOrDefault(p => Uniqueness(p.A) >= 0.99)?.A
                ?? candidates.Where(p => Hinted(p.A)).Select(p => p.A).FirstOrDefault()
                ?? candidates.Select(p => p.A).FirstOrDefault();
        }

        /// <summary>True when every non-blank value of the column is a number (or numeric text, if allowed).</summary>
        public static bool IsNumericColumn(SourceTable t, string column, ReconSpec spec)
        {
            int c = Array.FindIndex(t.Headers, h => Same(h, column));
            return c >= 0 && !IsDateFormat(Format(t, c)) && IsNumeric(t, c, spec) && HasNumber(t, c, spec);
        }

        /// <summary>True for Excel number formats that display dates or times (dates are compared exactly, not totalled).</summary>
        public static bool IsDateColumn(SourceTable t, string column)
        {
            int c = Array.FindIndex(t.Headers, h => Same(h, column));
            return c >= 0 && (IsDateFormat(Format(t, c)) || TextDates(t, c));
        }

        private static bool IsDateFormat(string f)
        {
            if (string.IsNullOrEmpty(f) || f == "General" || f == "@") return false;
            var s = System.Text.RegularExpressions.Regex.Replace(f, @"""[^""]*""|\[[^\]]*\]|\\.", string.Empty).ToLowerInvariant();
            return s.IndexOfAny(new[] { 'd', 'y', 'm', 'h' }) >= 0 && s.IndexOfAny(new[] { '0', '#' }) < 0;
        }

        // ---- Value handling ----------------------------------------------------------------------------

        private static int Column(SourceTable t, string name, string tableName)
        {
            int c = Array.FindIndex(t.Headers, h => Same(h, name));
            if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {tableName}.");
            return c;
        }

        private static string Format(SourceTable t, int c) => t.NumberFormats != null && c < t.NumberFormats.Length ? t.NumberFormats[c] : null;

        private static bool Same(string x, string y) => string.Equals(x?.Trim(), y?.Trim(), StringComparison.OrdinalIgnoreCase);

        private static string Simplify(string h) => new string((h ?? string.Empty).Where(char.IsLetterOrDigit).Select(char.ToLowerInvariant).ToArray());

        private static IEnumerable<string> Words(string h)
        {
            var sb = new StringBuilder();
            var words = new List<string>();
            foreach (char ch in h ?? string.Empty)
            {
                if (char.IsLetterOrDigit(ch)) { if (sb.Length > 0 && char.IsUpper(ch) && char.IsLower(sb[sb.Length - 1])) { words.Add(sb.ToString()); sb.Clear(); } sb.Append(ch); }
                else if (sb.Length > 0) { words.Add(sb.ToString()); sb.Clear(); }
            }
            if (sb.Length > 0) words.Add(sb.ToString());
            return words.Select(w => w.ToLowerInvariant());
        }

        private static bool Blank(object v) => v == null || v is string s && s.Trim().Length == 0;

        private static bool IsNumeric(SourceTable t, int c, ReconSpec spec)
        {
            for (int r = 0; r < t.RowCount; r++)
            {
                var v = t.Rows[r, c];
                if (Blank(v)) continue;
                if (v is double) continue;
                if (v is string s && spec.NumbersStoredAsText && TryNumber(s, out _)) continue;
                return false;
            }
            return true;
        }

        private static bool HasNumber(SourceTable t, int c, ReconSpec spec)
        {
            for (int r = 0; r < t.RowCount; r++) if (!Blank(t.Rows[r, c])) return true;
            return false;
        }

        private static double? Number(object v, ReconSpec spec)
        {
            switch (v)
            {
                case double d: return d;
                case string s when spec.NumbersStoredAsText && TryNumber(s, out double x): return x;
                default: return Blank(v) && spec.BlankAsZero ? 0 : (double?)null;
            }
        }

        private static bool TryNumber(string s, out double d)
        {
            var t = s.Trim();
            bool negative = t.Length > 2 && t[0] == '(' && t[t.Length - 1] == ')';
            if (negative) t = t.Substring(1, t.Length - 2);
            if (t.Length > 0 && (t[0] == '₹' || t[0] == '$' || t[0] == '€' || t[0] == '£')) t = t.Substring(1).Trim();
            if (t.Length == 0 || !(char.IsDigit(t[0]) || t[0] == '-' || t[0] == '+' || t[0] == '.')) { d = 0; return false; }
            if (!double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out d)) return false;
            if (negative) d = -d;
            return true;
        }

        /// <summary>Canonical form of a value for comparing keys and text columns.</summary>
        private static string Norm(object v, ReconSpec spec)
        {
            switch (v)
            {
                case null: return string.Empty;
                case double d: return NumberText(d);
                case bool b: return b ? "TRUE" : "FALSE";
                case int code: return "#ERR" + code.ToString(CultureInfo.InvariantCulture);
                case string s:
                    var t = spec.TrimSpaces ? CollapseSpaces(s) : s;
                    if (spec.NumbersStoredAsText && TryNumber(t, out double x)) return NumberText(x);
                    return spec.IgnoreCase ? t.ToUpperInvariant() : t;
                default: return Convert.ToString(v, CultureInfo.InvariantCulture);
            }
        }

        private static string NumberText(double d)
        {
            double r = Math.Round(d, 9);
            return r == Math.Floor(r) && Math.Abs(r) < 1e15 ? ((long)r).ToString(CultureInfo.InvariantCulture) : r.ToString("R", CultureInfo.InvariantCulture);
        }

        private static string CollapseSpaces(string s)
        {
            var sb = new StringBuilder(s.Length);
            bool space = false;
            foreach (char ch in s.Trim())
            {
                if (char.IsWhiteSpace(ch)) { if (!space) sb.Append(' '); space = true; }
                else { sb.Append(ch); space = false; }
            }
            return sb.ToString();
        }

        private static string Key(SourceTable t, int r, int[] cols, ReconSpec spec)
        {
            if (cols.Length == 1)
            {
                var k = Norm(t.Rows[r, cols[0]], spec);
                return k.Length == 0 ? null : k;
            }
            var parts = cols.Select(c => Norm(t.Rows[r, c], spec)).ToArray();
            return parts.All(p => p.Length == 0) ? null : string.Join(KeySeparator.ToString(), parts);
        }

        private static string Display(object v) => v is double d ? NumberText(d) : Convert.ToString(v, CultureInfo.CurrentCulture)?.Trim() ?? string.Empty;
    }
}
