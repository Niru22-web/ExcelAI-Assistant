using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Bank reconciliation without a common key: entries of two sheets (bank statement and ledger) are matched by
    /// reference (UTR / cheque no., also found inside the other side's narration), then by equal amount on the same
    /// date, then by equal amount within a few days, then one entry against 2-4 entries of the other side whose total
    /// equals it (split payments). Everything left over is unmatched. The sheets are only read.
    /// </summary>
    public static class BankMatcher
    {
        private static readonly Regex Token = new Regex(@"[A-Z0-9]+", RegexOptions.Compiled);

        public static BankMatchResult Match(SourceTable a, SourceTable b, BankMatchSpec spec, CancellationToken ct = default)
        {
            if (a == null || b == null) throw new UserFacingException("Choose both sheets.");
            spec.DateWindow = Math.Max(0, Math.Min(spec.DateWindow, 365));
            spec.MaxGroup = Math.Max(1, Math.Min(spec.MaxGroup, 4));
            spec.Tolerance = Math.Max(0, spec.Tolerance);
            var result = new BankMatchResult { Spec = spec };
            result.A.AddRange(Entries(a, spec.A, true, spec, spec.NameA, out int skipA));
            result.B.AddRange(Entries(b, spec.B, false, spec, spec.NameB, out int skipB));
            result.RowsSkippedA = skipA;
            result.RowsSkippedB = skipB;
            int id = 0;

            // 1. References (UTR, cheque no.): column to column, or found inside the other side's narration.
            if (spec.UseReferences && (spec.A.RefColumn != null || spec.B.RefColumn != null))
            {
                var tokensA = Tokens(result.A);
                var tokensB = Tokens(result.B);
                var refB = Index(result.B.Where(e => e.Ref != null), e => e.Ref);
                foreach (var e in result.A.Where(e => e.Ref != null))
                {
                    ct.ThrowIfCancellationRequested();
                    var exact = refB.TryGetValue(e.Ref, out var l1) ? l1.Where(x => !x.Matched).ToList() : new List<BankEntry>();
                    var inText = tokensB.TryGetValue(e.Ref, out var l2) ? l2.Where(x => !x.Matched && !exact.Contains(x)).ToList() : new List<BankEntry>();
                    if (MatchByReference(e, exact, inText, spec, ref id)) continue;
                }
                foreach (var e in result.B.Where(e => e.Ref != null && !e.Matched))
                {
                    var inText = tokensA.TryGetValue(e.Ref, out var l) ? l.Where(x => !x.Matched).ToList() : new List<BankEntry>();
                    MatchByReference(e, new List<BankEntry>(), inText, spec, ref id);
                }
            }

            // 2. Equal amount on the same date, then 3. within the date window (nearest date first).
            var byKey = result.B.Where(e => e.Date.HasValue).OrderBy(e => e.Key).ToList();
            var keys = byKey.Select(e => e.Key).ToArray();
            var ordered = result.A.Where(e => e.Date.HasValue).OrderBy(e => e.Date).ThenBy(e => e.Index).ToList();
            foreach (int pass in new[] { 0, 1 })
            {
                foreach (var e in ordered)
                {
                    if (e.Matched) continue;
                    ct.ThrowIfCancellationRequested();
                    BankEntry best = null;
                    int bestDiff = int.MaxValue;
                    int i = Lower(keys, e.Key - spec.Tolerance - 1e-9);
                    for (; i < keys.Length && keys[i] <= e.Key + spec.Tolerance + 1e-9; i++)
                    {
                        var o = byKey[i];
                        if (o.Matched) continue;
                        int diff = (int)Math.Abs(Math.Round(o.Date.Value - e.Date.Value));
                        if (pass == 0 ? diff != 0 : diff > spec.DateWindow) continue;
                        if (diff < bestDiff || diff == bestDiff && o.Index < best.Index) { best = o; bestDiff = diff; }
                    }
                    if (best != null) Pair(e, new[] { best }, pass == 0 ? BankMatchRule.SameDate : BankMatchRule.NearDate, ref id);
                }
            }

            // 4. Split payments: one entry = 2..MaxGroup entries of the other sheet within the date window.
            if (spec.MaxGroup >= 2)
            {
                Splits(result.A, result.B, spec, ref id, ct);
                Splits(result.B, result.A, spec, ref id, ct);
            }
            result.Matches = id;

            int noDateA = result.A.Count(e => !e.Date.HasValue && !e.Matched), noDateB = result.B.Count(e => !e.Date.HasValue && !e.Matched);
            if (noDateA + noDateB > 0) result.Warnings.Add($"{noDateA + noDateB:N0} entr(ies) have no valid date and could only be matched by reference.");
            if (skipA + skipB > 0) result.Warnings.Add($"{skipA:N0} row(s) of {spec.NameA} and {skipB:N0} of {spec.NameB} have no amount (e.g. balance or title lines) and were left out.");
            var suggested = SuggestSigns(result.A.Select(x => x.Amount), result.B.Select(x => x.Amount));
            if (suggested != spec.Signs && result.Matches * 3 < Math.Min(result.A.Count, result.B.Count))
                result.Warnings.Add(suggested == ReconSignMode.Opposite
                    ? $"Few entries matched. Most amounts of {spec.NameB} appear in {spec.NameA} with the opposite sign: try 'Opposite signs'."
                    : suggested == ReconSignMode.Same ? $"Few entries matched. Most amounts appear in both sheets with the same sign: try 'Same sign'." : "Few entries matched. Try 'Ignore sign'.");
            return result;
        }

        private static bool MatchByReference(BankEntry e, List<BankEntry> exact, List<BankEntry> inText, BankMatchSpec spec, ref int id)
        {
            bool Same(BankEntry o) => Math.Abs(o.Key - e.Key) <= spec.Tolerance + 1e-9;
            int Diff(BankEntry o) => e.Date.HasValue && o.Date.HasValue ? (int)Math.Abs(Math.Round(o.Date.Value - e.Date.Value)) : 0;
            var equal = exact.Concat(inText).Where(Same).OrderBy(Diff).ThenBy(o => o.Index).FirstOrDefault();
            if (equal != null) { Pair(e, new[] { equal }, BankMatchRule.Reference, ref id); return true; }
            // Same reference in both reference columns but a different amount: paired so the difference is visible.
            if (exact.Count == 1) { Pair(e, new[] { exact[0] }, BankMatchRule.AmountDiffers, ref id); return true; }
            return false;
        }

        private static void Pair(BankEntry e, IList<BankEntry> others, BankMatchRule rule, ref int id)
        {
            id++;
            e.MatchId = id; e.Rule = rule;
            foreach (var o in others)
            {
                o.MatchId = id; o.Rule = rule;
                int? diff = e.Date.HasValue && o.Date.HasValue ? (int?)(int)Math.Round(o.Date.Value - e.Date.Value) : null;
                o.DayDiff = diff;
                if (others.Count == 1) e.DayDiff = diff.HasValue ? -diff : null;
            }
            if (others.Count > 1) e.DayDiff = others.Where(o => o.DayDiff.HasValue).Select(o => -o.DayDiff.Value).OrderBy(Math.Abs).LastOrDefault();
        }

        private static void Splits(List<BankEntry> singles, List<BankEntry> others, BankMatchSpec spec, ref int id, CancellationToken ct)
        {
            var pool = others.Where(o => !o.Matched && o.Date.HasValue).OrderBy(o => o.Date).ToList();
            foreach (var s in singles.Where(x => !x.Matched && x.Date.HasValue).OrderBy(x => x.Date).ThenBy(x => x.Index))
            {
                ct.ThrowIfCancellationRequested();
                var cands = pool.Where(o => !o.Matched && Math.Abs(o.Date.Value - s.Date.Value) <= spec.DateWindow + 1e-9
                                            && Math.Sign(o.Key) == Math.Sign(s.Key) && Math.Abs(o.Key) < Math.Abs(s.Key) + spec.Tolerance)
                    .OrderBy(o => Math.Abs(o.Date.Value - s.Date.Value)).ThenBy(o => o.Index).Take(20).ToList();
                if (cands.Count < 2) continue;
                List<BankEntry> best = null;
                double bestCost = double.MaxValue;
                var pick = new List<BankEntry>();
                void Search(int start, double sum)
                {
                    if (pick.Count >= 2 && Math.Abs(sum - s.Key) <= spec.Tolerance + 1e-9)
                    {
                        double cost = pick.Count * 1000 + pick.Sum(o => Math.Abs(o.Date.Value - s.Date.Value));
                        if (cost < bestCost) { bestCost = cost; best = pick.ToList(); }
                    }
                    if (pick.Count == spec.MaxGroup) return;
                    for (int i = start; i < cands.Count; i++)
                    {
                        pick.Add(cands[i]);
                        Search(i + 1, sum + cands[i].Key);
                        pick.RemoveAt(pick.Count - 1);
                    }
                }
                Search(0, 0);
                if (best != null) Pair(s, best, BankMatchRule.Split, ref id);
            }
        }

        private static int Lower(double[] keys, double value)
        {
            int lo = 0, hi = keys.Length;
            while (lo < hi) { int mid = (lo + hi) / 2; if (keys[mid] < value) lo = mid + 1; else hi = mid; }
            return lo;
        }

        private static Dictionary<string, List<BankEntry>> Index(IEnumerable<BankEntry> entries, Func<BankEntry, string> key)
        {
            var d = new Dictionary<string, List<BankEntry>>(StringComparer.Ordinal);
            foreach (var e in entries)
            {
                var k = key(e);
                if (!d.TryGetValue(k, out var l)) d[k] = l = new List<BankEntry>();
                l.Add(e);
            }
            return d;
        }

        /// <summary>Reference-like words of each narration (letters/digits with at least one digit, 4+ characters).</summary>
        private static Dictionary<string, List<BankEntry>> Tokens(List<BankEntry> entries)
        {
            var d = new Dictionary<string, List<BankEntry>>(StringComparer.Ordinal);
            foreach (var e in entries)
            {
                if (string.IsNullOrEmpty(e.Text)) continue;
                foreach (Match m in Token.Matches(e.Text.ToUpperInvariant()))
                {
                    var t = NormalizeRef(m.Value);
                    if (t == null) continue;
                    if (!d.TryGetValue(t, out var l)) d[t] = l = new List<BankEntry>();
                    if (!l.Contains(e)) l.Add(e);
                }
            }
            return d;
        }

        /// <summary>Upper case, letters and digits only, leading zeros removed (cheque "001234" = "1234"); null when it cannot be a reference.</summary>
        public static string NormalizeRef(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            var t = new string(s.ToUpperInvariant().Where(char.IsLetterOrDigit).ToArray()).TrimStart('0');
            return t.Length >= 4 && t.Any(char.IsDigit) ? t : null;
        }

        private static List<BankEntry> Entries(SourceTable t, BankSide side, bool isA, BankMatchSpec spec, string name, out int skipped)
        {
            skipped = 0;
            int Col(string h, string what, bool required)
            {
                if (string.IsNullOrWhiteSpace(h)) { if (required) throw new UserFacingException($"Choose the {what} column of {name}."); return -1; }
                int c = Array.FindIndex(t.Headers, x => string.Equals(x?.Trim(), h.Trim(), StringComparison.OrdinalIgnoreCase));
                if (c < 0) throw new UserFacingException($"The column \"{h}\" was not found in {name}.");
                return c;
            }
            int dateCol = Col(side.DateColumn, "date", true);
            int amtCol = side.UsesDebitCredit ? -1 : Col(side.AmountColumn, "amount (or debit / credit)", true);
            int drCol = side.UsesDebitCredit ? Col(side.DebitColumn, "debit", false) : -1;
            int crCol = side.UsesDebitCredit ? Col(side.CreditColumn, "credit", false) : -1;
            int refCol = Col(side.RefColumn, "reference", false);
            int textCol = Col(side.TextColumn, "narration", false);
            var list = new List<BankEntry>();
            for (int r = 0; r < t.RowCount; r++)
            {
                double? amount;
                if (amtCol >= 0) amount = Reconciler.NumberValue(t.Rows[r, amtCol]);
                else
                {
                    double? dr = drCol >= 0 ? Reconciler.NumberValue(t.Rows[r, drCol]) : null, cr = crCol >= 0 ? Reconciler.NumberValue(t.Rows[r, crCol]) : null;
                    amount = dr.HasValue || cr.HasValue ? (cr ?? 0) - (dr ?? 0) : (double?)null;
                }
                if (!amount.HasValue || Math.Abs(amount.Value) < 0.000001) { skipped++; continue; }
                double a = Math.Round(amount.Value, 6);
                double key = spec.Signs == ReconSignMode.IgnoreSign ? Math.Abs(a) : isA || spec.Signs == ReconSignMode.Same ? a : -a;
                var refValue = refCol >= 0 ? t.Rows[r, refCol] : null;
                list.Add(new BankEntry
                {
                    IsA = isA, Index = r, SheetRow = t.SheetRow(r), Date = Reconciler.DateSerial(t.Rows[r, dateCol]), Amount = a, Key = key,
                    Ref = refCol >= 0 ? NormalizeRef(TextExtractor.CellText(refValue)) : null, RefDisplay = refValue is int ? null : refValue,
                    Text = textCol >= 0 ? TextExtractor.CellText(t.Rows[r, textCol]) : null
                });
            }
            return list;
        }

        /// <summary>Which sign convention makes most amounts of the two sheets meet.</summary>
        public static ReconSignMode SuggestSigns(IEnumerable<double> a, IEnumerable<double> b)
        {
            long Cents(double v) => (long)Math.Round(v * 100);
            var setB = new HashSet<long>(b.Select(Cents));
            var listA = a.Select(Cents).ToList();
            int same = listA.Count(x => setB.Contains(x)), opposite = listA.Count(x => setB.Contains(-x));
            var absB = new HashSet<long>(setB.Select(Math.Abs));
            int abs = listA.Count(x => absB.Contains(Math.Abs(x)));
            if (same >= opposite && same * 10 >= abs * 8) return ReconSignMode.Same;
            if (opposite > same && opposite * 10 >= abs * 8) return ReconSignMode.Opposite;
            return abs > 0 ? ReconSignMode.IgnoreSign : ReconSignMode.Same;
        }

        // ---- Column suggestions ----------------------------------------------------------------------------

        private static string Pick(SourceTable t, params string[] patterns)
        {
            foreach (var p in patterns)
            {
                var rx = new Regex(p, RegexOptions.IgnoreCase);
                var h = t.Headers.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x) && rx.IsMatch(x));
                if (h != null) return h;
            }
            return null;
        }

        public static BankSide Suggest(SourceTable t)
        {
            var side = new BankSide
            {
                DateColumn = Pick(t, @"value\s*date", @"txn\s*date|transaction\s*date|tran\s*date|posting\s*date|voucher\s*date|\bdate\b|\bdt\b") ?? AgingAnalyzer.SuggestDate(t).Column,
                DebitColumn = Pick(t, @"^\s*debit|withdrawal|\bdr\b|paid\s*out|payment"),
                CreditColumn = Pick(t, @"^\s*credit|deposit|\bcr\b|paid\s*in|receipt"),
                RefColumn = Pick(t, @"\butr\b|\brrn\b|ref(erence)?\s*(no|number)?|cheque|chq|instrument"),
                TextColumn = Pick(t, @"narration|description|particular|remark|details|memo")
            };
            if (side.DebitColumn == null || side.CreditColumn == null || side.DebitColumn == side.CreditColumn)
            {
                side.DebitColumn = side.CreditColumn = null;
                side.AmountColumn = Pick(t, @"^\s*amount\s*$|^\s*amt\s*$", @"amount|amt|value");
            }
            if (side.RefColumn != null && (side.RefColumn == side.TextColumn || side.RefColumn == side.DateColumn)) side.RefColumn = null;
            return side;
        }
    }
}
