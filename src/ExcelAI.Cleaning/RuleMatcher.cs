using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Picks the records of one sheet whose Description/Item matches item rules (Starts With, Contains, Exact Match,
    /// Ends With, optionally restricted by Entry By) and works out which of them are new for the target (Reco) sheet.
    /// Records already on the target sheet, records the user removed from it earlier (kept in a log) and repeated
    /// transactions are not added again, so the same rules can be run on every monthly upload.
    /// Pure C#: the caller reads the sheets and writes <see cref="RuleRecoResult.OutputRows"/>.
    /// </summary>
    public static class RuleMatcher
    {
        public const string RuleColumn = "Matched Rule";
        public const string EntryByTag = "Entry By";
        public const string SourceColumn = "Source";
        public const string AddedColumn = "Added On";
        private static readonly string[] ExtraColumns = { RuleColumn, EntryByTag, "Rule Entry By", SourceColumn, AddedColumn };

        /// <summary>
        /// Canonical text for matching: case-insensitive, extra/odd spaces removed, dash variants unified and spaces
        /// around dashes ignored ("Credit -Billing" = "Credit - Billing").
        /// </summary>
        public static string Normalize(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            var sb = new StringBuilder(s.Length);
            bool space = false;
            foreach (char raw in s)
            {
                char ch = raw;
                if (ch == ' ' || ch == ' ' || ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n') ch = ' ';
                if (ch >= '‐' && ch <= '―' || ch == '−' || ch == '﹣' || ch == '－') ch = '-';
                if (ch == '​' || ch == '﻿') continue;
                if (char.IsWhiteSpace(ch)) { if (!space && sb.Length > 0) sb.Append(' '); space = true; continue; }
                if (ch == '-' && space && sb.Length > 0 && sb[sb.Length - 1] == ' ') sb.Length--;
                sb.Append(ch);
                space = ch == '-'; // swallow spaces after a dash
            }
            while (sb.Length > 0 && sb[sb.Length - 1] == ' ') sb.Length--;
            return sb.ToString().ToUpperInvariant();
        }

        public static bool IsMatch(string normalizedText, string normalizedPattern, RuleMatchType type) => type switch
        {
            RuleMatchType.Contains => normalizedText.IndexOf(normalizedPattern, StringComparison.Ordinal) >= 0,
            RuleMatchType.ExactMatch => string.Equals(normalizedText, normalizedPattern, StringComparison.Ordinal),
            RuleMatchType.EndsWith => normalizedText.EndsWith(normalizedPattern, StringComparison.Ordinal),
            _ => normalizedText.StartsWith(normalizedPattern, StringComparison.Ordinal)
        };

        /// <summary>Index of the first active rule the record satisfies, or -1.</summary>
        public static int FirstMatchingRule(IReadOnlyList<MatchRule> rules, string item, string entryBy, bool checkEntryBy)
        {
            string text = Normalize(item);
            string who = Normalize(entryBy);
            for (int i = 0; i < rules.Count; i++)
            {
                var rule = rules[i];
                if (!rule.Active || string.IsNullOrWhiteSpace(rule.Pattern)) continue;
                if (!IsMatch(text, Normalize(rule.Pattern), rule.Match)) continue;
                if (checkEntryBy && !string.IsNullOrWhiteSpace(rule.EntryBy) &&
                    !rule.EntryBy.Split(new[] { ',', ';', '|' }, StringSplitOptions.RemoveEmptyEntries).Any(e => Normalize(e) == who))
                    continue;
                return i;
            }
            return -1;
        }

        /// <summary>
        /// Rows (0-based) whose item matches an active rule; the Entry By is checked when the column is given.
        /// perRule (optional, one slot per rule) receives how many rows each rule picked.
        /// </summary>
        public static List<int> RowsMatching(SourceTable t, string itemColumn, string entryByColumn, IReadOnlyList<MatchRule> rules, int[] perRule = null)
        {
            int item = Find(t.Headers, itemColumn);
            if (item < 0) throw new UserFacingException($"The column \"{itemColumn}\" was not found in {t.Name}.");
            int entry = string.IsNullOrWhiteSpace(entryByColumn) ? -1 : Find(t.Headers, entryByColumn);
            if (!rules.Any(r => r.Active && !string.IsNullOrWhiteSpace(r.Pattern))) throw new UserFacingException("Add at least one active item rule, or untick Item rules.");
            var rows = new List<int>();
            for (int r = 0; r < t.RowCount; r++)
            {
                string text = Text(t.Rows[r, item]);
                if (text.Length == 0) continue;
                int rule = FirstMatchingRule(rules, text, entry >= 0 ? Text(t.Rows[r, entry]) : null, entry >= 0);
                if (rule < 0) continue;
                rows.Add(r);
                if (perRule != null && rule < perRule.Length) perRule[rule]++;
            }
            return rows;
        }

        /// <summary>
        /// Item rules combined with a two-sheet reconciliation: keeps the records of A picked by the rules, and of B either the
        /// records picked by the same rules (when B has the item column, itemB) or the records whose key matches a picked A record.
        /// perA / perB (optional) receive the per-rule counts. Returns a note for the result's warnings.
        /// </summary>
        public static string PickForReconcile(ref SourceTable a, ref SourceTable b, ReconSpec spec, string itemA, string entryA, string itemB, string entryB,
            IReadOnlyList<MatchRule> rules, int[] perA = null, int[] perB = null)
        {
            int totalA = a.RowCount, totalB = b.RowCount;
            a = Reconciler.Subset(a, RowsMatching(a, itemA, entryA, rules, perA));
            if (a.RowCount == 0) throw new UserFacingException($"No record of {spec.NameA} matches the active item rules.");
            if (!string.IsNullOrWhiteSpace(itemB))
            {
                b = Reconciler.Subset(b, RowsMatching(b, itemB, entryB, rules, perB));
                return $"Item rules picked {a.RowCount:N0} of {totalA:N0} record(s) in {spec.NameA} and {b.RowCount:N0} of {totalB:N0} in {spec.NameB}."
                       + (!string.IsNullOrWhiteSpace(entryA) && string.IsNullOrWhiteSpace(entryB) ? $" {spec.NameB} has no column paired with {entryA}, so Entry By is checked in {spec.NameA} only." : string.Empty);
            }
            b = Reconciler.KeepKeysOf(b, a, spec);
            return $"Item rules picked {a.RowCount:N0} of {totalA:N0} record(s) in {spec.NameA}. {spec.NameB} has no column paired with {itemA}, so only its {b.RowCount:N0} record(s) with the key of a picked record are compared; records missing from {spec.NameA} are not listed.";
        }

        public static RuleRecoResult Run(SourceTable source, RuleRecoSpec spec, RecoTargetState target, DateTime now, CancellationToken ct = default)
        {
            if (source == null) throw new UserFacingException("Choose the sheet that holds the records.");
            if (spec == null) throw new ArgumentNullException(nameof(spec));
            target ??= new RecoTargetState();
            int item = Find(source.Headers, spec.ItemColumn);
            if (item < 0) throw new UserFacingException($"The column \"{spec.ItemColumn}\" was not found in {source.Name}.");
            int entry = string.IsNullOrWhiteSpace(spec.EntryByColumn) ? -1 : Find(source.Headers, spec.EntryByColumn);
            if (!string.IsNullOrWhiteSpace(spec.EntryByColumn) && entry < 0) throw new UserFacingException($"The column \"{spec.EntryByColumn}\" was not found in {source.Name}.");
            var active = spec.Rules.Where(r => r.Active && !string.IsNullOrWhiteSpace(r.Pattern)).ToList();
            if (active.Count == 0) throw new UserFacingException("Add at least one active rule with an item pattern.");
            if (string.IsNullOrWhiteSpace(spec.TargetSheet)) throw new UserFacingException("Enter the name of the sheet that collects the records (e.g. Reco).");
            if (string.Equals(spec.TargetSheet.Trim(), source.Name, StringComparison.OrdinalIgnoreCase))
                throw new UserFacingException("The records cannot be collected on the sheet they are read from. Choose another target sheet.");

            var result = new RuleRecoResult
            {
                Spec = spec, Source = source, Target = target, Scanned = source.RowCount,
                RuleMatched = new int[spec.Rules.Count], RuleNew = new int[spec.Rules.Count]
            };

            // Identity of a record: the key columns, else every source column (that the target also has).
            var keyNames = spec.KeyColumns.Where(k => !string.IsNullOrWhiteSpace(k)).ToList();
            foreach (var k in keyNames)
                if (Find(source.Headers, k) < 0) throw new UserFacingException($"The key column \"{k}\" was not found in {source.Name}.");
            var targetHeaders = target.Table?.Headers;
            var idNames = keyNames.Count > 0
                ? keyNames
                : source.Headers.Where(h => h.Length > 0 && !IsExtra(h) && (targetHeaders == null || Find(targetHeaders, h) >= 0)).ToList();
            bool byKey = keyNames.Count > 0;
            if (!byKey && idNames.Count == 0)
                throw new UserFacingException($"The sheet {spec.TargetSheet} has none of the column names of {source.Name}, so records already there cannot be recognised. Choose the transaction ID column(s), or use another target sheet.");
            if (byKey && targetHeaders != null && target.Table.RowCount > 0)
                foreach (var k in keyNames.Where(k => Find(targetHeaders, k) < 0))
                    result.Warnings.Add($"{spec.TargetSheet} has no column \"{k}\", so its existing rows cannot be matched on it.");
            bool occurrences = !byKey && spec.KeepIdenticalRows;
            int[] idSource = idNames.Select(n => Find(source.Headers, n)).ToArray();

            // Records already on the target sheet.
            var inTarget = new HashSet<string>(StringComparer.Ordinal);
            if (target.Table != null && target.Table.RowCount > 0)
            {
                int[] idTarget = idNames.Select(n => Find(target.Table.Headers, n)).ToArray();
                var seen = new Dictionary<string, int>(StringComparer.Ordinal);
                for (int r = 0; r < target.Table.RowCount; r++)
                {
                    var id = Identity(target.Table, r, idTarget);
                    if (id == null) continue;
                    inTarget.Add(occurrences ? Occurrence(id, seen) : id);
                }
            }

            var seenSource = new Dictionary<string, int>(StringComparer.Ordinal);
            var taken = new HashSet<string>(StringComparer.Ordinal);
            for (int r = 0; r < source.RowCount; r++)
            {
                if ((r & 4095) == 0) ct.ThrowIfCancellationRequested();
                string text = Text(source.Rows[r, item]);
                if (text.Length == 0) continue;
                int rule = FirstMatchingRule(spec.Rules, text, entry >= 0 ? Text(source.Rows[r, entry]) : null, entry >= 0);
                if (rule < 0) continue;
                result.RuleMatched[rule]++;
                var id = Identity(source, r, idSource) ?? ("#row" + r.ToString(CultureInfo.InvariantCulture));
                if (occurrences) id = Occurrence(id, seenSource);
                var match = new RuleRecoMatch { Row = r, SheetRow = source.SheetRow(r), RuleIndex = rule, Fingerprint = id };
                if (!taken.Add(id)) match.State = RuleRecoState.DuplicateInSource;
                else if (inTarget.Contains(id)) match.State = RuleRecoState.AlreadyInTarget;
                else if (spec.SkipRemoved && target.Logged.Contains(id)) match.State = RuleRecoState.RemovedBefore;
                else { match.State = RuleRecoState.New; result.RuleNew[rule]++; }
                result.Matches.Add(match);
            }

            BuildOutput(result, entry, now);

            int dupes = result.Count(RuleRecoState.DuplicateInSource);
            if (dupes > 0)
                result.Warnings.Add(byKey
                    ? $"{dupes:N0} matched record(s) repeat a {string.Join(" + ", keyNames)} seen earlier in {source.Name} and were added only once."
                    : $"{dupes:N0} matched record(s) are identical copies of an earlier row and were added only once (tick \"Identical rows are separate transactions\" to keep them).");
            int removed = result.Count(RuleRecoState.RemovedBefore);
            if (removed > 0)
                result.Warnings.Add($"{removed:N0} matched record(s) were added to {spec.TargetSheet} before and later removed there, so they are not added again.");
            for (int i = 0; i < spec.Rules.Count; i++)
                if (spec.Rules[i].Active && !string.IsNullOrWhiteSpace(spec.Rules[i].Pattern) && result.RuleMatched[i] == 0)
                    result.Warnings.Add($"Rule {i + 1} ({spec.Rules[i].Label}) matched no record.");
            if (string.IsNullOrWhiteSpace(spec.EntryByColumn) && spec.Rules.Any(r => !string.IsNullOrWhiteSpace(r.EntryBy)))
                result.Warnings.Add("No Entry By column is chosen, so each rule's Entry By is written to the sheet as a label instead of being checked.");
            return result;
        }

        /// <summary>SHA-1 of the identity values, stored in the workbook's log so removed records are recognised.</summary>
        public static string Hash(string identity)
        {
            using var sha = SHA1.Create();
            var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(identity));
            var sb = new StringBuilder(bytes.Length * 2);
            foreach (var b in bytes) sb.Append(b.ToString("x2", CultureInfo.InvariantCulture));
            return sb.ToString();
        }

        private static void BuildOutput(RuleRecoResult result, int entryCol, DateTime now)
        {
            var spec = result.Spec;
            var source = result.Source;
            var existing = result.Target.Table?.Headers;
            bool tagEntryBy = entryCol < 0 && spec.Rules.Any(r => r.Active && !string.IsNullOrWhiteSpace(r.EntryBy));
            string tagName = Find(source.Headers, EntryByTag) >= 0 ? "Rule Entry By" : EntryByTag;

            var headers = result.OutputHeaders;
            var formats = result.OutputFormats;
            if (existing != null)
                for (int i = 0; i < existing.Length; i++)
                {
                    headers.Add(existing[i]);
                    int s = Find(source.Headers, existing[i]);
                    formats.Add(s >= 0 ? source.NumberFormats?[s] : result.Target.Table.NumberFormats?[i]);
                }
            for (int i = 0; i < source.Headers.Length; i++)
                if (source.Headers[i].Length > 0 && Find(headers, source.Headers[i]) < 0) { headers.Add(source.Headers[i]); formats.Add(source.NumberFormats?[i]); }
            void Extra(string name, string format) { if (Find(headers, name) < 0) { headers.Add(name); formats.Add(format); } }
            Extra(RuleColumn, "@");
            if (tagEntryBy) Extra(tagName, "@");
            Extra(SourceColumn, "@");
            Extra(AddedColumn, "dd-mmm-yyyy hh:mm");
            if (existing != null && headers.Count > existing.Length)
                result.Warnings.Add($"Column(s) added to {spec.TargetSheet}: {string.Join(", ", headers.Skip(existing.Length))}.");

            int[] map = headers.Select(h => Find(source.Headers, h)).ToArray();
            int ruleAt = Find(headers, RuleColumn), tagAt = tagEntryBy ? Find(headers, tagName) : -1, sourceAt = Find(headers, SourceColumn), addedAt = Find(headers, AddedColumn);
            double stamp = now.ToOADate();
            foreach (var m in result.NewRecords)
            {
                var row = new object[headers.Count];
                for (int c = 0; c < headers.Count; c++)
                    if (map[c] >= 0) row[c] = source.Rows[m.Row, map[c]];
                var rule = spec.Rules[m.RuleIndex];
                if (ruleAt >= 0 && map[ruleAt] < 0) row[ruleAt] = $"{rule.MatchText}: {rule.Pattern}";
                if (tagAt >= 0 && map[tagAt] < 0) row[tagAt] = rule.EntryBy;
                if (sourceAt >= 0 && map[sourceAt] < 0) row[sourceAt] = $"{source.Name} row {m.SheetRow}";
                if (addedAt >= 0 && map[addedAt] < 0) row[addedAt] = stamp;
                result.OutputRows.Add(row);
            }
        }

        private static bool IsExtra(string header) => ExtraColumns.Any(e => string.Equals(e, header?.Trim(), StringComparison.OrdinalIgnoreCase));

        private static string Occurrence(string id, Dictionary<string, int> seen)
        {
            seen.TryGetValue(id, out int n);
            seen[id] = n + 1;
            return n == 0 ? id : id + "#" + (n + 1).ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>Hashed identity of a row from the given columns (-1 = column missing, counts as blank); null when all are blank.</summary>
        private static string Identity(SourceTable t, int r, int[] cols)
        {
            if (cols.Length == 0) return null;
            var sb = new StringBuilder();
            bool any = false;
            foreach (int c in cols)
            {
                string v = c < 0 ? string.Empty : Canonical(t.Rows[r, c]);
                if (v.Length > 0) any = true;
                sb.Append(v).Append('\u001F');
            }
            return any ? Hash(sb.ToString()) : null;
        }

        private static readonly Regex NumberText = new Regex(@"^[-+]?\d[\d,]*(\.\d+)?$", RegexOptions.Compiled);

        private static string Canonical(object v)
        {
            switch (v)
            {
                case null: return string.Empty;
                case double d: return Num(d);
                case bool b: return b ? "TRUE" : "FALSE";
                case int code: return "#ERR" + code.ToString(CultureInfo.InvariantCulture);
                case string s:
                    var t = Normalize(s);
                    if (NumberText.IsMatch(t) && double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double x)) return Num(x);
                    return t;
                default: return Normalize(Convert.ToString(v, CultureInfo.InvariantCulture));
            }
        }

        private static string Num(double d)
        {
            double r = Math.Round(d, 6);
            return r == Math.Floor(r) && Math.Abs(r) < 1e15 ? ((long)r).ToString(CultureInfo.InvariantCulture) : r.ToString("R", CultureInfo.InvariantCulture);
        }

        private static string Text(object v) => v switch
        {
            null => string.Empty,
            string s => s,
            double d => Num(d),
            int _ => string.Empty,
            _ => Convert.ToString(v, CultureInfo.CurrentCulture)
        };

        public static int Find(IReadOnlyList<string> headers, string name)
        {
            if (headers == null || string.IsNullOrWhiteSpace(name)) return -1;
            string n = name.Trim();
            for (int i = 0; i < headers.Count; i++)
                if (string.Equals(headers[i]?.Trim(), n, StringComparison.OrdinalIgnoreCase)) return i;
            return -1;
        }

        // ---- Saving rules ---------------------------------------------------------------------------

        /// <summary>Rules as text: one rule per line, fields separated by tabs (Active, Match, Pattern, Entry By).</summary>
        public static string Serialize(IEnumerable<MatchRule> rules) =>
            string.Join("\n", rules.Select(r => string.Join("\t", r.Active ? "1" : "0", r.Match.ToString(), Clean(r.Pattern), Clean(r.EntryBy))));

        public static List<MatchRule> Deserialize(string text)
        {
            var list = new List<MatchRule>();
            if (string.IsNullOrWhiteSpace(text)) return list;
            foreach (var line in text.Split('\n'))
            {
                var f = line.TrimEnd('\r').Split('\t');
                if (f.Length < 3 || string.IsNullOrWhiteSpace(f[2])) continue;
                list.Add(new MatchRule
                {
                    Active = f[0] != "0",
                    Match = Enum.TryParse(f[1], out RuleMatchType m) ? m : MatchRule.ParseMatch(f[1]),
                    Pattern = f[2],
                    EntryBy = f.Length > 3 && f[3].Length > 0 ? f[3] : null
                });
            }
            return list;
        }

        private static string Clean(string s) => (s ?? string.Empty).Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ').Trim();

        /// <summary>Best guess for the Description/Item column.</summary>
        public static string SuggestItemColumn(IReadOnlyList<string> headers) =>
            headers.FirstOrDefault(h => Regex.IsMatch(h ?? string.Empty, @"^\s*(item|description|narration|particulars|details)\b", RegexOptions.IgnoreCase))
            ?? headers.FirstOrDefault(h => Regex.IsMatch(h ?? string.Empty, @"item|desc|narrat|particular|remark", RegexOptions.IgnoreCase));

        public static string SuggestEntryByColumn(IReadOnlyList<string> headers) =>
            headers.FirstOrDefault(h => Regex.IsMatch(h ?? string.Empty, @"entry\s*by|entered\s*by|created\s*by|posted\s*by|maker|user", RegexOptions.IgnoreCase));
    }
}
