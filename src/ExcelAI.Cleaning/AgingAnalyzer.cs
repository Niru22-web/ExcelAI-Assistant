using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Aging analysis: days past the due date for every record (due = the due date, or the invoice date plus a
    /// credit period), grouped into buckets such as Not due / 0-30 / 31-60 / 61-90 / 91-180 / Over 180, with record
    /// counts and amounts per bucket and per party/center. Dates typed as text are understood; rows without a valid
    /// date are counted separately ("No date"). The source is only read.
    /// </summary>
    public static class AgingAnalyzer
    {
        public const string NotDueLabel = "Not due";

        // Statuses that mean the item is finished; "unpaid", "partially paid", "not paid" etc. stay open.
        private static readonly Regex Closed = new Regex(@"\b(paid|closed|settled|cleared|received|collected|complete|completed|done|cancel+ed|cancel|void|reversed|written\s*off|resolved|delivered)\b", RegexOptions.IgnoreCase);
        private static readonly Regex Open = new Regex(@"unpaid|not\s*paid|partial|part\s*paid|pend|\bdue\b|outstanding|overdue|open|awaiting|in\s*process|in\s*progress|not\s*received|hold", RegexOptions.IgnoreCase);

        /// <summary>True when a status value looks finished (Paid, Closed, Settled...), so it is unticked by default.</summary>
        public static bool LooksClosed(string status) => !string.IsNullOrWhiteSpace(status) && Closed.IsMatch(status) && !Open.IsMatch(status);

        /// <summary>Buckets for the bounds, e.g. 30,60,90 → Not due, 0-30 days, 31-60 days, 61-90 days, Over 90 days.</summary>
        public static List<AgingBucket> MakeBuckets(IEnumerable<int> bounds)
        {
            var b = NormalizeBounds(bounds);
            var list = new List<AgingBucket> { new AgingBucket { Label = NotDueLabel, MinDays = null, MaxDays = -1 } };
            int lo = 0;
            foreach (int hi in b)
            {
                list.Add(new AgingBucket { Label = $"{lo}-{hi} days", MinDays = lo, MaxDays = hi });
                lo = hi + 1;
            }
            list.Add(new AgingBucket { Label = $"Over {lo - 1} days", MinDays = lo, MaxDays = null });
            return list;
        }

        public static List<int> NormalizeBounds(IEnumerable<int> bounds)
        {
            var b = (bounds ?? Enumerable.Empty<int>()).Where(x => x > 0 && x < 100000).Distinct().OrderBy(x => x).ToList();
            return b.Count == 0 ? new List<int> { 30, 60, 90, 180 } : b;
        }

        /// <summary>Parses "30, 60, 90, 180" (also spaces, semicolons or dashes as separators).</summary>
        public static bool TryParseBounds(string text, out List<int> bounds, out string error)
        {
            bounds = new List<int>();
            error = null;
            foreach (var part in Regex.Split(text ?? string.Empty, @"[\s,;/\-]+").Where(p => p.Length > 0))
            {
                if (!int.TryParse(part, NumberStyles.Integer, CultureInfo.InvariantCulture, out int d) || d <= 0 || d >= 100000)
                {
                    error = $"\"{part}\" is not a number of days. Enter the bucket limits as whole numbers, e.g. 30, 60, 90, 180.";
                    return false;
                }
                bounds.Add(d);
            }
            if (bounds.Count == 0) { error = "Enter at least one bucket limit, e.g. 30, 60, 90."; return false; }
            if (bounds.Distinct().Count() > 12) { error = "Use at most 12 bucket limits."; return false; }
            bounds = NormalizeBounds(bounds);
            return true;
        }

        public static int BucketOf(List<AgingBucket> buckets, int days)
        {
            for (int i = 0; i < buckets.Count; i++)
            {
                var k = buckets[i];
                if ((!k.MinDays.HasValue || days >= k.MinDays.Value) && (!k.MaxDays.HasValue || days <= k.MaxDays.Value)) return i;
            }
            return buckets.Count - 1;
        }

        public static AgingResult Analyze(SourceTable t, AgingSpec spec, CancellationToken ct = default)
        {
            if (t == null || t.RowCount == 0) throw new UserFacingException("The sheet has no data rows to age.");
            int dateCol = Column(t, spec.DateColumn, "date");
            int amountCol = string.IsNullOrWhiteSpace(spec.AmountColumn) ? -1 : Column(t, spec.AmountColumn, "amount");
            int groupCol = string.IsNullOrWhiteSpace(spec.GroupColumn) ? -1 : Column(t, spec.GroupColumn, "group");
            int statusCol = string.IsNullOrWhiteSpace(spec.StatusColumn) || spec.IncludeStatuses == null ? -1 : Column(t, spec.StatusColumn, "status");
            if (amountCol < 0) spec.AmountColumn = null;
            if (groupCol < 0) spec.GroupColumn = null;
            if (statusCol < 0) { spec.StatusColumn = null; spec.IncludeStatuses = null; }
            spec.Bounds = NormalizeBounds(spec.Bounds);

            var result = new AgingResult { Spec = spec, Source = t, RowsRead = t.RowCount };
            result.Buckets.AddRange(MakeBuckets(spec.Bounds));
            double asOf = spec.AsOf.Date.ToOADate();
            int credit = spec.Basis == AgingBasis.DocumentDate ? Math.Max(0, spec.CreditDays) : 0;
            var groups = new Dictionary<string, AgingGroup>(StringComparer.Ordinal);
            var groupOrder = new List<string>();
            int amountText = 0, amountBad = 0, dateTextCount = 0;
            double daySum = 0;

            for (int r = 0; r < t.RowCount; r++)
            {
                if (r % 50_000 == 0) ct.ThrowIfCancellationRequested();
                if (IsEmptyRow(t, r)) { result.FilteredOut++; continue; }
                if (spec.ExcludedSheetRows != null && spec.ExcludedSheetRows.Contains(t.SheetRow(r))) { result.FilteredOut++; continue; }
                if (statusCol >= 0 && !spec.IncludeStatuses.Contains(ColumnSplitter.KeyOf(t.Rows[r, statusCol], false).Key)) { result.FilteredOut++; continue; }

                double? amount = null;
                if (amountCol >= 0)
                {
                    var v = t.Rows[r, amountCol];
                    amount = Reconciler.NumberValue(v);
                    if (amount.HasValue && v is string) amountText++;
                    if (!amount.HasValue && v != null && !(v is string s0 && s0.Trim().Length == 0)) amountBad++;
                    if (spec.SkipZeroAmounts && (!amount.HasValue || Math.Abs(amount.Value) < 0.005)) { result.FilteredOut++; continue; }
                }

                var row = new AgingRow { Index = r, Amount = amount };
                var dv = t.Rows[r, dateCol];
                var serial = Reconciler.DateSerial(dv);
                if (serial.HasValue && dv is string) dateTextCount++;
                if (serial.HasValue)
                {
                    row.DueSerial = serial.Value + credit;
                    row.Days = (int)Math.Round(asOf - row.DueSerial.Value);
                    row.Bucket = BucketOf(result.Buckets, row.Days.Value);
                    var b = result.Buckets[row.Bucket];
                    b.Records++;
                    b.Amount += amount ?? 0;
                    if (row.Days.Value > 0)
                    {
                        result.OverdueRecords++;
                        result.OverdueAmount += amount ?? 0;
                        daySum += row.Days.Value;
                    }
                    if (row.Days.Value > result.MaxDays) result.MaxDays = row.Days.Value;
                }
                else
                {
                    result.NoDate++;
                    result.NoDateAmount += amount ?? 0;
                }
                result.Records++;
                result.TotalAmount += amount ?? 0;
                result.Rows.Add(row);

                if (groupCol >= 0)
                {
                    var (key, display) = ColumnSplitter.KeyOf(t.Rows[r, groupCol], false);
                    if (!groups.TryGetValue(key, out var g))
                    {
                        g = new AgingGroup { Name = key.Length == 0 ? ColumnSplitter.BlankLabel : display, Counts = new int[result.Buckets.Count + 1], Amounts = new double[result.Buckets.Count + 1] };
                        groups[key] = g;
                        groupOrder.Add(key);
                    }
                    int slot = row.Bucket >= 0 ? row.Bucket : result.Buckets.Count; // last slot = No date
                    g.Counts[slot]++;
                    g.Amounts[slot] += amount ?? 0;
                    g.Records++;
                    g.Total += amount ?? 0;
                    if (row.Days.HasValue && row.Days.Value > g.MaxDays) g.MaxDays = row.Days.Value;
                }
            }

            result.AverageDaysOverdue = result.OverdueRecords > 0 ? daySum / result.OverdueRecords : 0;
            // Largest outstanding first (by amount, or by count without an amount column); ties by the oldest item.
            result.Groups.AddRange(groupOrder.Select(k => groups[k])
                .OrderByDescending(g => result.HasAmount ? Math.Abs(g.Total) : g.Records).ThenByDescending(g => g.MaxDays).ThenBy(g => g.Name, StringComparer.CurrentCultureIgnoreCase));
            // Oldest first; records without a date last.
            result.Rows.Sort((x, y) =>
            {
                if (x.Days.HasValue != y.Days.HasValue) return x.Days.HasValue ? -1 : 1;
                int c = (y.Days ?? 0).CompareTo(x.Days ?? 0);
                return c != 0 ? c : x.Index.CompareTo(y.Index);
            });

            if (result.Records == 0) result.Warnings.Add("No records are left to age: check the status ticks and filters.");
            if (result.NoDate > 0) result.Warnings.Add($"{result.NoDate:N0} record(s) have no valid date in {t.Headers[dateCol]}; they are listed as \"{AgingResult.NoDateLabel}\".");
            if (dateTextCount > 0) result.Warnings.Add($"{dateTextCount:N0} date(s) in {t.Headers[dateCol]} are typed as text; they were read as dates.");
            if (amountText > 0) result.Warnings.Add($"{amountText:N0} amount(s) in {spec.AmountColumn} are numbers stored as text; they were counted.");
            if (amountBad > 0) result.Warnings.Add($"{amountBad:N0} value(s) in {spec.AmountColumn} are not numbers and count as 0.");
            if (result.Records > 0 && result.NoDate == result.Records) result.Warnings.Add($"{t.Headers[dateCol]} does not hold dates. Choose the due date or invoice date column.");
            return result;
        }

        private static bool IsEmptyRow(SourceTable t, int r)
        {
            for (int c = 0; c < t.Headers.Length; c++)
            {
                var v = t.Rows[r, c];
                if (v != null && !(v is string s && s.Trim().Length == 0)) return false;
            }
            return true;
        }

        private static int Column(SourceTable t, string name, string what)
        {
            if (string.IsNullOrWhiteSpace(name)) throw new UserFacingException($"Choose the {what} column.");
            int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {t.Name}.");
            return c;
        }

        // ---- Column suggestions --------------------------------------------------------------------------

        private static string Pick(IReadOnlyList<string> headers, Func<string, bool> ok, params string[] patterns)
        {
            foreach (var p in patterns)
            {
                var rx = new Regex(p, RegexOptions.IgnoreCase);
                var h = headers.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x) && rx.IsMatch(x) && ok(x));
                if (h != null) return h;
            }
            return null;
        }

        /// <summary>Due date first, then invoice/bill/document dates, then any date column.</summary>
        public static (string Column, AgingBasis Basis) SuggestDate(SourceTable t)
        {
            bool IsDate(string h) => Reconciler.IsDateColumn(t, h) || DateShare(t, h) >= 0.6;
            var due = Pick(t.Headers, IsDate, @"\bdue\b", @"due\s*date|duedate|payment\s*date|expected");
            if (due != null) return (due, AgingBasis.DueDate);
            var doc = Pick(t.Headers, IsDate, @"invoice|inv\b|bill|voucher|document|doc\b|txn|transaction|posting|booking|order|entry|created", @"date|dt\b");
            if (doc != null) return (doc, AgingBasis.DocumentDate);
            var any = t.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h) && IsDate(h));
            return (any, AgingBasis.DocumentDate);
        }

        public static string SuggestAmount(SourceTable t)
        {
            bool IsNum(string h) => NumberShare(t, h) >= 0.6;
            return Pick(t.Headers, IsNum, @"balance|outstanding|pending\s*amount|due\s*amount|amount\s*due|receivable|payable|o/s|\bos\b",
                @"net\s*amount|bill\s*amount|invoice\s*amount|amount|amt|value|total");
        }

        public static string SuggestGroup(SourceTable t) =>
            Pick(t.Headers, h => !Reconciler.IsDateColumn(t, h) && NumberShare(t, h) < 0.5,
                @"customer|party|client|debtor|creditor|vendor|supplier|ledger|account\s*name|payer", @"center|centre|branch|region|department|name");

        public static string SuggestStatus(SourceTable t) => Pick(t.Headers, h => true, @"status", @"state|stage|paid");

        private static double DateShare(SourceTable t, string h) => Share(t, h, v => Reconciler.DateSerial(v).HasValue && !(v is double d && d < 20000));
        private static double NumberShare(SourceTable t, string h) => Share(t, h, v => Reconciler.NumberValue(v).HasValue);

        private static double Share(SourceTable t, string h, Func<object, bool> test)
        {
            int c = Array.IndexOf(t.Headers, h);
            if (c < 0) return 0;
            int seen = 0, ok = 0;
            for (int r = 0; r < t.RowCount && seen < 500; r++)
            {
                var v = t.Rows[r, c];
                if (v == null || v is string s && s.Trim().Length == 0) continue;
                seen++;
                if (test(v)) ok++;
            }
            return seen == 0 ? 0 : (double)ok / seen;
        }
    }
}
