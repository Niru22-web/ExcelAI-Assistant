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
    /// Takes specific information out of free text such as bank narrations and descriptions: invoice numbers,
    /// UTR/RRN references, cheque numbers, PAN, GSTIN, mobile numbers, e-mails, dates, amounts, payment modes,
    /// UPI IDs, IFSC codes and account numbers, plus user-defined fields (text after a word, the n-th part of
    /// the text, or a pattern). Rules only; nothing leaves the computer and the text is never executed.
    /// </summary>
    public static class TextExtractor
    {
        private const RegexOptions O = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled;
        private static readonly TimeSpan PatternTimeout = TimeSpan.FromMilliseconds(250);

        public sealed class BuiltIn
        {
            public ExtractKind Kind { get; set; }
            public string Name { get; set; }
            public string Example { get; set; }
        }

        /// <summary>The ready-made fields, in the order they are offered.</summary>
        public static readonly IReadOnlyList<BuiltIn> BuiltIns = new[]
        {
            new BuiltIn { Kind = ExtractKind.Reference, Name = "UTR / Ref No", Example = "UTR, RRN, Ref, NEFT/RTGS/IMPS/UPI reference" },
            new BuiltIn { Kind = ExtractKind.InvoiceNo, Name = "Invoice No", Example = "INV-2045, Bill No 77, Invoice No. 2045/26" },
            new BuiltIn { Kind = ExtractKind.ChequeNo, Name = "Cheque No", Example = "CHQ 001234, Cheque No. 456789" },
            new BuiltIn { Kind = ExtractKind.PaymentMode, Name = "Payment mode", Example = "NEFT, RTGS, IMPS, UPI, Cheque, Cash, ATM, Card" },
            new BuiltIn { Kind = ExtractKind.Date, Name = "Date", Example = "12.10.2026, 12-Oct-26, 2026-10-12" },
            new BuiltIn { Kind = ExtractKind.Amount, Name = "Amount", Example = "Rs 1,500.50, INR 2000, 1,25,000.00" },
            new BuiltIn { Kind = ExtractKind.Gstin, Name = "GSTIN", Example = "27AAPFU0939F1ZV" },
            new BuiltIn { Kind = ExtractKind.Pan, Name = "PAN", Example = "AAPFU0939F" },
            new BuiltIn { Kind = ExtractKind.UpiId, Name = "UPI ID", Example = "asha@okhdfcbank" },
            new BuiltIn { Kind = ExtractKind.Mobile, Name = "Mobile", Example = "9876543210, +91 98765 43210" },
            new BuiltIn { Kind = ExtractKind.Email, Name = "Email", Example = "accounts@asha.in" },
            new BuiltIn { Kind = ExtractKind.Ifsc, Name = "IFSC", Example = "HDFC0001234" },
            new BuiltIn { Kind = ExtractKind.AccountNo, Name = "Account No", Example = "A/c 50100123456789, XXXX1234" },
        };

        public static string DefaultName(ExtractKind kind) => BuiltIns.FirstOrDefault(b => b.Kind == kind)?.Name ?? kind.ToString();

        // ---- Patterns -----------------------------------------------------------------------------------

        private static readonly Regex InvoiceToken = new Regex(@"(?<![A-Z0-9])((?:INV|BILL)[-/]?\d[A-Z0-9/\-]*)", O);
        private static readonly Regex InvoiceKeyword = new Regex(@"(?<![A-Z0-9])(?:INVOICE|INV|BILL)\.?\s*(?:NO|NUMBER|NUM)?\.?\s*[:#\-]?\s*([A-Z0-9][A-Z0-9/\-]*)", O);
        private static readonly Regex RefKeyword = new Regex(@"(?<![A-Z0-9])(?:UTR|RRN|REF|REFERENCE|TXN|TRANSACTION|TRAN|TRN)\s*(?:NO|NUM|NUMBER|ID)?\.?\s*[:#/\-]?\s*([A-Z0-9]{6,30})(?![A-Z0-9])", O);
        private static readonly Regex RefAfterMode = new Regex(@"(?<![A-Z0-9])(?:NEFT|RTGS|IMPS|UPI)[\s/:\-]+(?:(?:INWARD|OUTWARD|INW|OUT|CR|DR|IN|P2A|P2P|P2M)[\s/:\-]+)?([A-Z0-9]{10,30})(?![A-Z0-9])", O);
        private static readonly Regex RefUtrShape = new Regex(@"(?<![A-Z0-9])([A-Z]{4}[A-Z0-9]\d{11,20})(?![A-Z0-9])", O);
        private static readonly Regex Cheque = new Regex(@"(?<![A-Z0-9])(?:CHQ|CHEQUE|CHECK|CLG|CLEARING)(?:[\s.:#/\-]+(?:NO|NUMBER|NUM|DEP|DEPOSIT|ISSUED|PAID|RETURN|RET|RTN|CLG|CLEARING|INWARD|OUTWARD|INW|TRF|BY))*[\s.:#/\-]*(\d{6})(?!\d)", O);
        private static readonly Regex Pan = new Regex(@"(?<![A-Z0-9])([A-Z]{3}[ABCFGHLJPT][A-Z]\d{4}[A-Z])(?![A-Z0-9])", O);
        private static readonly Regex Gstin = new Regex(@"(?<![A-Z0-9])(\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z])(?![A-Z0-9])", O);
        private static readonly Regex Ifsc = new Regex(@"(?<![A-Z0-9])([A-Z]{4}0[A-Z0-9]{6})(?![A-Z0-9])", O);
        private static readonly Regex Mobile = new Regex(@"(?<![\d+])(?:\+?91[\s\-]?|0)?([6-9]\d{4}[\s\-]?\d{5})(?!\d)", O);
        private static readonly Regex Email = new Regex(@"(?<![\w.+\-])([\w.+\-]+@[A-Z0-9\-]+(?:\.[A-Z0-9\-]+)+)", O);
        private static readonly Regex Upi = new Regex(@"(?<![\w.+\-])([\w.\-]{2,}@[A-Z][A-Z0-9]{1,30})(?![\w.@\-])", O);
        private static readonly Regex Mode = new Regex(@"(?<![A-Z0-9])(NEFT|RTGS|IMPS|UPI|NACH|ACH|ECS|CHQ|CHEQUE|CLG|CLEARING|CASH|ATM|POS|CARD|INB|NETBANKING|NET\s+BANKING|TRANSFER|TRF)(?![A-Z0-9])", O);
        private static readonly Regex DateDmy = new Regex(@"(?<![\d.,/\-])(\d{1,2})([./\-])(\d{1,2})\2(\d{4}|\d{2})(?![\d.,/\-])", O);
        private static readonly Regex DateDMonY = new Regex(@"(?<![\dA-Z])(\d{1,2})[\s\-./]?(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*[\s\-.,/']*(\d{4}|\d{2})(?![\d])", O);
        private static readonly Regex DateYmd = new Regex(@"(?<![\d.,/\-])(\d{4})([./\-])(\d{1,2})\2(\d{1,2})(?![\d.,/\-])", O);
        private static readonly Regex DateMonDY = new Regex(@"(?<![A-Z])(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\.?\s+(\d{1,2}),?\s+(\d{4})(?!\d)", O);
        private static readonly Regex AmountCurrency = new Regex(@"(?:(?<![A-Z])RS\.?|(?<![A-Z])INR|₹)\s*([0-9][0-9,]*(?:\.\d{1,2})?)", O);
        private static readonly Regex AmountShape = new Regex(@"(?<![\d,.])([0-9]{1,3}(?:,[0-9]{2,3})+(?:\.\d{1,2})?|[0-9]+\.\d{2})(?![\d,.])", O);
        private static readonly Regex Account = new Regex(@"(?<![A-Z0-9])(?:A/C|AC|ACCOUNT|ACCT)\.?\s*(?:NO|NUMBER|NUM)?\.?\s*[:#\-]?\s*([X*]*\d{4,18})(?!\d)", O);
        private static readonly Regex AccountMasked = new Regex(@"(?<![A-Z0-9])([X*]{2,}\d{3,6})(?![A-Z0-9])", O);
        private static readonly string[] Months = { "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC" };

        // ---- Validation ---------------------------------------------------------------------------------

        /// <summary>Checks a custom field; returns an error message or null.</summary>
        public static string Validate(ExtractField f)
        {
            if (f == null) return "Empty field.";
            if (string.IsNullOrWhiteSpace(f.Name)) return "Give every field a column name.";
            switch (f.Kind)
            {
                case ExtractKind.TextAfter:
                    if (string.IsNullOrWhiteSpace(f.Arg1)) return $"{f.Name}: enter the word the value comes after, e.g. Remarks: or Name.";
                    break;
                case ExtractKind.Part:
                    if (string.IsNullOrEmpty(f.Arg1)) return $"{f.Name}: enter the separator, e.g. /";
                    if (!int.TryParse((f.Arg2 ?? string.Empty).Trim(), out int n) || n == 0 || Math.Abs(n) > 100) return $"{f.Name}: enter the part number (1 = first, 2 = second, -1 = last).";
                    break;
                case ExtractKind.Pattern:
                    if (string.IsNullOrWhiteSpace(f.Arg1)) return $"{f.Name}: enter the pattern.";
                    try { _ = new Regex(f.Arg1, RegexOptions.IgnoreCase, PatternTimeout); }
                    catch (ArgumentException ex) { return $"{f.Name}: the pattern is not valid ({ex.Message})."; }
                    break;
            }
            return null;
        }

        // ---- Extraction ---------------------------------------------------------------------------------

        /// <summary>All values of a field found in a text, in the order they appear (duplicates removed).</summary>
        public static List<object> FindAll(ExtractField f, string text, Regex custom = null)
        {
            var found = new List<(int Pos, int Len, object Value)>();
            if (string.IsNullOrWhiteSpace(text)) return new List<object>();
            switch (f.Kind)
            {
                case ExtractKind.InvoiceNo:
                    Add(found, InvoiceToken, text, v => Clean(v));
                    Add(found, InvoiceKeyword, text, v => Clean(v));
                    break;
                case ExtractKind.Reference:
                    Add(found, RefKeyword, text, v => Digits(v) >= 4 ? v.ToUpperInvariant() : null);
                    Add(found, RefAfterMode, text, v => Digits(v) >= 6 ? v.ToUpperInvariant() : null);
                    Add(found, RefUtrShape, text, v => v.ToUpperInvariant());
                    break;
                case ExtractKind.ChequeNo: Add(found, Cheque, text, v => v); break;
                case ExtractKind.Pan: Add(found, Pan, text, v => v.ToUpperInvariant()); break;
                case ExtractKind.Gstin: Add(found, Gstin, text, v => v.ToUpperInvariant()); break;
                case ExtractKind.Ifsc: Add(found, Ifsc, text, v => v.ToUpperInvariant()); break;
                case ExtractKind.Mobile: Add(found, Mobile, text, v => Regex.Replace(v, @"[\s\-]", string.Empty)); break;
                case ExtractKind.Email: Add(found, Email, text, v => v.ToLowerInvariant()); break;
                case ExtractKind.UpiId: Add(found, Upi, text, v => v.ToLowerInvariant()); break;
                case ExtractKind.PaymentMode: Add(found, Mode, text, ModeName); break;
                case ExtractKind.AccountNo:
                    Add(found, Account, text, v => v.ToUpperInvariant());
                    Add(found, AccountMasked, text, v => v.ToUpperInvariant());
                    break;
                case ExtractKind.Date: Dates(found, text); break;
                case ExtractKind.Amount:
                    Add(found, AmountCurrency, text, AmountValue);
                    if (found.Count == 0) Add(found, AmountShape, text, AmountValue);
                    break;
                case ExtractKind.TextAfter: After(found, text, f.Arg1, f.Arg2); break;
                case ExtractKind.Part:
                    var part = Part(text, f.Arg1, int.TryParse((f.Arg2 ?? string.Empty).Trim(), out int n) ? n : 1);
                    if (part != null) found.Add((0, 0, part));
                    break;
                case ExtractKind.Pattern:
                    var rx = custom ?? new Regex(f.Arg1, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, PatternTimeout);
                    try
                    {
                        foreach (Match m in rx.Matches(text))
                        {
                            string v = (m.Groups.Count > 1 && m.Groups[1].Success ? m.Groups[1].Value : m.Value).Trim();
                            if (v.Length > 0) found.Add((m.Index, m.Length, v));
                        }
                    }
                    catch (RegexMatchTimeoutException) { throw new UserFacingException($"{f.Name}: the pattern is too slow for this text. Make it simpler or more specific."); }
                    break;
            }
            // A match inside another one (e.g. "2051" inside "INV2051") is the same value seen by a second rule.
            var kept = new List<(int Pos, int Len, object Value)>();
            foreach (var x in found.OrderBy(x => x.Pos).ThenByDescending(x => x.Len))
                if (!kept.Any(k => k.Len > 0 && x.Pos >= k.Pos && x.Pos + x.Len <= k.Pos + k.Len)) kept.Add(x);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            return kept.Where(x => seen.Add(Convert.ToString(x.Value, CultureInfo.InvariantCulture))).Select(x => x.Value).ToList();
        }

        private static void Add(List<(int, int, object)> found, Regex rx, string text, Func<string, object> convert)
        {
            foreach (Match m in rx.Matches(text))
            {
                var g = m.Groups[1];
                var v = convert(g.Value);
                if (v != null) found.Add((g.Index, g.Length, v));
            }
        }

        private static int Digits(string s) => s.Count(char.IsDigit);

        private static string Clean(string v)
        {
            v = v.Trim().TrimEnd('-', '/', '.');
            return Digits(v) > 0 && v.Length >= 2 ? v.ToUpperInvariant() : null;
        }

        private static string ModeName(string v)
        {
            string u = Regex.Replace(v.ToUpperInvariant(), @"\s+", " ");
            switch (u)
            {
                case "CHQ": case "CHEQUE": case "CLG": case "CLEARING": return "Cheque";
                case "INB": case "NETBANKING": case "NET BANKING": return "Net banking";
                case "CASH": return "Cash";
                case "POS": case "CARD": return "Card";
                case "TRANSFER": case "TRF": return "Transfer";
                default: return u;
            }
        }

        private static object AmountValue(string v) =>
            double.TryParse(v.Replace(",", string.Empty), NumberStyles.Float, CultureInfo.InvariantCulture, out double d) ? (object)d : null;

        private static void Dates(List<(int, int, object)> found, string text)
        {
            foreach (Match m in DateDmy.Matches(text))
            {
                int a = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), b = int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture);
                int y = Year(m.Groups[4].Value);
                // Day first (India); month first only when the second number cannot be a month.
                var d = Make(y, b, a) ?? (b > 12 ? Make(y, a, b) : null);
                if (d.HasValue) found.Add((m.Index, m.Length, d.Value.ToOADate()));
            }
            foreach (Match m in DateDMonY.Matches(text))
            {
                var d = Make(Year(m.Groups[3].Value), Array.IndexOf(Months, m.Groups[2].Value.ToUpperInvariant()) + 1, int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture));
                if (d.HasValue) found.Add((m.Index, m.Length, d.Value.ToOADate()));
            }
            foreach (Match m in DateYmd.Matches(text))
            {
                var d = Make(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture), int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture));
                if (d.HasValue) found.Add((m.Index, m.Length, d.Value.ToOADate()));
            }
            foreach (Match m in DateMonDY.Matches(text))
            {
                var d = Make(int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture), Array.IndexOf(Months, m.Groups[1].Value.ToUpperInvariant()) + 1, int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture));
                if (d.HasValue) found.Add((m.Index, m.Length, d.Value.ToOADate()));
            }
        }

        private static int Year(string s)
        {
            int y = int.Parse(s, CultureInfo.InvariantCulture);
            return s.Length == 2 ? (y <= 79 ? 2000 + y : 1900 + y) : y;
        }

        private static DateTime? Make(int y, int m, int d)
        {
            if (y < 1950 || y > 2099 || m < 1 || m > 12 || d < 1 || d > DateTime.DaysInMonth(y, m)) return null;
            return new DateTime(y, m, d);
        }

        private static readonly char[] Separators = { '/', '|', ',', ';', '\n', '\r', '\t' };

        private static void After(List<(int, int, object)> found, string text, string keyword, string end)
        {
            if (string.IsNullOrWhiteSpace(keyword)) return;
            int from = 0;
            while (from < text.Length)
            {
                int i = text.IndexOf(keyword.Trim(), from, StringComparison.OrdinalIgnoreCase);
                if (i < 0) return;
                int start = i + keyword.Trim().Length;
                int stop;
                if (!string.IsNullOrEmpty(end))
                {
                    stop = text.IndexOf(end, start, StringComparison.OrdinalIgnoreCase);
                    if (stop < 0) stop = text.Length;
                }
                else
                {
                    // Skip ": - #" right after the keyword, then stop at the next separator.
                    int s = start;
                    while (s < text.Length && (text[s] == ':' || text[s] == '-' || text[s] == '#' || text[s] == '.' || char.IsWhiteSpace(text[s]))) s++;
                    start = s;
                    stop = text.IndexOfAny(Separators, start);
                    if (stop < 0) stop = text.Length;
                }
                var v = text.Substring(start, Math.Max(0, stop - start)).Trim().Trim(':', '-', '#').Trim();
                if (v.Length > 0) found.Add((i, 0, Regex.Replace(v, @"\s+", " ")));
                from = Math.Max(stop, i + 1);
            }
        }

        /// <summary>The n-th part (1-based; negative counts from the end, ignoring trailing empty parts).</summary>
        public static string Part(string text, string separator, int n)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(separator) || n == 0) return null;
            var parts = text.Split(new[] { separator }, StringSplitOptions.None).Select(p => p.Trim()).ToList();
            while (parts.Count > 0 && parts[parts.Count - 1].Length == 0) parts.RemoveAt(parts.Count - 1);
            int i = n > 0 ? n - 1 : parts.Count + n;
            if (i < 0 || i >= parts.Count || parts[i].Length == 0) return null;
            return Regex.Replace(parts[i], @"\s+", " ");
        }

        /// <summary>The value written for a field: the first match, or all of them joined with ", ".</summary>
        public static object ValueOf(List<object> matches, bool all, ExtractKind kind)
        {
            if (matches.Count == 0) return null;
            if (!all || matches.Count == 1) return matches[0];
            return string.Join(", ", matches.Select(m => Display(m, kind)));
        }

        public static string Display(object v, ExtractKind kind) => v switch
        {
            double d when kind == ExtractKind.Date => DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture),
            double d => d.ToString("#,##0.00", CultureInfo.InvariantCulture),
            null => string.Empty,
            _ => Convert.ToString(v, CultureInfo.InvariantCulture)
        };

        public static string CellText(object v) => v switch
        {
            null => null,
            string s => s,
            double d => d.ToString("R", CultureInfo.InvariantCulture),
            int _ => null,
            bool b => b ? "TRUE" : "FALSE",
            _ => Convert.ToString(v, CultureInfo.InvariantCulture)
        };

        public static ExtractResult Extract(SourceTable t, ExtractSpec spec, CancellationToken ct = default)
        {
            if (t == null || t.RowCount == 0) throw new UserFacingException("The sheet has no data rows.");
            int col = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), spec.SourceColumn?.Trim(), StringComparison.OrdinalIgnoreCase));
            if (col < 0) throw new UserFacingException($"The column \"{spec.SourceColumn}\" was not found in {t.Name}.");
            var fields = spec.Fields.Where(f => f != null).ToList();
            if (fields.Count == 0) throw new UserFacingException("Tick at least one thing to extract.");
            foreach (var f in fields)
            {
                var error = Validate(f);
                if (error != null) throw new UserFacingException(error);
            }
            var dup = fields.GroupBy(f => f.Name.Trim(), StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
            if (dup != null) throw new UserFacingException($"Two fields are named \"{dup.Key}\"; give each a different column name.");
            if (fields.Any(f => string.Equals(f.Name.Trim(), t.Headers[col]?.Trim(), StringComparison.OrdinalIgnoreCase)))
                throw new UserFacingException($"A field has the same name as the text column {t.Headers[col]}; choose another name.");

            var custom = fields.Select(f => f.Kind == ExtractKind.Pattern ? new Regex(f.Arg1, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, PatternTimeout) : null).ToArray();
            var result = new ExtractResult { Spec = spec, Source = t, Fields = fields, Values = new object[t.RowCount, fields.Count], Found = new int[fields.Count] };
            for (int r = 0; r < t.RowCount; r++)
            {
                if (r % 20_000 == 0) ct.ThrowIfCancellationRequested();
                if (spec.ExcludedSheetRows != null && spec.ExcludedSheetRows.Contains(t.SheetRow(r))) { result.RowsSkipped++; continue; }
                var text = CellText(t.Rows[r, col]);
                if (string.IsNullOrWhiteSpace(text)) continue;
                result.RowsWithText++;
                for (int i = 0; i < fields.Count; i++)
                {
                    var v = ValueOf(FindAll(fields[i], text, custom[i]), spec.AllMatches, fields[i].Kind);
                    if (v == null) continue;
                    result.Values[r, i] = v;
                    result.Found[i]++;
                }
            }
            for (int i = 0; i < fields.Count; i++)
                if (result.Found[i] == 0 && result.RowsWithText > 0) result.Warnings.Add($"{fields[i].Name} was not found in any row.");
            if (result.RowsWithText == 0) result.Warnings.Add($"{t.Headers[col]} has no text to extract from.");
            return result;
        }

        /// <summary>How many of the first rows contain each built-in field (to suggest what to tick).</summary>
        public static Dictionary<ExtractKind, int> Sample(SourceTable t, string column, int maxRows, out int textRows)
        {
            textRows = 0;
            var counts = BuiltIns.ToDictionary(b => b.Kind, b => 0);
            int col = Array.FindIndex(t.Headers, h => string.Equals(h, column, StringComparison.OrdinalIgnoreCase));
            if (col < 0) return counts;
            var probe = BuiltIns.Select(b => new ExtractField { Kind = b.Kind, Name = b.Name }).ToList();
            for (int r = 0; r < t.RowCount && textRows < maxRows; r++)
            {
                var text = CellText(t.Rows[r, col]);
                if (string.IsNullOrWhiteSpace(text)) continue;
                textRows++;
                foreach (var f in probe) if (FindAll(f, text).Count > 0) counts[f.Kind]++;
            }
            return counts;
        }

        /// <summary>Description / narration / remarks column, else the column with the longest texts.</summary>
        public static string SuggestColumn(SourceTable t)
        {
            var rx = new Regex(@"narration|description|desc\b|particular|remark|details|memo|comment|text|transaction\s*details", RegexOptions.IgnoreCase);
            var named = t.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h) && rx.IsMatch(h));
            if (named != null) return named;
            string best = null;
            double bestLen = 0;
            for (int c = 0; c < t.Headers.Length; c++)
            {
                if (string.IsNullOrWhiteSpace(t.Headers[c])) continue;
                double total = 0; int n = 0;
                for (int r = 0; r < t.RowCount && n < 300; r++) if (t.Rows[r, c] is string s && s.Trim().Length > 0) { total += s.Length; n++; }
                if (n > 0 && total / n > bestLen) { bestLen = total / n; best = t.Headers[c]; }
            }
            return best ?? t.Headers.FirstOrDefault(h => !string.IsNullOrWhiteSpace(h));
        }
    }
}
