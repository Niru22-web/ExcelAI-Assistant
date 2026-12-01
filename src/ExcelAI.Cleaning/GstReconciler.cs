using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// GST reconciliation of the purchase register (books) with GSTR-2B: invoices are paired on supplier GSTIN and
    /// invoice number (exactly, then ignoring prefixes / financial year / symbols, then on the same date and taxable
    /// value), and taxable value, IGST, CGST, SGST and cess are compared within a tolerance. The result lists
    /// invoices not in GSTR-2B (input tax credit at risk), not in the books, and value differences, also per supplier.
    /// </summary>
    public static class GstReconciler
    {
        private static readonly Regex GstinShape = new Regex(@"^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]$", RegexOptions.Compiled);
        // A financial year: two consecutive years, "2026-27", "2026/2027", "26-27" (checked in InvoiceCore).
        // A financial year at any position (lookahead, so overlapping candidates are all seen): "2026-27", "2026/2027", "26-27".
        private static readonly Regex FinancialYear = new Regex(@"(?<!\d)(?=((?:20)?(\d{2})[-/ ](?:20)?(\d{2}))(?!\d))", RegexOptions.Compiled);
        private const string Base36 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";

        // ---- GSTIN and invoice numbers -------------------------------------------------------------------

        public static string NormalizeGstin(string s) => string.IsNullOrWhiteSpace(s) ? null : new string(s.ToUpperInvariant().Where(char.IsLetterOrDigit).ToArray());

        /// <summary>Format and check digit of a GSTIN (15 characters, the last one computed from the first 14).</summary>
        public static bool IsValidGstin(string gstin)
        {
            if (gstin == null || !GstinShape.IsMatch(gstin)) return false;
            int sum = 0;
            for (int i = 0; i < 14; i++)
            {
                int product = Base36.IndexOf(gstin[i]) * (i % 2 == 0 ? 1 : 2);
                sum += product / 36 + product % 36;
            }
            return Base36[(36 - sum % 36) % 36] == gstin[14];
        }

        /// <summary>Letters and digits only, upper case, leading zeros removed: "inv/00 2045" = "INV2045".</summary>
        public static string InvoiceKey(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            var k = new string(s.ToUpperInvariant().Where(char.IsLetterOrDigit).ToArray()).TrimStart('0');
            return k.Length == 0 ? null : k;
        }

        /// <summary>The invoice's own number without prefix, financial year and symbols: "INV/2045/26-27" = "2045".</summary>
        public static string InvoiceCore(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            var chars = s.ToUpperInvariant().ToCharArray();
            foreach (Match m in FinancialYear.Matches(new string(chars)))
            {
                // Only two consecutive years are a financial year; everything else stays part of the number.
                if ((int.Parse(m.Groups[2].Value) + 1) % 100 != int.Parse(m.Groups[3].Value)) continue;
                for (int i = m.Groups[1].Index; i < m.Groups[1].Index + m.Groups[1].Length; i++) chars[i] = ' ';
            }
            var t = new string(chars);
            var digits = new string(t.Where(char.IsDigit).ToArray()).TrimStart('0');
            return digits.Length == 0 ? null : digits;
        }

        // ---- Two-row headers of the GSTR-2B Excel download ---------------------------------------------------

        /// <summary>
        /// The GSTR-2B Excel has title rows and a two-row header ("Invoice details" over "Invoice number", "Invoice Date"...).
        /// Finds the header row (the one naming GSTIN), merges a sub-header row into it and drops both from the data.
        /// </summary>
        public static SourceTable FixHeaders(SourceTable t)
        {
            if (t == null || t.RowCount == 0) return t;
            bool HasGstin(IEnumerable<string> cells) => cells.Any(c => c != null && c.IndexOf("GSTIN", StringComparison.OrdinalIgnoreCase) >= 0);
            string Text(object v) => v is string s ? s.Trim() : v == null ? null : TextExtractor.CellText(v)?.Trim();
            int headerAt = -1; // -1 = the table's own header row
            var headers = t.Headers.ToArray();
            // A header names the supplier GSTIN among at least 3 columns ("Taxpayer's GSTIN | 27..." above the table is not one).
            if (!HasGstin(headers) || headers.Count(h => !string.IsNullOrWhiteSpace(h)) < 3)
            {
                for (int r = 0; r < Math.Min(15, t.RowCount); r++)
                {
                    var cells = Enumerable.Range(0, t.Headers.Length).Select(c => Text(t.Rows[r, c])).ToList();
                    if (HasGstin(cells) && cells.Count(c => !string.IsNullOrEmpty(c)) >= 3) { headerAt = r; headers = cells.Select(c => c ?? string.Empty).ToArray(); break; }
                }
                if (headerAt < 0) return t;
            }
            int skip = headerAt + 1;
            // A sub-header row: only text, no GSTIN and no numbers, and it fills columns the header leaves empty or groups.
            if (skip < t.RowCount)
            {
                var sub = Enumerable.Range(0, headers.Length).Select(c => Text(t.Rows[skip, c])).ToList();
                bool textOnly = sub.Count(x => !string.IsNullOrEmpty(x)) >= 2 && sub.All(x => string.IsNullOrEmpty(x) || Reconciler.NumberValue(x) == null && !IsValidGstin(NormalizeGstin(x)) && Reconciler.DateSerial(x) == null);
                bool fillsGaps = Enumerable.Range(0, headers.Length).Any(c => !string.IsNullOrEmpty(sub[c]) && string.IsNullOrWhiteSpace(headers[c]))
                                 || sub.Any(x => x != null && Regex.IsMatch(x, @"invoice|taxable|tax|value|date|number", RegexOptions.IgnoreCase));
                if (textOnly && fillsGaps)
                {
                    for (int c = 0; c < headers.Length; c++) if (!string.IsNullOrEmpty(sub[c])) headers[c] = sub[c];
                    skip++;
                }
            }
            if (skip == 0) return t;
            int n = t.RowCount - skip, cols = headers.Length;
            var rows = new object[Math.Max(0, n), cols];
            var sheetRows = new int[Math.Max(0, n)];
            for (int r = 0; r < n; r++)
            {
                for (int c = 0; c < cols; c++) rows[r, c] = t.Rows[r + skip, c];
                sheetRows[r] = t.SheetRow(r + skip);
            }
            // Unique, trimmed header names ("Integrated Tax(₹)" stays as it is).
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int c = 0; c < cols; c++)
            {
                string h = string.IsNullOrWhiteSpace(headers[c]) ? $"Column {c + 1}" : Regex.Replace(headers[c], @"\s+", " ").Trim();
                string u = h;
                for (int i = 2; !seen.Add(u); i++) u = $"{h} {i}";
                headers[c] = u;
            }
            return new SourceTable { Name = t.Name, Headers = headers, Rows = rows, NumberFormats = t.NumberFormats, FirstDataRow = t.FirstDataRow + skip, SheetRows = sheetRows, SheetColumns = t.SheetColumns };
        }

        // ---- Reconciliation --------------------------------------------------------------------------------

        public static GstResult Reconcile(SourceTable a, SourceTable b, GstSpec spec, CancellationToken ct = default)
        {
            var result = new GstResult { Spec = spec };
            var compared = new List<(string Name, Func<GstInvoice, double?> Get)>();
            void Component(string name, string ca, string cb, Func<GstInvoice, double?> get)
            {
                bool inA = !string.IsNullOrWhiteSpace(ca), inB = !string.IsNullOrWhiteSpace(cb);
                if (inA && inB) { compared.Add((name, get)); result.Compared.Add(name); }
                else if (inA || inB) result.Warnings.Add($"{name} is chosen for {(inA ? spec.NameA : spec.NameB)} only, so it is not compared.");
            }
            Component("IGST", spec.A.Igst, spec.B.Igst, x => x.Igst);
            Component("CGST", spec.A.Cgst, spec.B.Cgst, x => x.Cgst);
            Component("SGST", spec.A.Sgst, spec.B.Sgst, x => x.Sgst);
            Component("Cess", spec.A.Cess, spec.B.Cess, x => x.Cess);

            var la = Invoices(a, spec.A, spec.NameA, out int skipA);
            var lb = Invoices(b, spec.B, spec.NameB, out int skipB);
            result.SkippedA = skipA; result.SkippedB = skipB;
            var used = new HashSet<GstInvoice>();
            var byGstinB = lb.GroupBy(x => x.Gstin).ToDictionary(g => g.Key, g => g.ToList());

            void Pair(GstInvoice x, GstInvoice y, GstMatchRule rule)
            {
                used.Add(x); used.Add(y);
                var rec = new GstRecord { A = x, B = y, Rule = rule };
                if (Math.Abs(x.Taxable - y.Taxable) > spec.Tolerance) rec.Reasons.Add("Taxable value");
                var diffs = compared.Where(c => Math.Abs((c.Get(x) ?? 0) - (c.Get(y) ?? 0)) > spec.Tolerance).Select(c => c.Name).ToList();
                // IGST booked where CGST + SGST applies (or the other way round): same total, different heads.
                bool headSwap = diffs.Count > 0 && Math.Abs(x.Tax - y.Tax) <= spec.Tolerance
                                && compared.Any(c => c.Name == "IGST") && (diffs.Contains("IGST") && (diffs.Contains("CGST") || diffs.Contains("SGST")));
                if (headSwap) rec.Reasons.Add("IGST vs CGST/SGST");
                else rec.Reasons.AddRange(diffs);
                if (spec.CompareDates && x.Date.HasValue && y.Date.HasValue && Math.Abs(x.Date.Value - y.Date.Value) > 0.5) rec.Reasons.Add("Invoice date");
                rec.Status = rec.Reasons.Count == 0 ? GstStatus.Matched : GstStatus.Mismatched;
                result.Records.Add(rec);
            }

            // 1. Same GSTIN and the same invoice number (letters/digits, leading zeros ignored).
            var exactB = lb.Where(x => x.InvoiceKey != null).GroupBy(x => x.Gstin + "|" + x.InvoiceKey).ToDictionary(g => g.Key, g => new Queue<GstInvoice>(g));
            int duplicates = 0;
            foreach (var x in la)
            {
                if (x.InvoiceKey == null) continue;
                if (exactB.TryGetValue(x.Gstin + "|" + x.InvoiceKey, out var q))
                {
                    if (q.Count > 1) duplicates++;
                    while (q.Count > 0) { var y = q.Dequeue(); if (!used.Contains(y)) { Pair(x, y, GstMatchRule.Exact); break; } }
                }
            }
            ct.ThrowIfCancellationRequested();
            // 2. Same GSTIN, invoice numbers that differ only in prefix, year or symbols (only when the number is unique on both sides).
            if (spec.LenientInvoiceNo)
            {
                foreach (var x in la.Where(v => !used.Contains(v) && v.InvoiceCore != null))
                {
                    if (!byGstinB.TryGetValue(x.Gstin, out var same)) continue;
                    var cands = same.Where(y => !used.Contains(y) && y.InvoiceCore == x.InvoiceCore).ToList();
                    bool uniqueA = la.Count(v => !used.Contains(v) && v.Gstin == x.Gstin && v.InvoiceCore == x.InvoiceCore) == 1;
                    if (cands.Count == 1 && uniqueA) Pair(x, cands[0], GstMatchRule.InvoiceFormat);
                }
            }
            // 3. Same GSTIN, same invoice date and taxable value: the invoice number was typed differently.
            if (spec.MatchOnAmount)
            {
                foreach (var x in la.Where(v => !used.Contains(v) && v.Date.HasValue))
                {
                    if (!byGstinB.TryGetValue(x.Gstin, out var same)) continue;
                    var y = same.FirstOrDefault(o => !used.Contains(o) && o.Date.HasValue && Math.Abs(o.Date.Value - x.Date.Value) < 0.5 && Math.Abs(o.Taxable - x.Taxable) <= spec.Tolerance);
                    if (y != null) Pair(x, y, GstMatchRule.Amount);
                }
            }
            foreach (var x in la.Where(v => !used.Contains(v))) result.Records.Add(new GstRecord { A = x, Status = GstStatus.OnlyInA });
            foreach (var y in lb.Where(v => !used.Contains(v))) result.Records.Add(new GstRecord { B = y, Status = GstStatus.OnlyInB });

            // Per supplier.
            foreach (var g in result.Records.GroupBy(r => r.Gstin))
            {
                var line = new GstSupplierLine { Gstin = g.Key, Supplier = g.Select(r => r.Supplier).FirstOrDefault(s => !string.IsNullOrWhiteSpace(s)) };
                foreach (var r in g)
                {
                    if (r.A != null) { line.InA++; line.TaxA += r.A.Tax; }
                    if (r.B != null) { line.InB++; line.TaxB += r.B.Tax; }
                    switch (r.Status)
                    {
                        case GstStatus.Matched: line.Matched++; break;
                        case GstStatus.Mismatched: line.Mismatched++; break;
                        case GstStatus.OnlyInA: line.OnlyInA++; break;
                        default: line.OnlyInB++; break;
                    }
                }
                result.Suppliers.Add(line);
            }
            result.Suppliers.Sort((p, q) =>
            {
                int c = Math.Abs(q.Difference).CompareTo(Math.Abs(p.Difference));
                return c != 0 ? c : (q.OnlyInA + q.OnlyInB + q.Mismatched).CompareTo(p.OnlyInA + p.OnlyInB + p.Mismatched);
            });

            int invalid = la.Count(x => !x.GstinValid);
            if (invalid > 0) result.Warnings.Add($"{invalid:N0} GSTIN(s) in {spec.NameA} are not valid (wrong length, format or check digit), e.g. {la.First(x => !x.GstinValid).GstinRaw}.");
            if (duplicates > 0) result.Warnings.Add($"{duplicates:N0} invoice(s) appear more than once in {spec.NameB} for the same GSTIN; they were paired in order.");
            if (compared.Count == 0) result.Warnings.Add("No tax column is chosen on both sides: only the taxable value is compared.");
            if (skipA + skipB > 0) result.Warnings.Add($"{skipA:N0} row(s) of {spec.NameA} and {skipB:N0} of {spec.NameB} have no GSTIN or invoice number (e.g. totals) and were left out.");
            return result;
        }

        private static List<GstInvoice> Invoices(SourceTable t, GstSide side, string name, out int skipped)
        {
            skipped = 0;
            int Col(string h, string what, bool required)
            {
                if (string.IsNullOrWhiteSpace(h)) { if (required) throw new UserFacingException($"Choose the {what} column of {name}."); return -1; }
                int c = Array.FindIndex(t.Headers, x => string.Equals(x?.Trim(), h.Trim(), StringComparison.OrdinalIgnoreCase));
                if (c < 0) throw new UserFacingException($"The column \"{h}\" was not found in {name}.");
                return c;
            }
            int g = Col(side.Gstin, "supplier GSTIN", true), inv = Col(side.InvoiceNo, "invoice number", true), tx = Col(side.Taxable, "taxable value", true);
            int dt = Col(side.InvoiceDate, "invoice date", false), sup = Col(side.Supplier, "supplier name", false);
            int ig = Col(side.Igst, "IGST", false), cg = Col(side.Cgst, "CGST", false), sg = Col(side.Sgst, "SGST", false), ce = Col(side.Cess, "cess", false);
            double? Num(int r, int c) => c < 0 ? null : Reconciler.NumberValue(t.Rows[r, c]) ?? (t.Rows[r, c] == null || t.Rows[r, c] is string s && s.Trim().Length == 0 ? 0 : (double?)null);
            var list = new List<GstInvoice>();
            for (int r = 0; r < t.RowCount; r++)
            {
                var raw = TextExtractor.CellText(t.Rows[r, g])?.Trim();
                var invText = TextExtractor.CellText(t.Rows[r, inv])?.Trim();
                var gstin = NormalizeGstin(raw);
                if (string.IsNullOrEmpty(gstin) || string.IsNullOrEmpty(invText)) { skipped++; continue; }
                list.Add(new GstInvoice
                {
                    Index = r, SheetRow = t.SheetRow(r), Gstin = gstin, GstinRaw = raw, GstinValid = IsValidGstin(gstin),
                    Supplier = sup >= 0 ? TextExtractor.CellText(t.Rows[r, sup])?.Trim() : null,
                    InvoiceNo = invText, InvoiceKey = InvoiceKey(invText), InvoiceCore = InvoiceCore(invText),
                    Date = dt >= 0 ? Reconciler.DateSerial(t.Rows[r, dt]) : null,
                    Taxable = Num(r, tx) ?? 0, Igst = Num(r, ig), Cgst = Num(r, cg), Sgst = Num(r, sg), Cess = Num(r, ce)
                });
            }
            return list;
        }

        // ---- Column suggestions ----------------------------------------------------------------------------

        public static GstSide Suggest(SourceTable t)
        {
            string Pick(Func<string, bool> extra, params string[] patterns)
            {
                foreach (var p in patterns)
                {
                    var rx = new Regex(p, RegexOptions.IgnoreCase);
                    var h = t.Headers.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x) && rx.IsMatch(x) && (extra == null || extra(x)));
                    if (h != null) return h;
                }
                return null;
            }
            bool NotDate(string h) => !Regex.IsMatch(h, @"date|value|type|rate|period", RegexOptions.IgnoreCase);
            return new GstSide
            {
                Gstin = Pick(h => !Regex.IsMatch(h, @"my|own|recipient|buyer", RegexOptions.IgnoreCase), @"gstin|gst\s*(no|number|in)\b|supplier\s*gst"),
                Supplier = Pick(h => !Regex.IsMatch(h, @"gstin", RegexOptions.IgnoreCase), @"trade|legal\s*name", @"supplier|party|vendor", @"\bname\b"),
                InvoiceNo = Pick(NotDate, @"invoice\s*(no|number|num)|inv\.?\s*no|bill\s*no|document\s*(no|number)|voucher\s*no|note\s*(no|number)", @"invoice|\binv\b|bill"),
                InvoiceDate = Pick(null, @"invoice\s*date|inv\.?\s*date|bill\s*date|document\s*date|note\s*date", @"\bdate\b"),
                Taxable = Pick(null, @"taxable"),
                Igst = Pick(null, @"\bigst\b|integrated"),
                Cgst = Pick(null, @"\bcgst\b|central"),
                Sgst = Pick(null, @"\bsgst\b|\butgst\b|state\s*/?\s*ut|state\s*tax"),
                Cess = Pick(null, @"\bcess\b")
            };
        }
    }
}
