using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    public sealed class CompareSource
    {
        public string Name { get; set; }
        public SourceTable Table { get; set; }
        public string KeyColumn { get; set; }
        /// <summary>Optional value compared across the sources (e.g. Amount); rows with the same key are summed.</summary>
        public string ValueColumn { get; set; }
    }

    public sealed class CompareLine
    {
        public string Key { get; set; }
        public bool[] Present { get; set; }
        public object[] Values { get; set; }
        public int[] Rows { get; set; }
        public string Status { get; set; }
        public bool Problem { get; set; }
        public double? Spread { get; set; }
    }

    public sealed class CompareResult
    {
        public List<CompareSource> Sources { get; set; }
        public List<CompareLine> Lines { get; } = new List<CompareLine>();
        public bool HasValues { get; set; }
        public double Tolerance { get; set; }
        public List<string> Warnings { get; } = new List<string>();
    }

    /// <summary>
    /// Compares three or more sheets or files on a key: which keys are in every source, which are missing where, and
    /// (with a value column) whether the values agree - e.g. books, bank and GST portal, or three months' lists.
    /// </summary>
    public static class MultiCompare
    {
        public static CompareResult Compare(List<CompareSource> sources, double tolerance)
        {
            if (sources == null || sources.Count < 2) throw new UserFacingException("Choose at least two sheets or files.");
            var result = new CompareResult { Sources = sources, Tolerance = Math.Max(0, tolerance), HasValues = sources.All(s => !string.IsNullOrWhiteSpace(s.ValueColumn)) };
            if (!result.HasValues && sources.Any(s => !string.IsNullOrWhiteSpace(s.ValueColumn)))
                result.Warnings.Add("A value column is chosen for only some sources, so values are not compared.");
            var lines = new Dictionary<string, CompareLine>(StringComparer.Ordinal);
            var order = new List<string>();
            for (int s = 0; s < sources.Count; s++)
            {
                var src = sources[s];
                if (src.Table == null) throw new UserFacingException($"{src.Name} could not be read.");
                int k = Find(src.Table, src.KeyColumn, src.Name), v = result.HasValues ? Find(src.Table, src.ValueColumn, src.Name) : -1;
                int duplicates = 0;
                for (int r = 0; r < src.Table.RowCount; r++)
                {
                    var raw = src.Table.Rows[r, k];
                    var key = LookupMerger.Norm(raw);
                    if (key.Length == 0) continue;
                    if (!lines.TryGetValue(key, out var line))
                    {
                        line = new CompareLine { Key = Display(raw), Present = new bool[sources.Count], Values = new object[sources.Count], Rows = new int[sources.Count] };
                        lines[key] = line;
                        order.Add(key);
                    }
                    if (line.Present[s]) duplicates++;
                    line.Present[s] = true;
                    line.Rows[s] = line.Rows[s] == 0 ? src.Table.SheetRow(r) : line.Rows[s];
                    if (v >= 0)
                    {
                        var val = src.Table.Rows[r, v];
                        var n = Reconciler.NumberValue(val);
                        if (n.HasValue) line.Values[s] = (line.Values[s] is double d ? d : 0) + n.Value;
                        else if (line.Values[s] == null) line.Values[s] = TextExtractor.CellText(val)?.Trim();
                    }
                }
                if (duplicates > 0) result.Warnings.Add($"{duplicates:N0} key(s) appear more than once in {src.Name}" + (result.HasValues ? "; their values were added up." : "."));
            }
            foreach (var key in order)
            {
                var l = lines[key];
                var missing = Enumerable.Range(0, sources.Count).Where(i => !l.Present[i]).Select(i => sources[i].Name).ToList();
                if (missing.Count > 0) { l.Status = "Missing in " + string.Join(", ", missing); l.Problem = true; }
                else if (result.HasValues)
                {
                    var nums = l.Values.OfType<double>().ToList();
                    bool same = nums.Count == l.Values.Length
                        ? nums.Max() - nums.Min() <= result.Tolerance + 1e-9
                        : l.Values.Select(x => LookupMerger.Norm(x)).Distinct().Count() == 1;
                    if (nums.Count == l.Values.Length) l.Spread = nums.Max() - nums.Min();
                    l.Status = same ? "In all, values agree" : "In all, values differ";
                    l.Problem = !same;
                }
                else l.Status = "In all";
                result.Lines.Add(l);
            }
            result.Lines.Sort((a, b) => b.Problem.CompareTo(a.Problem) != 0 ? b.Problem.CompareTo(a.Problem) : string.CompareOrdinal(a.Status, b.Status) != 0 ? string.CompareOrdinal(a.Status, b.Status) : string.Compare(a.Key, b.Key, StringComparison.OrdinalIgnoreCase));
            return result;
        }

        private static string Display(object v) => v is double d ? d.ToString("0.##########", CultureInfo.InvariantCulture) : TextExtractor.CellText(v)?.Trim();

        private static int Find(SourceTable t, string name, string sheet)
        {
            if (string.IsNullOrWhiteSpace(name)) throw new UserFacingException($"Choose the key column of {sheet}.");
            int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {sheet}.");
            return c;
        }
    }

    // ===============================================================================================================

    public sealed class StockSpec
    {
        public string BookName { get; set; } = "Books";
        public string CountName { get; set; } = "Physical";
        public string BookItem { get; set; }
        public string BookDescription { get; set; }
        /// <summary>Closing quantity column; or leave empty and use Opening + In - Out.</summary>
        public string BookQty { get; set; }
        public string Opening { get; set; }
        public string Inward { get; set; }
        public string Outward { get; set; }
        /// <summary>Rate (cost per unit) for the value of a difference.</summary>
        public string Rate { get; set; }
        public string CountItem { get; set; }
        public string CountQty { get; set; }
        /// <summary>Differences up to this quantity are treated as matched.</summary>
        public double Tolerance { get; set; }
    }

    public sealed class StockLine
    {
        public string Item { get; set; }
        public string Description { get; set; }
        public double? BookQty { get; set; }
        public double? CountQty { get; set; }
        public double Difference => (CountQty ?? 0) - (BookQty ?? 0);
        public double? Rate { get; set; }
        public double? DifferenceValue => Rate.HasValue ? Difference * Rate.Value : (double?)null;
        public string Status { get; set; }
    }

    public sealed class StockResult
    {
        public StockSpec Spec { get; set; }
        public List<StockLine> Lines { get; } = new List<StockLine>();
        public List<string> Warnings { get; } = new List<string>();
    }

    /// <summary>
    /// Stock (inventory) reconciliation: book stock per item (a closing quantity, or opening + inward - outward summed over
    /// a ledger) against the physical count (several counts of one item are added). Gives matched, shortage, excess,
    /// not counted and not in books, with the value of each difference at the item's rate.
    /// </summary>
    public static class StockReconciler
    {
        public static StockResult Reconcile(SourceTable book, SourceTable count, StockSpec spec)
        {
            if (book == null || count == null) throw new UserFacingException("Choose the book stock sheet and the physical count sheet.");
            int Col(SourceTable t, string name, string sheet, bool required, string what)
            {
                if (string.IsNullOrWhiteSpace(name)) { if (required) throw new UserFacingException($"Choose the {what} column of {sheet}."); return -1; }
                int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
                if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {sheet}.");
                return c;
            }
            bool movements = string.IsNullOrWhiteSpace(spec.BookQty);
            int bi = Col(book, spec.BookItem, spec.BookName, true, "item"), bd = Col(book, spec.BookDescription, spec.BookName, false, "description");
            int bq = movements ? -1 : Col(book, spec.BookQty, spec.BookName, true, "quantity");
            int op = movements ? Col(book, spec.Opening, spec.BookName, false, "opening") : -1, inw = movements ? Col(book, spec.Inward, spec.BookName, false, "inward") : -1, outw = movements ? Col(book, spec.Outward, spec.BookName, false, "outward") : -1;
            if (movements && op < 0 && inw < 0 && outw < 0) throw new UserFacingException($"Choose the closing quantity of {spec.BookName}, or its opening / inward / outward columns.");
            int rate = Col(book, spec.Rate, spec.BookName, false, "rate");
            int ci = Col(count, spec.CountItem, spec.CountName, true, "item"), cq = Col(count, spec.CountQty, spec.CountName, true, "counted quantity");
            double N(SourceTable t, int r, int c) => c < 0 ? 0 : Reconciler.NumberValue(t.Rows[r, c]) ?? 0;

            var lines = new Dictionary<string, StockLine>(StringComparer.Ordinal);
            var order = new List<string>();
            StockLine Get(object raw)
            {
                var key = LookupMerger.Norm(raw);
                if (key.Length == 0) return null;
                if (!lines.TryGetValue(key, out var l)) { l = new StockLine { Item = raw is double d ? d.ToString("0.##########", CultureInfo.InvariantCulture) : TextExtractor.CellText(raw)?.Trim() }; lines[key] = l; order.Add(key); }
                return l;
            }
            for (int r = 0; r < book.RowCount; r++)
            {
                var l = Get(book.Rows[r, bi]);
                if (l == null) continue;
                double q = movements ? N(book, r, op) + N(book, r, inw) - N(book, r, outw) : N(book, r, bq);
                l.BookQty = (l.BookQty ?? 0) + q;
                if (bd >= 0 && string.IsNullOrWhiteSpace(l.Description)) l.Description = TextExtractor.CellText(book.Rows[r, bd])?.Trim();
                if (rate >= 0 && Reconciler.NumberValue(book.Rows[r, rate]) is double rt && rt != 0) l.Rate = rt;
            }
            for (int r = 0; r < count.RowCount; r++)
            {
                var l = Get(count.Rows[r, ci]);
                if (l == null) continue;
                l.CountQty = (l.CountQty ?? 0) + N(count, r, cq);
            }
            var result = new StockResult { Spec = spec };
            foreach (var key in order)
            {
                var l = lines[key];
                if (!l.CountQty.HasValue) l.Status = (l.BookQty ?? 0) == 0 ? "Not counted (nil in books)" : "Not counted";
                else if (!l.BookQty.HasValue) l.Status = "Not in books";
                else if (Math.Abs(l.Difference) <= spec.Tolerance + 1e-9) l.Status = "Matched";
                else l.Status = l.Difference < 0 ? "Shortage" : "Excess";
                result.Lines.Add(l);
            }
            int Order(string s) => s == "Shortage" ? 0 : s == "Excess" ? 1 : s == "Not in books" ? 2 : s == "Not counted" ? 3 : s == "Matched" ? 5 : 4;
            result.Lines.Sort((a, b) => Order(a.Status) != Order(b.Status) ? Order(a.Status).CompareTo(Order(b.Status))
                : Math.Abs(b.DifferenceValue ?? b.Difference).CompareTo(Math.Abs(a.DifferenceValue ?? a.Difference)));
            if (rate < 0) result.Warnings.Add("No rate column: differences are shown in quantity only.");
            int noRate = result.Lines.Count(l => rate >= 0 && !l.Rate.HasValue && Math.Abs(l.Difference) > spec.Tolerance);
            if (noRate > 0) result.Warnings.Add($"{noRate:N0} item(s) with a difference have no rate, so their value is not known.");
            return result;
        }
    }
}
