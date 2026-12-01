using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Reads a table (bank statement, invoice lines, ledger) from a PDF that has real text: words are grouped into
    /// lines by position, the header line (Date, Description, Debit, Credit, Balance, Qty, Rate, Amount...) sets the
    /// columns, every later line is placed into those columns, narration wrapped onto the next line is joined, and
    /// dates and amounts become real dates and numbers. Scanned (image-only) PDFs have no text and cannot be read.
    /// </summary>
    public static class PdfTableReader
    {
        public sealed class TextWord
        {
            public string Text;
            public double Left, Right, Bottom, Top;
            public double Height => Math.Max(1, Top - Bottom);
            public double Center => (Left + Right) / 2;
        }

        public sealed class Cell
        {
            public string Text;
            public double Left, Right;
        }

        public sealed class TextLine
        {
            public int Page;
            public double Y;
            public List<Cell> Cells = new List<Cell>();
            /// <summary>The words of the line, left to right (each is placed in a column on its own).</summary>
            public List<TextWord> Words = new List<TextWord>();
            public string Text => string.Join(" ", Cells.Select(c => c.Text));
        }

        private static readonly Regex HeaderWord = new Regex(@"^(date|value\s*date|txn\s*date|tran\s*date|posting\s*date|description|narration|particulars|details|remarks|transaction(\s*details)?|debit|credit|withdrawals?|deposits?|balance|amount|amt|qty|quantity|rate|price|value|total|ref(\.|erence)?(\s*no\.?)?|chq(\.|ue)?(\s*no\.?)?|cheque(\s*no\.?)?|txn\s*(id|no\.?)|item|hsn(/sac)?|gst|tax|igst|cgst|sgst|unit|uom|no\.?|sr\.?\s*no\.?|s\.?\s*no\.?|dr|cr|mode|type)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex Amount = new Regex(@"^[-(]?(₹|rs\.?|inr)?\s*\d{1,3}(,\d{2,3})*(\.\d{1,2})?\)?(\s*(cr|dr))?$|^[-(]?\d+\.\d{1,2}\)?(\s*(cr|dr))?$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex Footer = new Regex(@"^(page\s*\d+(\s*(of|/)\s*\d+)?|\d+\s*/\s*\d+|continued.*|contd\.?.*)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex IdHeader = new Regex(@"\b(no|number|ref|reference|cheque|chq|id|code|hsn|sac|txn|utr)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>Pages "1-3, 5" (1-based) within the page count; empty = all.</summary>
        public static List<int> ParsePages(string text, int count)
        {
            if (string.IsNullOrWhiteSpace(text)) return Enumerable.Range(1, count).ToList();
            var set = new SortedSet<int>();
            foreach (var part in text.Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var m = Regex.Match(part.Trim(), @"^(\d+)(?:-(\d+))?$");
                if (!m.Success) throw new UserFacingException($"\"{part}\" is not a page or a page range. Write pages like 1-3, 5.");
                int a = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), b = m.Groups[2].Success ? int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) : a;
                for (int p = Math.Min(a, b); p <= Math.Max(a, b); p++) if (p >= 1 && p <= count) set.Add(p);
            }
            if (set.Count == 0) throw new UserFacingException($"The PDF has {count} page(s); none of \"{text}\" is among them.");
            return set.ToList();
        }

        /// <summary>Reads the words of the chosen pages.</summary>
        public static List<(int Page, List<TextWord> Words)> ReadWords(string path, string pages, out int pageCount)
        {
            if (!System.IO.File.Exists(path)) throw new UserFacingException($"The file {path} was not found.");
            try
            {
                using (var doc = PdfDocument.Open(path))
                {
                    pageCount = doc.NumberOfPages;
                    var result = new List<(int, List<TextWord>)>();
                    foreach (int p in ParsePages(pages, pageCount))
                    {
                        var page = doc.GetPage(p);
                        var words = page.GetWords().Where(w => !string.IsNullOrWhiteSpace(w.Text))
                            .Select(w => new TextWord { Text = w.Text.Trim(), Left = w.BoundingBox.Left, Right = w.BoundingBox.Right, Bottom = w.BoundingBox.Bottom, Top = w.BoundingBox.Top }).ToList();
                        result.Add((p, words));
                    }
                    return result;
                }
            }
            catch (UglyToad.PdfPig.Exceptions.PdfDocumentEncryptedException)
            {
                throw new UserFacingException("The PDF is password-protected. Open it, print or save it without the password, and import that copy.");
            }
            catch (Exception ex) when (!(ex is UserFacingException) && (ex is UglyToad.PdfPig.Core.PdfDocumentFormatException || ex is InvalidOperationException || ex is ArgumentException || ex is System.IO.IOException))
            {
                throw new UserFacingException("The file could not be read as a PDF: " + ex.Message);
            }
        }

        /// <summary>Words to lines (by height on the page) and lines to cells (split at wide gaps).</summary>
        public static List<TextLine> Lines(int page, List<TextWord> words)
        {
            var lines = new List<TextLine>();
            if (words.Count == 0) return lines;
            double h = Median(words.Select(w => w.Height));
            var sorted = words.OrderByDescending(w => (w.Top + w.Bottom) / 2).ThenBy(w => w.Left).ToList();
            var current = new List<TextWord>();
            double y = double.NaN;
            void Flush()
            {
                if (current.Count == 0) return;
                var line = new TextLine { Page = page, Y = y, Words = current.OrderBy(w => w.Left).ToList() };
                Cell cell = null;
                foreach (var w in current.OrderBy(w => w.Left))
                {
                    // A gap wider than about one character height starts a new cell (words in a cell are a space apart).
                    if (cell == null || w.Left - cell.Right > 0.75 * h) { cell = new Cell { Text = w.Text, Left = w.Left, Right = w.Right }; line.Cells.Add(cell); }
                    else { cell.Text += " " + w.Text; cell.Right = Math.Max(cell.Right, w.Right); }
                }
                lines.Add(line);
                current.Clear();
            }
            foreach (var w in sorted)
            {
                double mid = (w.Top + w.Bottom) / 2;
                if (current.Count > 0 && Math.Abs(mid - y) > 0.5 * h) Flush();
                if (current.Count == 0) y = mid;
                current.Add(w);
            }
            Flush();
            return lines;
        }

        private static double Median(IEnumerable<double> values)
        {
            var v = values.OrderBy(x => x).ToList();
            return v.Count == 0 ? 10 : v[v.Count / 2];
        }

        private static bool IsHeader(TextLine l) => l.Cells.Count >= 3 && l.Cells.Count(c => HeaderWord.IsMatch(Regex.Replace(c.Text.Trim().TrimEnd(':'), @"\s*\(.*\)$", string.Empty))) >= Math.Max(2, (l.Cells.Count + 1) / 2);

        public static PdfTable Read(PdfImportSpec spec)
        {
            var pages = ReadWords(spec.Path, spec.Pages, out int pageCount);
            var lines = pages.SelectMany(p => Lines(p.Page, p.Words)).ToList();
            var table = Build(lines, spec);
            table.FileName = System.IO.Path.GetFileNameWithoutExtension(spec.Path);
            table.PageCount = pageCount;
            if (pages.Sum(p => p.Words.Count) == 0)
                throw new UserFacingException("The PDF has no text on these pages - it is probably a scanned image. Only PDFs with real text can be read (try the bank's downloadable PDF, or export to Excel / CSV from the source).");
            return table;
        }

        /// <summary>Builds the table from text lines (separate from reading, so it can be tested without a PDF).</summary>
        public static PdfTable Build(List<TextLine> lines, PdfImportSpec spec)
        {
            var table = new PdfTable();
            int headerAt = lines.FindIndex(IsHeader);
            List<(double Left, double Right)> cols;
            if (headerAt >= 0)
            {
                var head = lines[headerAt];
                table.HeaderFound = true;
                table.Headers.AddRange(head.Cells.Select(c => Regex.Replace(c.Text, @"\s+", " ").Trim()));
                cols = head.Cells.Select(c => (c.Left, c.Right)).ToList();
            }
            else
            {
                // No header: the most common number of cells per line gives the columns, positioned by those lines.
                var multi = lines.Where(l => l.Cells.Count >= 2).ToList();
                if (multi.Count == 0) throw new UserFacingException("No table was found in the PDF (no lines with several columns).");
                int n = multi.GroupBy(l => l.Cells.Count).OrderByDescending(g => g.Count()).ThenByDescending(g => g.Key).First().Key;
                var model = multi.Where(l => l.Cells.Count == n).ToList();
                cols = Enumerable.Range(0, n).Select(i => (model.Min(l => l.Cells[i].Left), model.Max(l => l.Cells[i].Right))).ToList();
                for (int i = 0; i < n; i++) table.Headers.Add($"Column {i + 1}");
                headerAt = -1;
                table.Warnings.Add("No header row (Date, Description, Amount...) was found; the columns follow the layout of the lines.");
            }
            // Each column starts where its header starts. Amounts are often right-aligned under left-aligned headers
            // (or the other way round), so numbers and dates are placed by their right edge and text by its left edge.
            var starts = cols.Select(c => c.Left).ToArray();
            double margin = 2;
            int Column(TextWord w)
            {
                double x = LooksNumeric(w.Text) ? w.Right - margin : w.Left + margin;
                int k = 0;
                for (int i = 0; i < starts.Length; i++) if (x >= starts[i] - margin) k = i;
                return k;
            }
            table.DateColumn = table.HeaderFound ? table.Headers.FindIndex(h => Regex.IsMatch(h, @"date", RegexOptions.IgnoreCase)) : -1;
            bool dateRows = spec.DateRowsOnly && (table.DateColumn >= 0 || !table.HeaderFound);
            string headerText = headerAt >= 0 ? Norm(lines[headerAt].Text) : null;

            var raw = new List<string[]>();
            for (int i = Math.Max(0, headerAt + 1); i < lines.Count; i++)
            {
                var l = lines[i];
                if (headerText != null && Norm(l.Text) == headerText) continue;            // header repeated on the next page
                if (l.Cells.Count == 1 && Footer.IsMatch(l.Cells[0].Text.Trim())) { table.LinesSkipped++; continue; }
                var row = new string[cols.Count];
                foreach (var w in l.Words)
                {
                    int k = Column(w);
                    row[k] = row[k] == null ? w.Text : row[k] + " " + w.Text;
                }
                bool hasDate = table.DateColumn >= 0 && row[table.DateColumn] != null && Reconciler.DateSerial(row[table.DateColumn]) != null;
                bool hasNumber = row.Any(v => v != null && Amount.IsMatch(v.Trim()));
                bool statement = dateRows && table.DateColumn >= 0;
                bool newRow = statement ? hasDate : hasNumber || !spec.JoinWrappedLines || raw.Count == 0;
                if (newRow)
                {
                    raw.Add(row);
                    table.RowPages.Add(l.Page);
                }
                else if (spec.JoinWrappedLines && raw.Count > 0 && !hasNumber)
                {
                    var prev = raw[raw.Count - 1];                                         // narration over two lines
                    for (int k = 0; k < row.Length; k++) if (row[k] != null) prev[k] = prev[k] == null ? row[k] : prev[k] + " " + row[k];
                }
                else table.LinesSkipped++;                                                  // totals, balances brought forward...
            }
            // Types: the date column as dates, columns that are mostly amounts as numbers.
            for (int k = 0; k < cols.Count; k++)
            {
                var values = raw.Select(r => r[k]).Where(v => !string.IsNullOrWhiteSpace(v)).ToList();
                if (values.Count == 0) continue;
                bool id = table.HeaderFound && IdHeader.IsMatch(table.Headers[k]) && !Regex.IsMatch(table.Headers[k], @"amount|value|total|balance", RegexOptions.IgnoreCase);
                if (k != table.DateColumn && !id && values.Count(v => Amount.IsMatch(v.Trim()) || Regex.IsMatch(v.Trim(), @"^\d+$")) * 10 >= values.Count * 8
                    && values.Any(v => Amount.IsMatch(v.Trim())))
                    table.NumberColumns.Add(k);
            }
            bool balanceCol(int k) => table.HeaderFound && Regex.IsMatch(table.Headers[k], "balance", RegexOptions.IgnoreCase);
            foreach (var r in raw)
            {
                var values = new object[cols.Count];
                for (int k = 0; k < cols.Count; k++)
                {
                    var v = r[k]?.Trim();
                    if (string.IsNullOrEmpty(v)) continue;
                    if (k == table.DateColumn && Reconciler.DateSerial(v) is double d) values[k] = d;
                    else if (table.NumberColumns.Contains(k) && ParseAmount(v, balanceCol(k)) is double n) values[k] = n;
                    else values[k] = v;
                }
                table.Rows.Add(values);
            }
            if (table.Rows.Count == 0) table.Warnings.Add("The header was found but no rows under it.");
            if (table.LinesSkipped > 0) table.Warnings.Add($"{table.LinesSkipped:N0} line(s) outside the table rows (page numbers, totals, opening / closing balance lines) were left out.");
            return table;
        }

        private static readonly Regex NumericWord = new Regex(@"^[-(]?(₹|rs\.?|inr)?[\d,./:-]*\d[\d,./:-]*\)?$|^(cr|dr)\.?$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>A number, amount, date or Cr/Dr mark (placed by its right edge).</summary>
        private static bool LooksNumeric(string text) => NumericWord.IsMatch(text.Trim());

        private static string Norm(string s) => Regex.Replace(s ?? string.Empty, @"\s+", " ").Trim().ToUpperInvariant();

        /// <summary>"1,23,456.50", "(300.00)", "-75", "5,000.00 Cr", "250.00 Dr" (Dr is negative in a balance column).</summary>
        public static double? ParseAmount(string v, bool balance)
        {
            var t = v.Trim();
            bool dr = Regex.IsMatch(t, @"\bdr\.?$", RegexOptions.IgnoreCase);
            t = Regex.Replace(t, @"\s*\b(cr|dr)\.?$", string.Empty, RegexOptions.IgnoreCase).Trim();
            var n = Reconciler.NumberValue(t);
            if (!n.HasValue) return null;
            return dr && balance ? -Math.Abs(n.Value) : n.Value;
        }
    }
}
