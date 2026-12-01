using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// Writes a GST reconciliation (books vs GSTR-2B) to a new sheet: status summary with taxable value and tax,
    /// supplier-wise summary (for follow-up with suppliers) and every invoice with the reason of a mismatch, as a
    /// filterable Excel Table. The source sheets are only read.
    /// </summary>
    internal sealed class GstRecoWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private const int RedFill = 0xCEC7FF, RedText = 0x06009C, AmberFill = 0x9CEBFF, AmberText = 0x005C9C, GreenFill = 0xCEEFC6, GreenText = 0x006100;
        private const string Money = "#,##0.00;[Red]-#,##0.00";

        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public GstRecoWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public static string StatusText(GstStatus s, GstSpec spec) => s switch
        {
            GstStatus.Matched => "Matched",
            GstStatus.Mismatched => "Mismatched",
            GstStatus.OnlyInA => $"Only in {spec.NameA}",
            _ => $"Only in {spec.NameB}"
        };

        public static string RuleText(GstMatchRule r) => r switch
        {
            GstMatchRule.Exact => "GSTIN + invoice no.",
            GstMatchRule.InvoiceFormat => "GSTIN + invoice no. (format differs)",
            GstMatchRule.Amount => "GSTIN + date + taxable value",
            _ => string.Empty
        };

        public OperationResult Write(Excel.Workbook wb, GstResult r)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var spec = r.Spec;
            using var com = new ComScope();
            Excel.Worksheet ws = null;
            var calc = _app.Calculation;
            using (new ExcelStateScope(_app, suppressAlerts: true))
            {
                try
                {
                    _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    var sheets = com.Track(wb.Worksheets);
                    ws = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                    ws.Name = SheetNames.Unique(wb, $"GST {TextUtil.Truncate(spec.NameA, 12)} vs {TextUtil.Truncate(spec.NameB, 12)}");
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }

                    ReconWriter.Set(ws, 1, 1, $"GST reconciliation: {spec.NameA} vs {spec.NameB}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    string heads = r.Compared.Count == 0 ? "taxable value only" : "taxable value, " + string.Join(", ", r.Compared);
                    ReconWriter.Set(ws, 2, 1, $"Paired on supplier GSTIN + invoice no." + (spec.LenientInvoiceNo ? " (also ignoring prefix, year and symbols)" : string.Empty)
                        + (spec.MatchOnAmount ? ", then GSTIN + invoice date + taxable value" : string.Empty)
                        + $"  |  Compared: {heads}" + (spec.CompareDates ? ", invoice date" : string.Empty)
                        + $"  |  Tolerance {spec.Tolerance.ToString("0.##", CultureInfo.InvariantCulture)}  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;

                    // ---- Summary ----
                    ReconWriter.Heading(ws, row++, "Summary", com);
                    var lines = new List<object[]> { new object[] { "Status", "Invoices", $"Taxable ({spec.NameA})", $"Tax ({spec.NameA})", $"Taxable ({spec.NameB})", $"Tax ({spec.NameB})", "Tax difference", "Meaning" } };
                    var meaning = new Dictionary<GstStatus, string>
                    {
                        [GstStatus.Matched] = "In both; values agree",
                        [GstStatus.Mismatched] = "In both; taxable value, tax or date differs (see Reason)",
                        [GstStatus.OnlyInA] = $"Not in {spec.NameB}: input tax credit at risk, follow up with the supplier",
                        [GstStatus.OnlyInB] = $"Not in {spec.NameA}: invoice not booked, or not ours"
                    };
                    foreach (GstStatus st in new[] { GstStatus.Matched, GstStatus.Mismatched, GstStatus.OnlyInA, GstStatus.OnlyInB })
                    {
                        var g = r.Records.Where(x => x.Status == st).ToList();
                        lines.Add(new object[] { StatusText(st, spec), g.Count, g.Sum(x => x.A?.Taxable ?? 0), g.Sum(x => x.A?.Tax ?? 0), g.Sum(x => x.B?.Taxable ?? 0), g.Sum(x => x.B?.Tax ?? 0), g.Sum(x => x.TaxDifference), meaning[st] });
                    }
                    lines.Add(new object[] { "Total", r.Records.Count, r.Records.Sum(x => x.A?.Taxable ?? 0), r.Records.Sum(x => x.A?.Tax ?? 0), r.Records.Sum(x => x.B?.Taxable ?? 0), r.Records.Sum(x => x.B?.Tax ?? 0), r.Records.Sum(x => x.TaxDifference), null });
                    int first = row + 1;
                    row = ReconWriter.Block(ws, row, lines, com, new[] { null, "#,##0", Money, Money, Money, Money, Money, null });
                    Bold(ws, row - 1, 8, com);
                    Fill(ws, first, GreenFill, GreenText, com);
                    Fill(ws, first + 1, AmberFill, AmberText, com);
                    Fill(ws, first + 2, RedFill, RedText, com);
                    Fill(ws, first + 3, RedFill, RedText, com);
                    row++;

                    // ---- Supplier-wise ----
                    ReconWriter.Heading(ws, row++, "Supplier-wise (largest tax difference first)", com);
                    var sup = new List<object[]> { new object[] { "GSTIN", "Supplier", $"Invoices ({spec.NameA})", $"Invoices ({spec.NameB})", "Matched", "Mismatched", $"Only in {spec.NameA}", $"Only in {spec.NameB}", $"Tax ({spec.NameA})", $"Tax ({spec.NameB})", "Difference" } };
                    foreach (var s in r.Suppliers.Take(5000))
                        sup.Add(new object[] { s.Gstin, ExcelText.ForValue2(s.Supplier ?? string.Empty), s.InA, s.InB, s.Matched, s.Mismatched, s.OnlyInA, s.OnlyInB, s.TaxA, s.TaxB, s.Difference });
                    int supFirst = row + 1;
                    row = ReconWriter.Block(ws, row, sup, com, new[] { null, null, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", Money, Money, Money });
                    if (r.Suppliers.Count > 0)
                        Highlight(ws, ExcelAddress.Range(supFirst, 11, row - 1, 11), Excel.XlFormatConditionOperator.xlNotBetween, ReconWriter.Num(-spec.Tolerance), ReconWriter.Num(spec.Tolerance), com);
                    if (r.Suppliers.Count > 5000) r.Warnings.Add($"Only the first 5,000 of {r.Suppliers.Count:N0} suppliers are listed in the supplier-wise table.");
                    row++;

                    // ---- Invoices ----
                    ReconWriter.Heading(ws, row++, "Invoices (problems first; filter Status or Reason)", com);
                    WriteInvoices(ws, row, r, com);

                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    int m = r.Records.Count(x => x.Status == GstStatus.Matched), mm = r.Records.Count(x => x.Status == GstStatus.Mismatched);
                    int oa = r.Records.Count(x => x.Status == GstStatus.OnlyInA), ob = r.Records.Count(x => x.Status == GstStatus.OnlyInB);
                    string status = $"{m:N0} matched, {mm:N0} mismatched, {oa:N0} only in {spec.NameA}, {ob:N0} only in {spec.NameB}.";
                    var ok = OperationResult.Ok($"Created the GST reconciliation on the new sheet \"{ws.Name}\". {status}", ws.Name, "A1");
                    ok.Warnings.AddRange(r.Warnings);
                    _log.Info($"GST reconciliation written to {ws.Name}: {status}");
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the GST reconciliation failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the GST reconciliation: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        public static List<GstRecord> Ordered(GstResult r)
        {
            int Order(GstStatus s) => s == GstStatus.Mismatched ? 0 : s == GstStatus.OnlyInA ? 1 : s == GstStatus.OnlyInB ? 2 : 3;
            return r.Records.OrderBy(x => Order(x.Status)).ThenBy(x => x.Gstin, StringComparer.Ordinal).ThenBy(x => x.A?.InvoiceNo ?? x.B?.InvoiceNo, StringComparer.OrdinalIgnoreCase).ToList();
        }

        private void WriteInvoices(Excel.Worksheet ws, int top, GstResult r, ComScope com)
        {
            var spec = r.Spec;
            var heads = new List<(string Name, Func<GstInvoice, double?> Get)>();
            foreach (var c in r.Compared)
                heads.Add((c, c == "IGST" ? (Func<GstInvoice, double?>)(x => x.Igst) : c == "CGST" ? x => x.Cgst : c == "SGST" ? x => x.Sgst : x => x.Cess));
            var headers = new List<string> { "Status", "Reason", "How matched", "GSTIN", "Supplier", $"Invoice no. ({spec.NameA})", $"Invoice no. ({spec.NameB})", $"Invoice date ({spec.NameA})", $"Invoice date ({spec.NameB})",
                $"Taxable ({spec.NameA})", $"Taxable ({spec.NameB})", "Taxable difference" };
            foreach (var h in heads) { headers.Add($"{h.Name} ({spec.NameA})"); headers.Add($"{h.Name} ({spec.NameB})"); }
            headers.AddRange(new[] { $"Total tax ({spec.NameA})", $"Total tax ({spec.NameB})", "Tax difference", $"Row in {spec.NameA}", $"Row in {spec.NameB}" });
            headers = ReconWriter.UniqueHeaders(headers);
            int cols = headers.Count;
            var records = Ordered(r);
            int written = Math.Min(records.Count, ExcelAddress.MaxRows - top);
            int last = top + Math.Max(1, written);
            var head = new object[1, cols];
            for (int c = 0; c < cols; c++) head[0, c] = ExcelText.ForValue2(headers[c]);
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 6, last, 7)]).NumberFormat = "@";
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 8, last, 9)]).NumberFormat = "dd-mmm-yyyy";
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 10, last, cols - 2)]).NumberFormat = Money;
            int taxDiffCol = cols - 2, taxableDiffCol = 12;
            const int chunk = 50_000;
            for (int start = 0; start < written; start += chunk)
            {
                int count = Math.Min(chunk, written - start);
                var block = new object[count, cols];
                for (int i = 0; i < count; i++)
                {
                    var x = records[start + i];
                    int c = 0;
                    block[i, c++] = StatusText(x.Status, spec);
                    block[i, c++] = string.Join(", ", x.Reasons);
                    block[i, c++] = RuleText(x.Rule);
                    block[i, c++] = x.Gstin;
                    block[i, c++] = ExcelText.ForValue2(x.Supplier ?? string.Empty);
                    block[i, c++] = x.A == null ? null : ExcelText.ForValue2(x.A.InvoiceNo);
                    block[i, c++] = x.B == null ? null : ExcelText.ForValue2(x.B.InvoiceNo);
                    block[i, c++] = x.A?.Date;
                    block[i, c++] = x.B?.Date;
                    block[i, c++] = x.A?.Taxable;
                    block[i, c++] = x.B?.Taxable;
                    block[i, c++] = x.A != null && x.B != null ? (object)(x.A.Taxable - x.B.Taxable) : null;
                    foreach (var h in heads) { block[i, c++] = x.A == null ? null : h.Get(x.A); block[i, c++] = x.B == null ? null : h.Get(x.B); }
                    block[i, c++] = x.A?.Tax;
                    block[i, c++] = x.B?.Tax;
                    block[i, c++] = x.TaxDifference;
                    block[i, c++] = x.A?.SheetRow;
                    block[i, c] = x.B?.SheetRow;
                }
                var range = ws.Range[ExcelAddress.Range(top + 1 + start, 1, top + start + count, cols)];
                try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
            }
            if (written == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No invoices";
            try
            {
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
            }
            catch (COMException ex) { _log.Warn("GST reconciliation table formatting failed.", ex); }
            if (written > 0)
            {
                string status = ExcelAddress.Range(top + 1, 1, last, 1);
                HighlightText(ws, status, "Mismatched", AmberFill, AmberText, com);
                HighlightText(ws, status, StatusText(GstStatus.OnlyInA, spec), RedFill, RedText, com);
                HighlightText(ws, status, StatusText(GstStatus.OnlyInB, spec), RedFill, RedText, com);
                HighlightText(ws, status, "Matched", GreenFill, GreenText, com);
                foreach (int col in new[] { taxableDiffCol, taxDiffCol })
                    Highlight(ws, ExcelAddress.Range(top + 1, col, last, col), Excel.XlFormatConditionOperator.xlNotBetween, ReconWriter.Num(-spec.Tolerance), ReconWriter.Num(spec.Tolerance), com);
            }
            com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(last, top + 2000), cols)]).Columns).AutoFit();
            for (int c = 1; c <= cols; c++)
            {
                var column = com.Track((Excel.Range)ws.Columns[c]);
                double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                if (w > 40) column.ColumnWidth = 40; else if (w < 9) column.ColumnWidth = 9;
            }
        }

        private static void Bold(Excel.Worksheet ws, int row, int cols, ComScope com)
        {
            var range = com.Track(ws.Range[ExcelAddress.Range(row, 1, row, cols)]);
            com.Track(range.Font).Bold = true;
            com.Track(range.Interior).Color = 0xF2F2F2;
        }

        private static void Fill(Excel.Worksheet ws, int row, int fill, int text, ComScope com)
        {
            var cell = com.Track((Excel.Range)ws.Cells[row, 1]);
            com.Track(cell.Interior).Color = fill;
            com.Track(cell.Font).Color = text;
        }

        private void Highlight(Excel.Worksheet ws, string address, Excel.XlFormatConditionOperator op, string f1, string f2, ComScope com)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                var fc = (Excel.FormatCondition)conditions.Add(Excel.XlFormatConditionType.xlCellValue, op, f1, f2);
                com.Track(fc);
                com.Track(fc.Interior).Color = RedFill;
                com.Track(fc.Font).Color = RedText;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
        }

        private void HighlightText(Excel.Worksheet ws, string address, string value, int fill, int text, ComScope com)
        {
            try
            {
                var conditions = com.Track(com.Track(ws.Range[address]).FormatConditions);
                var fc = (Excel.FormatCondition)conditions.Add(Excel.XlFormatConditionType.xlCellValue, Excel.XlFormatConditionOperator.xlEqual, ReconWriter.Quote(value));
                com.Track(fc);
                com.Track(fc.Interior).Color = fill;
                com.Track(fc.Font).Color = text;
            }
            catch (COMException ex) { _log.Warn("Conditional format failed for " + address, ex); }
        }
    }
}
