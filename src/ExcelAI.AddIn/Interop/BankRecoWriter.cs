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
    /// Writes an amount-and-date (bank) reconciliation to a new sheet: matching summary, reconciliation statement
    /// (difference of the totals explained by the unmatched entries) and every entry with its match ID, rule and
    /// date difference as a filterable Excel Table. The source sheets are only read.
    /// </summary>
    internal sealed class BankRecoWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private const int RedFill = 0xCEC7FF, RedText = 0x06009C, AmberFill = 0x9CEBFF, AmberText = 0x005C9C, GreenFill = 0xCEEFC6, GreenText = 0x006100;
        private const string Money = "#,##0.00;[Red]-#,##0.00";

        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public BankRecoWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public static string RuleText(BankMatchRule rule, int window) => rule switch
        {
            BankMatchRule.Reference => "Reference",
            BankMatchRule.SameDate => "Amount, same date",
            BankMatchRule.NearDate => $"Amount, within {window} day(s)",
            BankMatchRule.Split => "Split payment",
            BankMatchRule.AmountDiffers => "Same reference, amount differs",
            _ => string.Empty
        };

        public static string StatusText(BankEntry e, BankMatchSpec spec) =>
            e.Rule == BankMatchRule.AmountDiffers ? "Amount differs" : e.Matched ? "Matched" : "Only in " + (e.IsA ? spec.NameA : spec.NameB);

        public OperationResult Write(Excel.Workbook wb, BankMatchResult r)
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
                    ws.Name = SheetNames.Unique(wb, $"BRS {TextUtil.Truncate(spec.NameA, 12)} vs {TextUtil.Truncate(spec.NameB, 12)}");
                    var window = _app.ActiveWindow;
                    if (window != null) { try { window.DisplayGridlines = false; } catch (COMException) { } }

                    ReconWriter.Set(ws, 1, 1, $"Bank reconciliation: {spec.NameA} vs {spec.NameB}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    string signs = spec.Signs == ReconSignMode.Opposite ? $"opposite signs ({spec.NameA} = -{spec.NameB})" : spec.Signs == ReconSignMode.IgnoreSign ? "sign ignored" : "same sign";
                    ReconWriter.Set(ws, 2, 1, $"Matched on reference, then amount ({signs}, tolerance {spec.Tolerance.ToString("0.##", CultureInfo.InvariantCulture)}) within {spec.DateWindow} day(s)"
                        + (spec.MaxGroup > 1 ? $", split payments up to {spec.MaxGroup} entries" : string.Empty) + $"  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;
                    int row = 4;

                    // ---- Matching summary ----
                    ReconWriter.Heading(ws, row++, "Matching summary", com);
                    var lines = new List<object[]> { new object[] { "How matched", "Matches", $"Entries in {spec.NameA}", $"Entries in {spec.NameB}", $"Amount ({spec.NameA})" } };
                    foreach (var rule in new[] { BankMatchRule.Reference, BankMatchRule.SameDate, BankMatchRule.NearDate, BankMatchRule.Split, BankMatchRule.AmountDiffers })
                    {
                        var ea = r.A.Where(e => e.Rule == rule).ToList();
                        var eb = r.B.Where(e => e.Rule == rule).ToList();
                        if (ea.Count + eb.Count == 0) continue;
                        lines.Add(new object[] { RuleText(rule, spec.DateWindow), ea.Select(e => e.MatchId).Distinct().Count(), ea.Count, eb.Count, ea.Sum(e => e.Amount) });
                    }
                    var ua = r.A.Where(e => !e.Matched).ToList();
                    var ub = r.B.Where(e => !e.Matched).ToList();
                    lines.Add(new object[] { "Only in " + spec.NameA, null, ua.Count, null, ua.Sum(e => e.Amount) });
                    lines.Add(new object[] { "Only in " + spec.NameB, null, null, ub.Count, ub.Sum(e => e.Amount) });
                    lines.Add(new object[] { "Total", r.Matches, r.A.Count, r.B.Count, r.A.Sum(e => e.Amount) });
                    int first = row + 1;
                    row = ReconWriter.Block(ws, row, lines, com, new[] { null, "#,##0", "#,##0", "#,##0", Money });
                    Bold(ws, row - 1, 5, com);
                    for (int i = first; i < row - 1; i++)
                    {
                        string label = Convert.ToString(com.Track((Excel.Range)ws.Cells[i, 1]).Value2, CultureInfo.InvariantCulture) ?? string.Empty;
                        if (label.StartsWith("Only in", StringComparison.Ordinal)) Fill(ws, i, 1, RedFill, RedText, com);
                        else if (label.StartsWith("Same reference", StringComparison.Ordinal)) Fill(ws, i, 1, AmberFill, AmberText, com);
                    }
                    row++;

                    // ---- Reconciliation statement ----
                    ReconWriter.Heading(ws, row++, "Reconciliation statement", com);
                    double totalA = r.A.Sum(e => e.Key), totalB = r.B.Sum(e => e.Key);
                    double onlyA = ua.Sum(e => e.Key), onlyB = ub.Sum(e => e.Key);
                    double differs = r.A.Where(e => e.Rule == BankMatchRule.AmountDiffers).Sum(e => e.Key) - r.B.Where(e => e.Rule == BankMatchRule.AmountDiffers).Sum(e => e.Key);
                    double unexplained = totalA - totalB - onlyA + onlyB - differs;
                    string bNote = spec.Signs == ReconSignMode.Opposite ? " (sign turned)" : spec.Signs == ReconSignMode.IgnoreSign ? " (without sign)" : string.Empty;
                    var st = new List<object[]>
                    {
                        new object[] { "Line", "Amount" },
                        new object[] { $"Total of {spec.NameA}" + (spec.Signs == ReconSignMode.IgnoreSign ? " (without sign)" : string.Empty), totalA },
                        new object[] { $"Total of {spec.NameB}{bNote}", totalB },
                        new object[] { "Difference", totalA - totalB },
                        new object[] { $"   explained by entries only in {spec.NameA}", onlyA },
                        new object[] { $"   less entries only in {spec.NameB}{bNote}", -onlyB },
                        new object[] { "   amount differences on the same reference", differs },
                        new object[] { "   within the matching tolerance", Math.Round(unexplained, 2) }
                    };
                    row = ReconWriter.Block(ws, row, st, com, new[] { null, Money });
                    row++;

                    // ---- Entries ----
                    ReconWriter.Heading(ws, row++, "Entries (unmatched first; filter Status or Match ID)", com);
                    int written = WriteEntries(ws, row, r, com);

                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    string status = $"{r.Matches:N0} match(es); {ua.Count:N0} only in {spec.NameA}, {ub.Count:N0} only in {spec.NameB}.";
                    var ok = OperationResult.Ok($"Created the bank reconciliation on the new sheet \"{ws.Name}\". {status}", ws.Name, "A1");
                    ok.Warnings.AddRange(r.Warnings);
                    _log.Info($"Bank reconciliation written to {ws.Name}: {status} ({written:N0} entries)");
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the bank reconciliation failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the bank reconciliation: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }

        /// <summary>Order on the sheet: only in A, only in B, amount differs, then the matches (A before B within a match).</summary>
        public static List<BankEntry> Ordered(BankMatchResult r)
        {
            int Group(BankEntry e) => !e.Matched ? (e.IsA ? 0 : 1) : e.Rule == BankMatchRule.AmountDiffers ? 2 : 3;
            return r.All.OrderBy(Group).ThenBy(e => e.Matched ? e.MatchId : 0).ThenBy(e => e.IsA ? 0 : 1).ThenBy(e => e.Date ?? double.MaxValue).ThenBy(e => e.Index).ToList();
        }

        private int WriteEntries(Excel.Worksheet ws, int top, BankMatchResult r, ComScope com)
        {
            var spec = r.Spec;
            var headers = new[] { "Status", "Match ID", "How matched", "Sheet", "Row", "Date", "Amount", "Reference", "Narration", "Days apart" };
            var entries = Ordered(r);
            int written = Math.Min(entries.Count, ExcelAddress.MaxRows - top);
            int cols = headers.Length, last = top + Math.Max(1, written);
            var head = new object[1, cols];
            for (int c = 0; c < cols; c++) head[0, c] = headers[c];
            com.Track(ws.Range[ExcelAddress.Range(top, 1, top, cols)]).Value2 = head;
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 6, last, 6)]).NumberFormat = "dd-mmm-yyyy";
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 7, last, 7)]).NumberFormat = Money;
            com.Track(ws.Range[ExcelAddress.Range(top + 1, 8, last, 8)]).NumberFormat = "@";
            const int chunk = 50_000;
            for (int start = 0; start < written; start += chunk)
            {
                int count = Math.Min(chunk, written - start);
                var block = new object[count, cols];
                for (int i = 0; i < count; i++)
                {
                    var e = entries[start + i];
                    block[i, 0] = StatusText(e, spec);
                    block[i, 1] = e.Matched ? "M" + e.MatchId.ToString("0000", CultureInfo.InvariantCulture) : null;
                    block[i, 2] = RuleText(e.Rule, spec.DateWindow);
                    block[i, 3] = ExcelText.ForValue2(e.IsA ? spec.NameA : spec.NameB);
                    block[i, 4] = e.SheetRow;
                    block[i, 5] = e.Date;
                    block[i, 6] = e.Amount;
                    block[i, 7] = e.RefDisplay == null ? null : ExcelText.ForValue2(Convert.ToString(e.RefDisplay, CultureInfo.InvariantCulture));
                    block[i, 8] = e.Text == null ? null : ExcelText.ForValue2(e.Text);
                    block[i, 9] = e.DayDiff.HasValue && e.Matched ? (object)Math.Abs(e.DayDiff.Value) : null;
                }
                var range = ws.Range[ExcelAddress.Range(top + 1 + start, 1, top + start + count, cols)];
                try { range.Value2 = block; } finally { Marshal.ReleaseComObject(range); }
            }
            if (written == 0) com.Track((Excel.Range)ws.Cells[top + 1, 1]).Value2 = "No entries";
            try
            {
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, last, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
            }
            catch (COMException ex) { _log.Warn("Bank reconciliation table formatting failed.", ex); }
            if (written > 0)
            {
                string status = ExcelAddress.Range(top + 1, 1, last, 1);
                Highlight(ws, status, "Only in " + spec.NameA, RedFill, RedText, com);
                Highlight(ws, status, "Only in " + spec.NameB, RedFill, RedText, com);
                Highlight(ws, status, "Amount differs", AmberFill, AmberText, com);
                Highlight(ws, status, "Matched", GreenFill, GreenText, com);
            }
            com.Track(com.Track(ws.Range[ExcelAddress.Range(4, 1, Math.Min(last, top + 2000), cols)]).Columns).AutoFit();
            for (int c = 1; c <= cols; c++)
            {
                var column = com.Track((Excel.Range)ws.Columns[c]);
                double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                if (w > 50) column.ColumnWidth = 50; else if (w < 9) column.ColumnWidth = 9;
            }
            return written;
        }

        private static void Bold(Excel.Worksheet ws, int row, int cols, ComScope com)
        {
            var range = com.Track(ws.Range[ExcelAddress.Range(row, 1, row, cols)]);
            com.Track(range.Font).Bold = true;
            com.Track(range.Interior).Color = 0xF2F2F2;
        }

        private static void Fill(Excel.Worksheet ws, int row, int col, int fill, int text, ComScope com)
        {
            var cell = com.Track((Excel.Range)ws.Cells[row, col]);
            com.Track(cell.Interior).Color = fill;
            com.Track(cell.Font).Color = text;
        }

        private void Highlight(Excel.Worksheet ws, string address, string value, int fill, int text, ComScope com)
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
