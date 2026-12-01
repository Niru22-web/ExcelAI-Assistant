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
    /// Writes the payroll register to a new sheet: one row per employee (earnings, gross, PF, ESIC, PT, TDS, other
    /// deductions, net pay, employer contributions, cost to company) with totals, and a statutory summary for the
    /// PF / ESIC / PT / TDS payments and the bank transfer. The salary sheet is only read.
    /// </summary>
    internal sealed class PayrollWriter
    {
        private const int Green = 0x417C10, Muted = 0x736859;
        private const string Money = "#,##0;[Red]-#,##0";
        private readonly Excel.Application _app;
        private readonly ILogger _log;

        public PayrollWriter(Excel.Application app, ILogger log) { _app = app; _log = log; }

        public OperationResult Write(Excel.Workbook wb, PayrollResult r)
        {
            if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so a new sheet cannot be added.");
            var s = r.Spec;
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
                    string month = s.Month.ToString("MMM-yyyy", CultureInfo.InvariantCulture);
                    ws.Name = SheetNames.Unique(wb, $"Payroll {month}");
                    ReconWriter.Set(ws, 1, 1, $"Payroll register: {month}", com);
                    var tf = com.Track(com.Track((Excel.Range)ws.Cells[1, 1]).Font); tf.Size = 16; tf.Bold = true; tf.Color = Green;
                    var rules = new List<string>();
                    if (s.Pf) rules.Add($"PF {s.PfRate:0.##}% of Basic{(s.DaColumn != null ? " + DA" : string.Empty)}{(s.PfCap ? $" up to {s.PfCeiling:N0}" : string.Empty)}, EPS {s.EpsRate:0.##}%");
                    if (s.Esic) rules.Add($"ESIC {s.EsicEmployeeRate:0.##}% / {s.EsicEmployerRate:0.##}% when gross <= {s.EsicCeiling:N0}");
                    if (!string.IsNullOrWhiteSpace(s.PtSlabs)) rules.Add($"PT {s.PtSlabs}");
                    rules.Add(s.Tds == TdsMode.None ? "no TDS" : s.Tds == TdsMode.FromColumn ? $"TDS from {s.TdsColumn}" : "TDS estimated (new regime)");
                    ReconWriter.Set(ws, 2, 1, string.Join("  |  ", rules) + $"  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}. Check the figures against the current rules before paying.", com);
                    var sf = com.Track(com.Track((Excel.Range)ws.Cells[2, 1]).Font); sf.Size = 9; sf.Color = Muted;

                    // ---- Register ----
                    int top = 4;
                    var headers = new List<string> { "Employee" };
                    if (s.IdColumn != null) headers.Add(s.IdColumn);
                    headers.AddRange(new[] { "Days in month", "Paid days" });
                    headers.AddRange(s.EarningColumns);
                    headers.Add("Gross earned");
                    if (s.Pf) headers.AddRange(new[] { "PF wages", "PF (employee)" });
                    if (s.Esic) headers.Add("ESIC (employee)");
                    headers.Add("Professional tax");
                    if (s.Tds != TdsMode.None) headers.Add("TDS");
                    headers.AddRange(s.DeductionColumns);
                    headers.AddRange(new[] { "Total deductions", "Net pay" });
                    if (s.Pf) headers.AddRange(new[] { "Employer EPF", "Employer EPS" });
                    if (s.Esic) headers.Add("Employer ESIC");
                    headers.AddRange(new[] { "Cost to company", "Notes" });
                    headers = ReconWriter.UniqueHeaders(headers);
                    int cols = headers.Count, n = r.Lines.Count;
                    var data = new object[n + 2, cols];
                    for (int c = 0; c < cols; c++) data[0, c] = ExcelText.ForValue2(headers[c]);
                    for (int i = 0; i < n; i++)
                    {
                        var l = r.Lines[i];
                        var row = new List<object> { ExcelText.ForValue2(l.Employee) };
                        if (s.IdColumn != null) row.Add(SheetLookup.Cell(l.Id));
                        row.AddRange(new object[] { l.DaysInMonth, l.PaidDays });
                        row.AddRange(l.Earnings.Cast<object>());
                        row.Add(l.Gross);
                        if (s.Pf) row.AddRange(new object[] { l.PfWages, l.PfEmployee });
                        if (s.Esic) row.Add(l.EsicEmployee);
                        row.Add(l.ProfessionalTax);
                        if (s.Tds != TdsMode.None) row.Add(l.Tds);
                        row.AddRange(l.OtherDeductions.Cast<object>());
                        row.AddRange(new object[] { l.TotalDeductions, l.NetPay });
                        if (s.Pf) row.AddRange(new object[] { l.EmployerEpf, l.EmployerEps });
                        if (s.Esic) row.Add(l.EmployerEsic);
                        row.Add(l.CostToCompany);
                        row.Add(l.Notes.Count == 0 ? null : string.Join("; ", l.Notes));
                        for (int c = 0; c < cols; c++) data[i + 1, c] = row[c];
                    }
                    // Totals: every money column (from "Days in month" on, except Paid days / Days and Notes).
                    int firstMoney = (s.IdColumn != null ? 2 : 1) + 2;
                    data[n + 1, 0] = "Total";
                    for (int c = firstMoney; c < cols - 1; c++) data[n + 1, c] = Enumerable.Range(1, n).Sum(i => data[i, c] is double d ? d : 0);
                    com.Track(ws.Range[ExcelAddress.Range(top + 1, firstMoney + 1, top + n + 1, cols - 1)]).NumberFormat = Money;
                    com.Track(ws.Range[ExcelAddress.Range(top, 1, top + n + 1, cols)]).Value2 = data;
                    try
                    {
                        var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(top, 1, top + n, cols)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                        try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
                    }
                    catch (COMException ex) { _log.Warn("Payroll table formatting failed.", ex); }
                    var total = com.Track(ws.Range[ExcelAddress.Range(top + n + 1, 1, top + n + 1, cols)]);
                    com.Track(total.Font).Bold = true;
                    com.Track(total.Interior).Color = 0xF2F2F2;
                    int netCol = headers.IndexOf("Net pay") + 1;
                    com.Track(com.Track(ws.Range[ExcelAddress.Range(top + 1, netCol, top + n + 1, netCol)]).Font).Bold = true;

                    // ---- Statutory summary ----
                    int row0 = top + n + 4;
                    ReconWriter.Heading(ws, row0++, "Payments due for the month", com);
                    var sum = new List<object[]> { new object[] { "Payment", "Employee share", "Employer share", "Total", "Employees" } };
                    if (s.Pf) sum.Add(new object[] { "Provident fund (EPF + EPS)", r.Lines.Sum(l => l.PfEmployee), r.Lines.Sum(l => l.EmployerEpf + l.EmployerEps), r.Lines.Sum(l => l.PfEmployee + l.EmployerEpf + l.EmployerEps), r.Lines.Count(l => l.PfEmployee > 0) });
                    if (s.Esic) sum.Add(new object[] { "ESIC", r.Lines.Sum(l => l.EsicEmployee), r.Lines.Sum(l => l.EmployerEsic), r.Lines.Sum(l => l.EsicEmployee + l.EmployerEsic), r.Lines.Count(l => l.EsicEmployee > 0) });
                    sum.Add(new object[] { "Professional tax", r.Lines.Sum(l => l.ProfessionalTax), null, r.Lines.Sum(l => l.ProfessionalTax), r.Lines.Count(l => l.ProfessionalTax > 0) });
                    if (s.Tds != TdsMode.None) sum.Add(new object[] { "TDS on salary", r.Lines.Sum(l => l.Tds), null, r.Lines.Sum(l => l.Tds), r.Lines.Count(l => l.Tds > 0) });
                    sum.Add(new object[] { "Net pay (bank transfer)", null, null, r.Lines.Sum(l => l.NetPay), r.Lines.Count });
                    sum.Add(new object[] { "Cost to company", null, null, r.Lines.Sum(l => l.CostToCompany), r.Lines.Count });
                    ReconWriter.Block(ws, row0, sum, com, new[] { null, Money, Money, Money, "#,##0" });

                    com.Track(com.Track(ws.Range[ExcelAddress.Range(top, 1, row0 + sum.Count, cols)]).Columns).AutoFit();
                    for (int c = 1; c <= cols; c++)
                    {
                        var column = com.Track((Excel.Range)ws.Columns[c]);
                        double w = Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture);
                        if (w > 40) column.ColumnWidth = 40; else if (w < 9) column.ColumnWidth = 9;
                    }
                    _app.Calculation = calc;
                    ws.Activate();
                    com.Track((Excel.Range)ws.Cells[1, 1]).Select();
                    var ok = OperationResult.Ok($"Created the payroll register \"{ws.Name}\" for {n:N0} employee(s): gross {r.Lines.Sum(l => l.Gross).ToString("N0", CultureInfo.CurrentCulture)}, net pay {r.Lines.Sum(l => l.NetPay).ToString("N0", CultureInfo.CurrentCulture)}.", ws.Name, "A1");
                    ok.Warnings.AddRange(r.Warnings);
                    _log.Info(ok.Message);
                    return ok;
                }
                catch (Exception ex)
                {
                    _log.Error("Writing the payroll failed.", ex);
                    if (ws != null) { try { ws.Delete(); } catch { } }
                    if (ex is COMException) return OperationResult.Fail("Excel could not write the payroll: " + ex.Message + " No changes were kept.");
                    throw;
                }
                finally
                {
                    try { if (_app.Calculation != calc) _app.Calculation = calc; } catch { }
                }
            }
        }
    }
}
