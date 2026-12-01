using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.Reports;
using Xunit;

namespace ExcelAI.Tests
{
    public class ReportTests
    {
        private static readonly string[] Employees = { "Asha", "Ravi", "Meena", "Kiran", "John" };

        /// <summary>Sales data plus Employee, Customer (many values) and Bill/Paid amounts.</summary>
        private static DatasetSnapshot Data(int n = 2400)
        {
            var baseData = TestData.Sales(n, 9);
            var rnd = new Random(5);
            var rows = Enumerable.Range(0, n).Select(i =>
            {
                double amount = (double)baseData.Columns[5][i];
                double paid = rnd.Next(4) == 0 ? Math.Round(amount * 0.5, 2) : amount;
                return new object[]
                {
                    baseData.Columns[0][i], baseData.Columns[1][i], baseData.Columns[2][i], baseData.Columns[3][i], baseData.Columns[4][i],
                    amount, baseData.Columns[6][i], Employees[rnd.Next(Employees.Length)], "CUST" + rnd.Next(1, 60).ToString("000"), paid
                };
            }).ToArray();
            // Make one ID appear twice: once voided, once refunded.
            rows[1][0] = rows[0][0]; rows[0][4] = "Void"; rows[1][4] = "Refund"; rows[1][5] = -100.0;
            return TestData.Build(new[] { "Txn ID", "Txn Date", "Center", "Department", "Status", "Amount", "Qty", "Employee Name", "Customer", "Paid Amount" }, rows,
                new[] { "@", "dd-mm-yyyy", "General", "General", "General", "#,##0.00", "0", "General", "General", "#,##0.00" });
        }

        private static readonly DatasetSnapshot Snap = Data();
        private static readonly DatasetProfile Profile = new DatasetProfiler().Profile(Snap);
        private static readonly ExcelCapabilities M365 = ExcelCapabilities.ForLevel(ExcelVersionLevel.Microsoft365);

        private static List<Recommendation> Recs() =>
            new ReportRecommendationRule().Evaluate(Profile, new RecommendationContext { Capabilities = M365 }).ToList();

        private static ReportDocument Build(ReportKind kind) =>
            new ReportBuilder().Build(Recs().First(r => r.Report.Kind == kind).Report, Snap, Profile, M365);

        private static IEnumerable<int> Rows(Func<int, bool> f) => Enumerable.Range(0, Snap.RowCount).Where(f);
        private static double Amount(int r) => (double)Snap.Columns[5][r];
        private static string Str(int c, int r) => (string)Snap.Columns[c][r];
        private static DateTime Date(int r) => DateTime.FromOADate((double)Snap.Columns[1][r]);

        [Fact]
        public void RecommendsTheStandardReports()
        {
            var titles = Recs().Select(r => r.Title).ToList();
            foreach (var t in new[] { "Financial MIS Report", "Monthly MIS Report", "Center-wise Performance Report", "Billing Pending Report",
                                      "Employee Name Productivity Report", "Collection Reconciliation Report", "Transaction Summary Report",
                                      "Amount Variance Analysis", "Top 10 and Bottom 10 Customer" })
                Assert.Contains(t, titles);
            Assert.All(Recs(), r => Assert.False(string.IsNullOrWhiteSpace(r.Explanation)));
        }

        [Fact]
        public void EveryReportBuildsAndEveryLiveFormulaIsValid()
        {
            var validator = new FormulaValidator(FunctionLibrary.BuiltIn);
            foreach (var rec in Recs())
            {
                var doc = new ReportBuilder().Build(rec.Report, Snap, Profile, M365);
                Assert.NotEmpty(doc.Tables);
                var layout = ReportLayoutEngine.Layout(doc, live: true);
                foreach (var block in layout.Blocks)
                    foreach (var cell in block.Content)
                    {
                        if (!(cell is string s) || !s.StartsWith("=")) continue;
                        Assert.DoesNotContain("{L}", s);
                        Assert.False(s.Contains("{C") || s.Contains("{H}") || s.Contains("{COL") || s.Contains("{TOT") || s.Contains("{P"), $"{rec.Title}: unresolved token in {s}");
                        var check = validator.Check(s, M365);
                        Assert.True(check.IsValid, $"{rec.Title}: {s} -> {string.Join("; ", check.Issues.Select(i => i.Title))}");
                    }
                var values = ReportLayoutEngine.Layout(doc, live: false);
                Assert.DoesNotContain(values.Blocks.SelectMany(b => b.Content.Cast<object>()), c => c is string s && s.StartsWith("="));
            }
        }

        [Fact]
        public void CategoryPerformanceMatchesDirectTotals()
        {
            var doc = Build(ReportKind.CategoryPerformance);
            var t = doc.Tables[0];
            foreach (var row in t.Rows)
            {
                string center = (string)row.Cells[0].Value;
                var rows = Rows(r => string.Equals(Str(2, r), center, StringComparison.OrdinalIgnoreCase)).ToList();
                Assert.Equal((double)rows.Count, (double)row.Cells[1].Value);
                Assert.Equal(rows.Sum(Amount), (double)row.Cells[2].Value, 6);
                Assert.Equal(rows.Average(Amount), (double)row.Cells[3].Value, 6);
            }
            Assert.Equal(Rows(_ => true).Sum(Amount), (double)t.Total.Cells[2].Value, 6);
            Assert.Equal(1.0, (double)t.Total.Cells[4].Value, 6);
            Assert.Equal(1.0, (double)t.Rows[0].Cells[5].Value);            // sorted, rank 1 first
            Assert.Equal("Dec 2025", t.Columns[7].Header);                  // latest month
            var pune = t.Rows.First(r => (string)r.Cells[0].Value == "Pune");
            double dec = Rows(r => Str(2, r) == "Pune" && Date(r).Year == 2025 && Date(r).Month == 12).Sum(Amount);
            Assert.Equal(dec, (double)pune.Cells[7].Value, 6);
        }

        [Fact]
        public void MonthlyMisMatchesAndResolvesTokens()
        {
            var doc = Build(ReportKind.MonthlyMis);
            var monthly = doc.Tables[0];
            Assert.Equal(12, monthly.Rows.Count);
            for (int m = 1; m <= 12; m++)
                Assert.Equal(Rows(r => Date(r).Month == m).Sum(Amount), (double)monthly.Rows[m - 1].Cells[2].Value, 6);

            var layout = ReportLayoutEngine.Layout(doc, live: true);
            var body = layout.Blocks.First(b => b.Kind == BlockKind.TableBody);
            int row = body.Row;
            Assert.Equal($"=COUNTIFS(Data!$B$2:$B${Snap.RowCount + 1},\">=\"&A{row},Data!$B$2:$B${Snap.RowCount + 1},\"<\"&EDATE(A{row},1))", body.Content[0, 1]);
            Assert.Equal($"=IF(OR(C{row}=\"\",C{row}=0),\"\",(C{row + 1}-C{row})/ABS(C{row}))", body.Content[1, body.Columns - 1]);

            // Cross-tab uses the header cell for the month criteria.
            var cross = layout.Blocks.Where(b => b.Kind == BlockKind.TableBody).ElementAt(1);
            var header = layout.Blocks.Where(b => b.Kind == BlockKind.TableHeader).ElementAt(1);
            Assert.Contains($"\">=\"&B${header.Row}", (string)cross.Content[0, 1]);
            Assert.Equal(Rows(_ => true).Sum(Amount), (double)doc.Tables[1].Total.Cells.Last().Value, 6);
        }

        [Fact]
        public void PendingReportCountsPendingStatus()
        {
            var doc = Build(ReportKind.BillingPending);
            var t = doc.Tables[0];
            double pendingAmount = Rows(r => Str(4, r) == "Pending").Sum(Amount);
            Assert.Equal(pendingAmount, (double)t.Total.Cells[4].Value, 6);
            Assert.Equal((double)Rows(r => Str(4, r) == "Pending").Count(), (double)t.Total.Cells[2].Value);
            Assert.StartsWith("=COUNTIFS(", t.Rows[0].Cells[2].Formula.Replace("=SUM(", "="));
            var oldest = Rows(r => Str(4, r) == "Pending").Min(r => (double)Snap.Columns[1][r]);
            Assert.Equal(oldest, (double)t.Total.Cells.Last().Value);
        }

        [Fact]
        public void ReconciliationNetsRefundsAndFindsVoidRefundIds()
        {
            var doc = Build(ReportKind.Reconciliation);
            var t = doc.Tables[0];
            double gross = Rows(r => Str(4, r) != "Refund" && Str(4, r) != "Void").Sum(Amount);
            double refunds = Rows(r => Str(4, r) == "Refund").Sum(Amount);
            Assert.Equal(gross, (double)t.Total.Cells[1].Value, 6);
            Assert.Equal(refunds, (double)t.Total.Cells[2].Value, 6);
            Assert.Equal(gross + refunds, (double)t.Total.Cells[4].Value, 6);   // refunds are stored as negatives
            var ids = doc.Tables[1];
            Assert.Contains(ids.Rows, r => (string)r.Cells[0].Value == (string)Snap.Columns[0][0]);
        }

        [Fact]
        public void VarianceAndTopBottomAndProductivity()
        {
            var v = Build(ReportKind.Variance).Tables[0];
            var first = v.Rows[0];
            Assert.Equal((double)first.Cells[2].Value - (double)first.Cells[1].Value, (double)first.Cells[3].Value, 6);
            Assert.True(v.Rows.Zip(v.Rows.Skip(1), (a, b) => Math.Abs((double)a.Cells[3].Value) >= Math.Abs((double)b.Cells[3].Value)).All(x => x));

            var tb = Build(ReportKind.TopBottom);
            var top = tb.Tables[0];
            Assert.Equal(10, top.Rows.Count);
            var totals = Rows(_ => true).GroupBy(r => Str(8, r)).Select(g => g.Sum(Amount)).OrderByDescending(x => x).ToList();
            Assert.Equal(totals[0], (double)top.Rows[0].Cells[2].Value, 6);
            Assert.Equal(totals.Last(), (double)tb.Tables[1].Rows[0].Cells[2].Value, 6);

            var p = Build(ReportKind.EmployeeProductivity).Tables[0];
            Assert.Equal((double)Snap.RowCount, (double)p.Total.Cells[1].Value);
            Assert.Equal((double)Rows(r => Str(7, r) == (string)p.Rows[0].Cells[0].Value).Count(), (double)p.Rows[0].Cells[1].Value);
        }

        [Fact]
        public void RevenueExpenseWithTypeColumn()
        {
            var rows = new[]
            {
                new object[] { new DateTime(2025, 1, 5).ToOADate(), "Income", "Pune", 1000.0 },
                new object[] { new DateTime(2025, 1, 9).ToOADate(), "Expense", "Pune", 400.0 },
                new object[] { new DateTime(2025, 2, 1).ToOADate(), "Income", "Delhi", 700.0 },
                new object[] { new DateTime(2025, 2, 3).ToOADate(), "Expense", "Delhi", 900.0 },
                new object[] { new DateTime(2025, 2, 3).ToOADate(), "Income", "Pune", 300.0 },
            };
            var snap = TestData.Build(new[] { "Date", "Type", "Branch", "Amount" }, rows, new[] { "dd-mm-yyyy", "General", "General", "#,##0" });
            var profile = new DatasetProfiler().Profile(snap);
            var rec = new ReportRecommendationRule().Evaluate(profile, new RecommendationContext { Capabilities = M365 }).First(r => r.Report.Kind == ReportKind.RevenueExpense);
            var doc = new ReportBuilder().Build(rec.Report, snap, profile, M365);
            var monthly = doc.Tables[0];
            Assert.Equal(1000.0, (double)monthly.Rows[0].Cells[1].Value);
            Assert.Equal(400.0, (double)monthly.Rows[0].Cells[2].Value);
            Assert.Equal(1000.0, (double)monthly.Rows[1].Cells[1].Value);
            Assert.Equal(900.0, (double)monthly.Rows[1].Cells[2].Value);
            Assert.Equal(100.0, (double)monthly.Rows[1].Cells[3].Value, 6);
            Assert.Equal(2000.0 - 1300.0, (double)monthly.Total.Cells[3].Value, 6);
            Assert.Contains("SUM(SUMIFS(", monthly.Rows[0].Cells[1].Formula);
        }

        [Fact]
        public void LabelsThatLookLikeFormulasAreWrittenAsText()
        {
            var rows = Enumerable.Range(0, 30).Select(i => new object[] { i % 2 == 0 ? "-Online" : "=Cash", 10.0 * i }).ToArray();
            var snap = TestData.Build(new[] { "Payment Mode", "Amount" }, rows);
            var profile = new DatasetProfiler().Profile(snap);
            var req = new ReportRequest { Kind = ReportKind.TransactionSummary, Title = "T", Status = "Payment Mode", Measures = { "Amount" } };
            var layout = ReportLayoutEngine.Layout(new ReportBuilder().Build(req, snap, profile, M365), live: true);
            var body = layout.Blocks.First(b => b.Kind == BlockKind.TableBody);
            Assert.Equal("'-Online", body.Content[0, 0]);
            Assert.Equal("'=Cash", body.Content[1, 0]);
        }
    }
}
