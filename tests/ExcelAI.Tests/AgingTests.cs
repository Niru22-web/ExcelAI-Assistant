using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class AgingTests
    {
        private static readonly DateTime AsOf = new DateTime(2026, 10, 31);
        private static double D(int daysBefore) => AsOf.AddDays(-daysBefore).ToOADate();

        private static SourceTable Bills()
        {
            var headers = new[] { "Bill No", "Customer", "Bill Date", "Due Date", "Balance", "Status" };
            var rows = new[]
            {
                new object[] { "B1", "Asha Traders", D(10), D(-20), 1000.0, "Pending" },     // not due (due in 20 days)
                new object[] { "B2", "Asha Traders", D(40), D(10), 2000.0, "Pending" },      // 10 days overdue
                new object[] { "B3", "Bala & Co", D(75), D(45), "1,500.50", "Partially Paid" }, // amount as text
                new object[] { "B4", "Bala & Co", D(130), D(100), 500.0, "Pending" },        // 100 -> 91-180
                new object[] { "B5", "asha traders ", D(260), "15/12/2025", 300.0, "Pending" }, // due date as text (dd/MM/yyyy), 320 days
                new object[] { "B6", "Chitra", D(30), D(0), 700.0, "Paid" },                // paid: left out by status
                new object[] { "B7", "Chitra", D(20), null, 250.0, "Pending" },             // no due date
                new object[] { "B8", "Chitra", D(70), D(40), 0.0, "Pending" },              // zero balance
            };
            var t = new SourceTable { Name = "Bills", Headers = headers, NumberFormats = new[] { "General", "General", "dd-mm-yyyy", "dd-mm-yyyy", "#,##0.00", "General" }, FirstDataRow = 2, Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static AgingSpec Spec() => new AgingSpec
        {
            DateColumn = "Due Date", Basis = AgingBasis.DueDate, AmountColumn = "Balance", GroupColumn = "Customer", AsOf = AsOf,
            Bounds = new List<int> { 30, 60, 90, 180 }
        };

        [Fact]
        public void BucketsFromBounds()
        {
            var b = AgingAnalyzer.MakeBuckets(new[] { 90, 30, 60, 30 });
            Assert.Equal(new[] { "Not due", "0-30 days", "31-60 days", "61-90 days", "Over 90 days" }, b.Select(x => x.Label));
            Assert.Equal(0, AgingAnalyzer.BucketOf(b, -1));
            Assert.Equal(1, AgingAnalyzer.BucketOf(b, 0));
            Assert.Equal(1, AgingAnalyzer.BucketOf(b, 30));
            Assert.Equal(2, AgingAnalyzer.BucketOf(b, 31));
            Assert.Equal(4, AgingAnalyzer.BucketOf(b, 91));
            Assert.True(AgingAnalyzer.TryParseBounds("15, 30; 45 60", out var parsed, out _));
            Assert.Equal(new[] { 15, 30, 45, 60 }, parsed);
            Assert.False(AgingAnalyzer.TryParseBounds("30, abc", out _, out var error));
            Assert.Contains("abc", error);
        }

        [Fact]
        public void DaysOverdueBucketsAndTotals()
        {
            var r = AgingAnalyzer.Analyze(Bills(), Spec());
            Assert.Equal(8, r.Records);
            Assert.Equal(1, r.NoDate);
            var byBill = r.Rows.ToDictionary(x => (string)Bills().Rows[x.Index, 0], x => x);
            Assert.Equal(-20, byBill["B1"].Days);
            Assert.Equal(10, byBill["B2"].Days);
            Assert.Equal(45, byBill["B3"].Days);
            Assert.Equal(100, byBill["B4"].Days);
            Assert.Equal((int)(AsOf - new DateTime(2025, 12, 15)).TotalDays, byBill["B5"].Days);   // text date read as a date
            Assert.Null(byBill["B7"].Days);
            Assert.Equal("Not due", r.BucketLabel(byBill["B1"].Bucket));
            Assert.Equal("Over 180 days", r.BucketLabel(byBill["B5"].Bucket));
            Assert.Equal("No date", r.BucketLabel(byBill["B7"].Bucket));
            Assert.Equal(1500.50, r.Buckets.Single(b => b.Label == "31-60 days").Amount, 6);   // amount stored as text
            Assert.Equal(1000 + 2000 + 1500.5 + 500 + 300 + 700 + 250 + 0, r.TotalAmount, 6);
            // Oldest first, no-date last.
            Assert.Equal("B5", Bills().Rows[r.Rows[0].Index, 0]);
            Assert.Null(r.Rows.Last().Days);
            Assert.Contains(r.Warnings, w => w.Contains("typed as text"));
            Assert.Contains(r.Warnings, w => w.Contains("stored as text"));
        }

        [Fact]
        public void GroupsIgnoreCaseAndSpacesAndAreLargestFirst()
        {
            var r = AgingAnalyzer.Analyze(Bills(), Spec());
            var asha = r.Groups.Single(g => g.Name == "Asha Traders");
            Assert.Equal(3, asha.Records);                       // "asha traders " joins "Asha Traders"
            Assert.Equal(3300, asha.Total, 6);
            Assert.Equal("Asha Traders", r.Groups[0].Name);       // largest total first
            Assert.Equal(r.MaxDays, asha.MaxDays);
            int over180 = r.Buckets.FindIndex(b => b.Label == "Over 180 days");
            Assert.Equal(300, asha.Amounts[over180], 6);
            var chitra = r.Groups.Single(g => g.Name == "Chitra");
            Assert.Equal(250, chitra.Amounts[r.Buckets.Count], 6); // last slot = No date
        }

        [Fact]
        public void StatusFilterAndZeroBalancesLeaveRowsOut()
        {
            var spec = Spec();
            spec.StatusColumn = "Status";
            spec.IncludeStatuses = new HashSet<string> { "PENDING", "PARTIALLY PAID" };
            spec.SkipZeroAmounts = true;
            var r = AgingAnalyzer.Analyze(Bills(), spec);
            Assert.Equal(6, r.Records);          // B6 paid and B8 zero balance left out
            Assert.Equal(2, r.FilteredOut);
            Assert.True(AgingAnalyzer.LooksClosed("Paid"));
            Assert.True(AgingAnalyzer.LooksClosed("Closed"));
            Assert.False(AgingAnalyzer.LooksClosed("Partially Paid"));
            Assert.False(AgingAnalyzer.LooksClosed("Unpaid"));
            Assert.False(AgingAnalyzer.LooksClosed("Pending"));
        }

        [Fact]
        public void InvoiceDatePlusCreditPeriod()
        {
            var spec = Spec();
            spec.DateColumn = "Bill Date";
            spec.Basis = AgingBasis.DocumentDate;
            spec.CreditDays = 30;
            var r = AgingAnalyzer.Analyze(Bills(), spec);
            var b2 = r.Rows.Single(x => (string)Bills().Rows[x.Index, 0] == "B2");
            Assert.Equal(10, b2.Days);                           // billed 40 days ago, 30 days credit
            Assert.Equal(D(10), b2.DueSerial.Value, 6);
            var b1 = r.Rows.Single(x => (string)Bills().Rows[x.Index, 0] == "B1");
            Assert.Equal(-20, b1.Days);
            Assert.Equal(0, r.NoDate);
        }

        [Fact]
        public void SuggestsColumns()
        {
            var t = Bills();
            var (date, basis) = AgingAnalyzer.SuggestDate(t);
            Assert.Equal("Due Date", date);
            Assert.Equal(AgingBasis.DueDate, basis);
            Assert.Equal("Balance", AgingAnalyzer.SuggestAmount(t));
            Assert.Equal("Customer", AgingAnalyzer.SuggestGroup(t));
            Assert.Equal("Status", AgingAnalyzer.SuggestStatus(t));
        }

        [Fact]
        public void MissingDateColumnIsExplained()
        {
            var spec = Spec();
            spec.DateColumn = "Nope";
            var ex = Assert.Throws<UserFacingException>(() => AgingAnalyzer.Analyze(Bills(), spec));
            Assert.Contains("Nope", ex.Message);
        }
    }
}
