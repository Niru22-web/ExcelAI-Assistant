using System;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class CleaningTests
    {
        private static DatasetSnapshot Messy()
        {
            var rows = new[]
            {
                new object[] { "M1", "  Pune ", "1,250.50", "15-04-2025", "paid" },
                new object[] { "M2", "pune", "₹2,000", "17/05/2025", "PAID" },
                new object[] { "M3", "Delhi  ", 300.0, "01-06-2025", "Pending" },
                new object[] { null, "   ", null, null, null },                            // blank after trim
                new object[] { "M1", "Pune", "1250.5", "15-04-2025", "Paid" },             // duplicate of row 0 after cleaning
                new object[] { "M4", "Pune", "(500)", "03-Jul-2025", "Paid" },
                new object[] { "M5", "Mumbai", "abc", "not a date", "Paid" },
            };
            return TestData.Build(new[] { "Master ID", "Center", "Amount", "Bill Date", "Status" }, rows);
        }

        [Fact]
        public void PlansEveryOperationInOrder()
        {
            var options = new CleaningOptions
            {
                TrimColumns = { "Center" },
                UnifyColumns = { "Center" },
                CaseColumns = { ["Status"] = TextCase.Proper },
                NumberColumns = { "Amount" },
                TextDateColumns = { "Bill Date" },
                RemoveBlankRows = true,
                RemoveDuplicates = true
            };
            var plan = new CleaningPlanner().Plan(Messy(), options);

            object After(int row, int col) => plan.Changes.Single(c => c.Row == row && c.Column == col).After;
            Assert.Equal("Pune", After(0, 1));
            Assert.Equal("Pune", After(1, 1));            // "pune" unified to the most common spelling
            Assert.Equal("Delhi", After(2, 1));           // non-breaking spaces trimmed
            Assert.Null(After(3, 1));                     // whitespace-only cell becomes empty
            Assert.Equal(1250.5, After(0, 2));
            Assert.Equal(2000.0, After(1, 2));
            Assert.Equal(-500.0, After(5, 2));
            Assert.DoesNotContain(plan.Changes, c => c.Row == 6 && c.Column == 2);    // "abc" left alone
            Assert.Equal(new DateTime(2025, 4, 15).ToOADate(), After(0, 3));
            Assert.Equal(new DateTime(2025, 5, 17).ToOADate(), After(1, 3));        // day-first detected from 15 and 17
            Assert.Equal(new DateTime(2025, 7, 3).ToOADate(), After(5, 3));
            Assert.Equal("Paid", After(1, 4));
            Assert.Contains(3, plan.DateFormatColumns);

            Assert.Equal(new[] { 3 }, plan.BlankRows);
            Assert.Equal(new[] { 4 }, plan.DuplicateRows);  // identical to row 0 only after trimming, numbers and dates
            Assert.True(plan.HasWork);
            Assert.Contains("Duplicate rows removed: 1", plan.Summary);
        }

        [Fact]
        public void DuplicateKeysAndCaseInsensitiveMatching()
        {
            var rows = new[]
            {
                new object[] { "A1", "x", 1.0 },
                new object[] { "a1", "y", 2.0 },
                new object[] { "B2", "x", 1.0 },
            };
            var data = TestData.Build(new[] { "ID", "Note", "Amount" }, rows);
            var byId = new CleaningPlanner().Plan(data, new CleaningOptions { RemoveDuplicates = true, DuplicateKeyColumns = { "ID" } });
            Assert.Equal(new[] { 1 }, byId.DuplicateRows);   // Excel's Remove Duplicates ignores case
            var allColumns = new CleaningPlanner().Plan(data, new CleaningOptions { RemoveDuplicates = true });
            Assert.Empty(allColumns.DuplicateRows);
        }

        [Theory]
        [InlineData("1,20,000", 120000.0)]
        [InlineData("$1,234.56", 1234.56)]
        [InlineData("12.5%", 0.125)]
        [InlineData("(1,000)", -1000.0)]
        [InlineData("1,250-", -1250.0)]
        [InlineData("Rs. 500", 500.0)]
        [InlineData(" 42 ", 42.0)]
        public void ParsesNumbersStoredAsText(string text, double expected)
        {
            Assert.True(CleaningPlanner.TryParseNumber(text, out double v));
            Assert.Equal(expected, v, 9);
        }

        [Theory]
        [InlineData("12-34")]
        [InlineData("1.2.3")]
        [InlineData("abc")]
        [InlineData("1,2")]
        public void RejectsNonNumbers(string text) => Assert.False(CleaningPlanner.TryParseNumber(text, out _));

        [Fact]
        public void DetectsMonthFirstDates()
        {
            var values = new object[] { "04/15/2025", "05/17/2025", "06/01/2025" };
            Assert.Equal(CleaningPlanner.DateOrder.MonthFirst, CleaningPlanner.DetectDateOrder(values, 3));
            Assert.True(CleaningPlanner.TryParseDate("06/01/2025", CleaningPlanner.DateOrder.MonthFirst, out var d));
            Assert.Equal(new DateTime(2025, 6, 1), d);
            Assert.False(CleaningPlanner.TryParseDate("31/02/2025", CleaningPlanner.DateOrder.DayFirst, out _));
        }

        [Theory]
        [InlineData("hello world", TextCase.Proper, "Hello World")]
        [InlineData("o'brien-smith", TextCase.Proper, "O'Brien-Smith")]
        [InlineData("Pune", TextCase.Upper, "PUNE")]
        public void ChangesCaseLikeExcel(string input, TextCase c, string expected) => Assert.Equal(expected, CleaningPlanner.ApplyCase(input, c));

        [Theory]
        [InlineData("00123", true)]
        [InlineData("12-04-2025", true)]
        [InlineData("=SUM(A1)", true)]
        [InlineData("-abc", true)]
        [InlineData("TRUE", true)]
        [InlineData("1/2", true)]
        [InlineData("Pune", false)]
        [InlineData("TXN000123", false)]
        public void KnowsWhichTextExcelWouldReinterpret(string s, bool expected) => Assert.Equal(expected, ExcelText.NeedsTextPrefix(s));

        [Fact]
        public void CombinesTablesByHeaderName()
        {
            var jan = new SourceTable { Name = "Jan", Headers = new[] { "ID", "Amount" }, Rows = new object[,] { { "A", 1.0 }, { "B", 2.0 } }, NumberFormats = new[] { "General", "#,##0" } };
            var feb = new SourceTable { Name = "Feb", Headers = new[] { "Amount", "ID", "Center" }, Rows = new object[,] { { 3.0, "C", "Pune" } } };
            var result = CombinePlanner.Combine(new[] { jan, feb });
            Assert.Equal(new[] { "Source", "ID", "Amount", "Center" }, result.Headers);
            Assert.Equal(3, result.RowCount);
            Assert.Equal("Feb", result.Rows[2, 0]);
            Assert.Equal("C", result.Rows[2, 1]);
            Assert.Equal(3.0, result.Rows[2, 2]);
            Assert.Null(result.Rows[0, 3]);
            Assert.Equal("#,##0", result.NumberFormats[2]);
            Assert.Contains(result.Warnings, w => w.StartsWith("Jan has no Center"));
        }
    }
}
