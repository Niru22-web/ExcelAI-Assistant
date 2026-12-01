using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class RowFilterTests
    {
        private static double D(int m, int d) => new DateTime(2026, m, d).ToOADate();

        private static SourceTable Bills()
        {
            var headers = new[] { "Bill No", "Center", "Bill Date", "Amount", "Status", "Remarks" };
            var rows = new[]
            {
                new object[] { "B1", "Pune", D(4, 2), 12000.0, "Pending", "urgent" },
                new object[] { "B2", "pune ", D(4, 20), 8000.0, "Paid", null },
                new object[] { "B3", "Delhi", D(5, 5), "15,500", "Pending", "follow up" },       // amount as text
                new object[] { "B4", "Mumbai", "10/06/2026", 25000.0, "Partially Paid", "" },   // date as text
                new object[] { "B5", "Chennai", D(7, 1), 9999.0, "Pending", "Urgent call" },
                new object[] { null, null, null, null, null, null },                            // empty row
                new object[] { "B6", "Delhi", D(6, 30), 10000.0, "Disputed", null },
            };
            var t = new SourceTable { Name = "Bills", Headers = headers, NumberFormats = new[] { "General", "General", "dd-mm-yyyy", "#,##0", "General", "General" }, FirstDataRow = 2, Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static List<string> Run(bool all, params FilterCondition[] conds)
        {
            var t = Bills();
            var r = RowFilter.Apply(t, new FilterSpec { MatchAll = all, Conditions = conds.ToList() });
            return r.Rows.Select(i => (string)t.Rows[i, 0]).ToList();
        }

        private static FilterCondition C(string col, FilterOp op, string v = null, string v2 = null) => new FilterCondition { Column = col, Op = op, Value = v, Value2 = v2 };

        [Fact]
        public void TextOperatorsIgnoreCaseAndSpaces()
        {
            Assert.Equal(new[] { "B1", "B2" }, Run(true, C("Center", FilterOp.Equals, "PUNE")));
            Assert.Equal(new[] { "B1", "B5" }, Run(true, C("Remarks", FilterOp.Contains, "urgent")));
            Assert.Equal(new[] { "B4" }, Run(true, C("Status", FilterOp.StartsWith, "partial")));
            Assert.Equal(new[] { "B1", "B3", "B4", "B5" }, Run(true, C("Status", FilterOp.OneOf, "Pending, Partially Paid")));
            Assert.Equal(new[] { "B2", "B4", "B6" }, Run(true, C("Remarks", FilterOp.IsBlank)));
            Assert.Equal(new[] { "B2", "B6" }, Run(true, C("Status", FilterOp.NotOneOf, "Pending; Partially Paid")));
        }

        [Fact]
        public void NumbersIncludingTextNumbers()
        {
            Assert.Equal(new[] { "B1", "B3", "B4" }, Run(true, C("Amount", FilterOp.Greater, "10000")));
            Assert.Equal(new[] { "B1", "B3", "B4", "B6" }, Run(true, C("Amount", FilterOp.GreaterOrEqual, "10,000")));
            Assert.Equal(new[] { "B1", "B3", "B6" }, Run(true, C("Amount", FilterOp.Between, "10000", "20000")));
            Assert.Equal(new[] { "B6" }, Run(true, C("Amount", FilterOp.Equals, "10000")));
        }

        [Fact]
        public void DatesIncludingTextDates()
        {
            Assert.Equal(new[] { "B1", "B2", "B3" }, Run(true, C("Bill Date", FilterOp.Between, "01-04-2026", "31-05-2026")));
            Assert.Equal(new[] { "B4", "B5", "B6" }, Run(true, C("Bill Date", FilterOp.GreaterOrEqual, "01-06-2026")));
            Assert.Equal(new[] { "B5" }, Run(true, C("Bill Date", FilterOp.Equals, "01-07-2026")));
            Assert.Throws<UserFacingException>(() => Run(true, C("Bill Date", FilterOp.Greater, "soon")));
        }

        [Fact]
        public void AllOrAnyAndCounts()
        {
            var t = Bills();
            var spec = new FilterSpec
            {
                MatchAll = true,
                Conditions = { C("Status", FilterOp.Equals, "Pending"), C("Amount", FilterOp.Greater, "10000") }
            };
            var r = RowFilter.Apply(t, spec);
            Assert.Equal(new[] { "B1", "B3" }, r.Rows.Select(i => (string)t.Rows[i, 0]));
            Assert.Equal(new[] { 3, 3 }, r.PerCondition);
            Assert.Equal(6, r.RowsChecked);                       // the empty row is not counted
            Assert.Equal("Status equals Pending AND Amount greater than / after 10000", r.Description);
            spec.MatchAll = false;
            r = RowFilter.Apply(t, spec);
            Assert.Equal(new[] { "B1", "B3", "B4", "B5" }, r.Rows.Select(i => (string)t.Rows[i, 0]));
        }

        [Fact]
        public void ValidationAndHiddenRows()
        {
            Assert.Throws<UserFacingException>(() => Run(true, C("Nope", FilterOp.Equals, "x")));
            Assert.Throws<UserFacingException>(() => Run(true, C("Status", FilterOp.Equals, "")));
            Assert.Throws<UserFacingException>(() => Run(true, C("Amount", FilterOp.Between, "1")));
            var t = Bills();
            var r = RowFilter.Apply(t, new FilterSpec { Conditions = { C("Status", FilterOp.Equals, "Pending") }, ExcludedSheetRows = new HashSet<int> { 2 } });
            Assert.Equal(new[] { "B3", "B5" }, r.Rows.Select(i => (string)t.Rows[i, 0]));
            r = RowFilter.Apply(t, new FilterSpec { Conditions = { C("Status", FilterOp.Equals, "Cancelled") } });
            Assert.Empty(r.Rows);
            Assert.Single(r.Warnings);
        }

        [Fact]
        public void SavedFilterRoundTrip()
        {
            var spec = new FilterSpec { MatchAll = false, Conditions = { C("Status", FilterOp.OneOf, "Pending, Partial"), C("Amount", FilterOp.Between, "1000", "5000"), C("Remarks", FilterOp.IsBlank) } };
            var (name, back) = RowFilter.Deserialize(RowFilter.Serialize("Big pending\tbills", spec));
            Assert.Equal("Big pending bills", name);
            Assert.False(back.MatchAll);
            Assert.Equal(3, back.Conditions.Count);
            Assert.Equal(FilterOp.Between, back.Conditions[1].Op);
            Assert.Equal("5000", back.Conditions[1].Value2);
            Assert.Null(back.Conditions[2].Value);
        }
    }
}
