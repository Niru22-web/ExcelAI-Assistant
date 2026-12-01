using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class BudgetTests
    {
        private static double D(int y, int m, int d) => new DateTime(y, m, d).ToOADate();

        private static SourceTable Table(string name, string[] headers, params object[][] rows)
        {
            var t = new SourceTable { Name = name, Headers = headers, FirstDataRow = 2, NumberFormats = headers.Select(h => "General").ToArray(), Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        // Expense transactions, Apr-Jun 2026 (plus one in July, outside a Q1 period).
        private static SourceTable Actuals()
        {
            var t = Table("Expenses", new[] { "Voucher Date", "Account Head", "Narration", "Amount" },
                new object[] { D(2026, 4, 5), "Rent", "April rent", 50000.0 },
                new object[] { D(2026, 5, 5), "Rent", "May rent", 50000.0 },
                new object[] { D(2026, 6, 5), "Rent", "June rent", 50000.0 },
                new object[] { D(2026, 4, 20), "Travel", "Flights", 30000.0 },
                new object[] { D(2026, 5, 18), "travel ", "Hotel", "45,000" },        // spelling and text amount
                new object[] { D(2026, 6, 2), "Travel", "Taxi", 12000.0 },
                new object[] { D(2026, 4, 9), "Electricity", "Bill", 9500.0 },
                new object[] { D(2026, 5, 9), "Electricity", "Bill", 10200.0 },
                new object[] { D(2026, 6, 9), "Electricity", "Bill", 10100.0 },
                new object[] { D(2026, 5, 30), "Repairs", "AC repair", 8000.0 },       // no budget
                new object[] { D(2026, 7, 5), "Rent", "July rent", 50000.0 });
            t.NumberFormats[0] = "dd-mm-yyyy";
            return t;
        }

        // Budget with one column per month (no year: Apr..Mar of the financial year).
        private static SourceTable MonthlyBudget() => Table("Budget", new[] { "Account Head", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar", "Total" },
            new object[] { "Rent", 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 50000.0, 600000.0 },
            new object[] { "Travel", 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 20000.0, 240000.0 },
            new object[] { "Electricity", 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 10000.0, 120000.0 },
            new object[] { "Training", 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 5000.0, 60000.0 });

        private static BudgetLine Line(BudgetResult r, string head) => r.Lines.Single(l => string.Equals(l.Keys[0], head, StringComparison.OrdinalIgnoreCase));

        [Theory]
        [InlineData("Apr", 4)]
        [InlineData("April Budget", 4)]
        [InlineData("Apr-26", 202604)]
        [InlineData("Apr'26", 202604)]
        [InlineData("September 2026", 202609)]
        [InlineData("2026-05", 202605)]
        [InlineData("05/2026", 202605)]
        [InlineData("Budget (₹) Jun-26", 202606)]
        [InlineData("Marketing", -1)]
        [InlineData("Amount", -1)]
        [InlineData("Total", -1)]
        public void ParsesMonthHeaders(string header, int expected) => Assert.Equal(expected, BudgetAnalyzer.ParseMonth(header));

        [Fact]
        public void SuggestsColumnsAndLayout()
        {
            var spec = BudgetAnalyzer.Suggest(Actuals(), MonthlyBudget());
            Assert.Equal("Account Head", spec.Groups.Single().A);
            Assert.Equal("Account Head", spec.Groups.Single().B);
            Assert.Equal("Amount", spec.ActualAmount);
            Assert.Equal("Voucher Date", spec.ActualDate);
            Assert.Equal(BudgetLayout.MonthColumns, spec.Layout);
            Assert.Equal(12, spec.MonthColumns.Count);
            Assert.DoesNotContain("Total", spec.MonthColumns);
            Assert.Equal(BudgetNature.Expense, spec.Nature);
        }

        [Fact]
        public void QuarterAgainstMonthlyBudget()
        {
            var spec = BudgetAnalyzer.Suggest(Actuals(), MonthlyBudget());
            spec.FromMonth = 202604; spec.ToMonth = 202606;
            var r = BudgetAnalyzer.Analyze(Actuals(), MonthlyBudget(), spec);
            Assert.Equal("Apr-26 to Jun-26", r.PeriodText);
            var rent = Line(r, "Rent");
            Assert.Equal(150000, rent.Budget, 6);
            Assert.Equal(150000, rent.Actual, 6);                     // July rent outside the period
            Assert.Equal("On track", rent.Status);
            var travel = Line(r, "Travel");
            Assert.Equal(60000, travel.Budget, 6);
            Assert.Equal(87000, travel.Actual, 6);                     // "travel " and the text amount counted
            Assert.Equal("Over budget", travel.Status);
            Assert.True(travel.Unfavourable);
            Assert.Equal(0.45, travel.VariancePercent.Value, 6);
            Assert.Equal("On track", Line(r, "Electricity").Status);   // 29,800 vs 30,000 within 5%
            Assert.Equal("No budget", Line(r, "Repairs").Status);
            Assert.Equal("Not spent", Line(r, "Training").Status);
            Assert.Equal("Travel", r.Lines[0].Keys[0]);                  // unfavourable, largest variance first
            Assert.Equal(3, r.Months.Count);
            Assert.Equal(new[] { "Apr-26", "May-26", "Jun-26" }, r.Months.Select(m => m.Label));
            Assert.Equal(85000, r.Months[0].Budget, 6);
            Assert.Equal(89500, r.Months[0].Actual, 6);
            Assert.Equal(r.TotalBudget, r.Months.Sum(m => m.Budget), 6);
            Assert.Contains(r.Warnings, w => w.Contains("outside the period"));
            Assert.Contains(r.Warnings, w => w.Contains("no budget"));
        }

        [Fact]
        public void SingleBudgetColumnAndIncome()
        {
            var actual = Table("Sales", new[] { "Region", "Revenue" },
                new object[] { "North", 1200000.0 }, new object[] { "South", 800000.0 }, new object[] { "East", 1010000.0 });
            var budget = Table("Targets", new[] { "Region", "Target" },
                new object[] { "North", 1000000.0 }, new object[] { "South", 1000000.0 }, new object[] { "East", 1000000.0 });
            var spec = BudgetAnalyzer.Suggest(actual, budget);
            Assert.Equal(BudgetLayout.SingleColumn, spec.Layout);
            Assert.Equal("Target", spec.BudgetAmount);
            Assert.Equal(BudgetNature.Income, spec.Nature);
            var r = BudgetAnalyzer.Analyze(actual, budget, spec);
            Assert.Equal("Below target", Line(r, "South").Status);
            Assert.True(Line(r, "South").Unfavourable);
            Assert.Equal("Above target", Line(r, "North").Status);
            Assert.Equal("On track", Line(r, "East").Status);
            Assert.False(r.HasMonths);
        }

        [Fact]
        public void BudgetRowsPerMonthAndTwoGroupColumns()
        {
            var actual = Table("Actual", new[] { "Date", "Center", "Head", "Amount" },
                new object[] { D(2026, 4, 3), "Pune", "Salary", 100000.0 },
                new object[] { D(2026, 4, 3), "Delhi", "Salary", 90000.0 },
                new object[] { D(2026, 5, 3), "Pune", "Salary", 110000.0 });
            var budget = Table("Plan", new[] { "Month", "Center", "Head", "Budget" },
                new object[] { "Apr-26", "Pune", "Salary", 100000.0 },
                new object[] { "Apr-26", "Delhi", "Salary", 100000.0 },
                new object[] { "May-26", "Pune", "Salary", 100000.0 },
                new object[] { "May-26", "Delhi", "Salary", 100000.0 });
            var spec = new BudgetSpec
            {
                ActualName = "Actual", BudgetName = "Plan", Groups = { new ColumnPair("Center", "Center"), new ColumnPair("Head", "Head") },
                ActualAmount = "Amount", ActualDate = "Date", Layout = BudgetLayout.MonthRows, BudgetAmount = "Budget", BudgetMonth = "Month"
            };
            var r = BudgetAnalyzer.Analyze(actual, budget, spec);
            var pune = r.Lines.Single(l => l.Label == "Pune / Salary");
            Assert.Equal(200000, pune.Budget, 6);
            Assert.Equal(210000, pune.Actual, 6);
            Assert.Equal("On track", pune.Status);
            var delhi = r.Lines.Single(l => l.Label == "Delhi / Salary");
            Assert.Equal("Under budget", delhi.Status);                 // 90,000 of 200,000
            Assert.Equal(new[] { "Apr-26", "May-26" }, r.Months.Select(m => m.Label));
            Assert.Equal(new List<int> { 202604, 202605 }, BudgetAnalyzer.AvailableMonths(actual, "Date", budget, spec));
        }

        [Fact]
        public void ExplainsMissingChoices()
        {
            var spec = BudgetAnalyzer.Suggest(Actuals(), MonthlyBudget());
            spec.FromMonth = 202606; spec.ToMonth = 202604;
            Assert.Throws<UserFacingException>(() => BudgetAnalyzer.Analyze(Actuals(), MonthlyBudget(), spec));
            spec = BudgetAnalyzer.Suggest(Actuals(), MonthlyBudget());
            spec.Groups.Clear();
            Assert.Throws<UserFacingException>(() => BudgetAnalyzer.Analyze(Actuals(), MonthlyBudget(), spec));
        }
    }
}
