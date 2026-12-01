using System;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;
using ExcelAI.Dashboard;
using Xunit;

namespace ExcelAI.Tests
{
    public class DashboardTests
    {
        private static readonly DatasetSnapshot Snap = TestData.Sales(2000, 21);
        private static readonly DatasetProfile Profile = new DatasetProfiler().Profile(Snap);

        [Fact]
        public void SuggestsADashboardFromTheStrongestColumns()
        {
            var rec = new DashboardRecommendationRule().Evaluate(Profile, new RecommendationContext()).Single();
            var s = rec.Dashboard;
            Assert.Equal("Amount Dashboard", s.Title);
            Assert.Equal("Amount", s.Measure);
            Assert.Equal("Txn ID", s.CountField);
            Assert.Equal("Txn Date", s.Date);
            Assert.Equal("Center", s.Category);
            Assert.Equal("Status", s.Distribution);
            Assert.Null(s.TopField);                       // no column with more than 10 values except the ID
            Assert.Equal(new[] { "Center", "Status", "Department" }, s.SlicerFields);
            Assert.True(s.UseTimeline);
            Assert.Empty(DashboardPlanner.Validate(s, Profile));
        }

        [Fact]
        public void PreviewMatchesDirectCalculations()
        {
            var s = DashboardRecommendationRule.Suggest(Profile);
            var p = DashboardPlanner.Preview(s, Snap, Profile);
            var amounts = Enumerable.Range(0, Snap.RowCount).Select(r => (double)Snap.Columns[5][r]).ToList();
            Assert.Equal(amounts.Sum(), (double)p.Kpis.First(k => k.Label == "Total Amount").Value, 6);
            Assert.Equal(amounts.Average(), (double)p.Kpis.First(k => k.Label == "Average Amount").Value, 6);
            Assert.Equal(2000.0, (double)p.Kpis.First(k => k.Label == "Transactions").Value);

            var trend = p.Charts.First(c => c.Chart == ChartKind.Line);
            Assert.Equal(12, trend.Points.Count);
            Assert.Equal(amounts.Sum(), trend.Points.Sum(x => x.Value), 6);

            var byCenter = p.Charts.First(c => c.Title.EndsWith("by Center"));
            var pune = Enumerable.Range(0, Snap.RowCount).Where(r => (string)Snap.Columns[2][r] == "Pune").Sum(r => (double)Snap.Columns[5][r]);
            Assert.Equal(pune, byCenter.Points.Single(x => x.Label == "Pune").Value, 6);
            Assert.True(byCenter.Points.Zip(byCenter.Points.Skip(1), (a, b) => a.Value >= b.Value).All(x => x));
            Assert.Contains(p.Warnings, w => w.Contains("negative"));    // refunds are negative
        }

        [Fact]
        public void ValidationRejectsUnsuitableChoices()
        {
            var s = DashboardRecommendationRule.Suggest(Profile).Clone();
            s.Distribution = "Txn ID";
            s.Measure = "Center";
            s.SlicerFields.Add("Txn ID");
            s.SlicerFields.Add("Center");
            s.TopN = 1;
            var errors = DashboardPlanner.Validate(s, Profile);
            Assert.Contains(errors, e => e.Contains("pie or doughnut"));
            Assert.Contains(errors, e => e.Contains("must be numeric"));
            Assert.Contains(errors, e => e.Contains("too many for a slicer"));
            Assert.Contains(errors, e => e.Contains("used once"));
            Assert.Contains(errors, e => e.Contains("between 3 and 50"));
        }

        [Fact]
        public void CountOnlyDashboardWhenThereIsNoMeasure()
        {
            var rows = Enumerable.Range(0, 60).Select(i => new object[] { "T" + i, new[] { "Open", "Closed", "Hold" }[i % 3], new[] { "North", "South", "East", "West" }[i % 4] }).ToArray();
            var snap = TestData.Build(new[] { "Ticket ID", "Status", "Region" }, rows);
            var profile = new DatasetProfiler().Profile(snap);
            var s = DashboardRecommendationRule.Suggest(profile);
            Assert.Null(s.Measure);
            Assert.Equal("Transactions Dashboard", s.Title);
            var p = DashboardPlanner.Preview(s, snap, profile);
            Assert.Equal(60.0, (double)p.Kpis.Single(k => k.Label == "Transactions").Value);
            Assert.Equal("Region", s.Category);
            Assert.Equal(4.0, (double)p.Kpis.Single(k => k.Label == "Region count").Value);
            Assert.Equal(15.0, p.Charts.First(c => c.Title.Contains("Region")).Points.First().Value);
        }
    }
}
