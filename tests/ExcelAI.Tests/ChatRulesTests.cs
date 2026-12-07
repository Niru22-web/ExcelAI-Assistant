using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.LocalAI;
using Xunit;

namespace ExcelAI.Tests
{
    /// <summary>Forecast / trend / compare / "which is highest" wording and follow-up questions in the chat.</summary>
    public class ChatRulesTests
    {
        private static readonly DatasetSnapshot Snap = TestData.Sales(1200, 31);
        private static readonly DatasetProfile Profile = new DatasetProfiler().Profile(Snap);

        private static (ValidatedAction valid, AssistantAction raw) Ask(string text, AssistantAction previous = null)
        {
            var ctx = new IntentContext { Profile = Profile, Capabilities = ExcelCapabilities.ForLevel(ExcelVersionLevel.Microsoft365), Previous = previous };
            var a = new RuleBasedIntentEngine().Interpret(text, ctx);
            var (v, errors) = ActionValidator.Validate(a, Profile);
            Assert.True(v != null, $"'{text}' -> {a.Action}: {string.Join("; ", errors)}");
            return (v, a);
        }

        private static ValidatedAction Rules(string text, AssistantAction previous = null) => Ask(text, previous).valid;

        [Fact]
        public void ForecastWording()
        {
            var f = Rules("Forecast amount for the next 6 months");
            Assert.Equal(ActionType.Forecast, f.Type);
            Assert.Equal("Amount", f.Measure.Name);
            Assert.Equal(6, f.Horizon);
            Assert.Equal(ForecastPeriod.Month, f.Period);
            Assert.Equal("Txn Date", f.Date.Name);
            Assert.Empty(f.Conditions);

            var y = Rules("forecast revenue next year center wise");
            Assert.Equal(ActionType.Forecast, y.Type);
            Assert.Equal(12, y.Horizon);
            Assert.Equal("Center", y.GroupBy.Name);
            Assert.Equal("Amount", y.Measure.Name);

            var c = Rules("predict the number of transactions next quarter");
            Assert.Equal(Aggregation.Count, c.Aggregation);
            Assert.Equal(3, c.Horizon);

            var p = Rules("forecast amount for Pune");
            Assert.Equal(ForecastPeriod.Auto, p.Period);
            Assert.Contains(p.Conditions, x => x.Column.Name == "Center" && (string)x.Value == "Pune");

            var q = Rules("what will amount be in the next 2 quarters? show quarterly");
            Assert.Equal(ActionType.Forecast, q.Type);
            Assert.Equal(ForecastPeriod.Quarter, q.Period);
            Assert.Equal(2, q.Horizon);
        }

        [Fact]
        public void TrendWording()
        {
            var t = Rules("monthly trend of amount");
            Assert.Equal(ActionType.Trend, t.Type);
            Assert.Equal(ForecastPeriod.Month, t.Period);
            Assert.Equal("Amount", t.Measure.Name);

            var g = Rules("month-on-month growth in amount for Pune");
            Assert.Equal(ActionType.Trend, g.Type);
            Assert.Contains(g.Conditions, x => x.Column.Name == "Center" && (string)x.Value == "Pune");

            var q = Rules("quarterly amount by center");
            Assert.Equal(ActionType.Trend, q.Type);
            Assert.Equal(ForecastPeriod.Quarter, q.Period);
            Assert.Equal("Center", q.GroupBy.Name);

            var avg = Rules("average amount per month");
            Assert.Equal(ActionType.Trend, avg.Type);
            Assert.Equal(Aggregation.Sum, avg.Aggregation);   // the average of the monthly totals is given in the answer

            // Reports and pivots keep their own meaning.
            Assert.Equal(ActionType.CreateReport, Rules("Create a monthly summary report").Type);
            Assert.Equal(ActionType.CreatePivot, Rules("make a pivot of amount by department").Type);
        }

        [Fact]
        public void ComparePeriodsWording()
        {
            var c = Rules("compare amount Jan 2025 vs Feb 2025");
            Assert.Equal(ActionType.ComparePeriods, c.Type);
            Assert.Equal(new[] { "Jan 2025", "Feb 2025" }, c.Ranges.Select(r => r.Label).ToArray());
            Assert.Empty(c.Conditions);

            var rel = Rules("this month vs last month");
            Assert.Equal(ActionType.ComparePeriods, rel.Type);
            var max = Profile.Column("Txn Date").Dates.Max;
            Assert.Equal(new DateTime(max.Year, max.Month, 1), rel.Ranges[0].From);
            Assert.Equal(new DateTime(max.Year, max.Month, 1).AddMonths(-1), rel.Ranges[1].From);

            var q = Rules("Q1 2025 vs Q2 2025 amount by department");
            Assert.Equal(new[] { "Q1 2025", "Q2 2025" }, q.Ranges.Select(r => r.Label).ToArray());
            Assert.Equal("Department", q.GroupBy.Name);

            var m = Rules("how did March compare with April for Mumbai");
            Assert.Equal(ActionType.ComparePeriods, m.Type);
            Assert.Contains(m.Conditions, x => x.Column.Name == "Center" && (string)x.Value == "Mumbai");

            // A date range is a filter, not a comparison.
            Assert.NotEqual(ActionType.ComparePeriods, Rules("total amount between Jan 2025 and Mar 2025").Type);
            Assert.Equal(ActionType.Calculate, Rules("total amount in 2025").Type);
        }

        [Fact]
        public void WhichIsHighestOrLowest()
        {
            var h = Rules("which center has the highest amount?");
            Assert.Equal(ActionType.Summarize, h.Type);
            Assert.Equal("Center", h.GroupBy.Name);
            Assert.Equal("Amount", h.Measure.Name);
            Assert.False(h.Ascending);
            Assert.True(h.TopN > 0);

            var l = Rules("which department has the lowest sales");
            Assert.True(l.Ascending);
            Assert.Equal("Department", l.GroupBy.Name);

            var c = Rules("which center has the most transactions");
            Assert.Equal(Aggregation.Count, c.Aggregation);

            var b = Rules("bottom 3 centers by amount");
            Assert.True(b.Ascending);
            Assert.Equal(3, b.TopN);
        }

        [Fact]
        public void FollowUpsChangeThePreviousQuestion()
        {
            var (first, raw) = Ask("total amount for Pune");
            Assert.Equal(ActionType.Calculate, first.Type);

            var (mumbai, raw2) = Ask("now only for Mumbai", raw);
            Assert.Equal(ActionType.Calculate, mumbai.Type);
            Assert.Equal("Amount", mumbai.Measure.Name);
            Assert.Single(mumbai.Conditions);
            Assert.Equal("Mumbai", mumbai.Conditions[0].Value);

            var byMonth = Rules("same by month", raw2);
            Assert.Equal(ActionType.Trend, byMonth.Type);
            Assert.Equal("Mumbai", byMonth.Conditions.Single().Value);

            var byDept = Rules("same by department", raw2);
            Assert.Equal(ActionType.Summarize, byDept.Type);
            Assert.Equal("Department", byDept.GroupBy.Name);

            var fc = Rules("forecast it", raw2);
            Assert.Equal(ActionType.Forecast, fc.Type);
            Assert.Equal("Mumbai", fc.Conditions.Single().Value);

            var avg = Rules("what about the average?", raw2);
            Assert.Equal(Aggregation.Average, avg.Aggregation);

            var all = Rules("same without filter", raw2);
            Assert.Empty(all.Conditions);

            // A short answer that is only a value.
            Assert.Equal("Delhi", Rules("Delhi?", raw2).Conditions.Single().Value);

            // A new full question is not treated as a follow-up.
            var fresh = Rules("Find duplicate txn ids", raw2);
            Assert.Equal(ActionType.FindDuplicates, fresh.Type);
            var cw = Rules("Show me center-wise revenue", raw2);
            Assert.Equal(ActionType.Summarize, cw.Type);
            Assert.Empty(cw.Conditions);

            var (_, sumRaw) = Ask("center wise amount");
            var top = Rules("top 3", sumRaw);
            Assert.Equal(3, top.TopN);
            Assert.Equal("Center", top.GroupBy.Name);
        }

        [Fact]
        public void PeriodTotalsAndWindowsAddUp()
        {
            var q = new QueryEngine(Snap);
            var date = Profile.Column("Txn Date");
            var amount = Profile.Column("Amount");
            var months = q.PeriodTotals(date, amount, Aggregation.Sum, new List<Condition>(), ForecastPeriod.Month);
            Assert.Equal(12, months.Count);
            Assert.Equal(q.Calculate(amount, Aggregation.Sum, new List<Condition>()).value, months.Sum(m => m.Value), 4);
            Assert.True(ActionValidator.TryPeriodRange("2025-03", out var march));
            var (v, rows) = q.Calculate(amount, Aggregation.Sum, QueryEngine.Window(date, march));
            Assert.Equal(months[2].Value, v, 4);
            Assert.Equal(months[2].Rows, rows);
        }
    }
}
