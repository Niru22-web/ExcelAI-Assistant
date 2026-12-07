using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class ForecastTests
    {
        /// <summary>Monthly rows: dates as Excel serials, values, optional group.</summary>
        private static (List<object> d, List<object> v, List<object> g) Monthly(int months, Func<int, double> value, string group = null, DateTime? start = null)
        {
            var s = start ?? new DateTime(2023, 4, 1);
            var d = new List<object>(); var v = new List<object>(); var g = new List<object>();
            for (int i = 0; i < months; i++)
            {
                // Two transactions per month (5th and 25th) that add up to the month's value.
                var m = s.AddMonths(i);
                d.Add(new DateTime(m.Year, m.Month, 5).ToOADate()); v.Add(value(i) * 0.4); g.Add(group);
                d.Add(new DateTime(m.Year, m.Month, 25).ToOADate()); v.Add(value(i) * 0.6); g.Add(group);
            }
            return (d, v, g);
        }

        [Fact]
        public void SeasonalHistoryPicksTheSeasonalModelAndRepeatsThePattern()
        {
            // 3 years of a clear yearly pattern on a gentle upward trend.
            double[] pattern = { 100, 120, 90, 80, 110, 150, 170, 160, 130, 115, 105, 140 };
            var (d, v, _) = Monthly(36, i => pattern[i % 12] + i * 2);
            var r = Forecaster.Run(d, v, null, new ForecastSpec { DateColumn = "Date", ValueColumn = "Sales", Horizon = 12 });
            Assert.Equal(ForecastPeriod.Month, r.Period);
            var s = r.Main;
            Assert.Equal(36, s.Actual.Count);
            Assert.Equal(ForecastModel.Seasonal, s.Model);
            Assert.Equal(12, s.Forecast.Count);
            Assert.Equal(new DateTime(2026, 4, 1), s.FuturePeriods[0]);
            // The peak month (index 6 of the pattern) stays the peak, a year further on the trend.
            int peak = s.Forecast.IndexOf(s.Forecast.Max());
            Assert.Equal(6, peak);
            Assert.InRange(s.Forecast[6], 170 + 42 * 2 - 15, 170 + 42 * 2 + 15);
            Assert.All(Enumerable.Range(0, 12), k => Assert.True(s.Low[k] <= s.Forecast[k] && s.Forecast[k] <= s.High[k]));
            Assert.True(s.High[11] - s.Low[11] > s.High[0] - s.Low[0]);   // the range widens further out
            Assert.True(s.Best.Accuracy > 0.9);
            Assert.Contains(s.Scores, x => x.Model == ForecastModel.LinearTrend && x.Skipped == null);
        }

        [Fact]
        public void StraightLineHistoryIsExtendedByTheTrend()
        {
            var (d, v, _) = Monthly(12, i => 1000 + 50 * i);
            var r = Forecaster.Run(d, v, null, new ForecastSpec { DateColumn = "Date", ValueColumn = "Sales", Horizon = 3 });
            var s = r.Main;
            Assert.Contains(s.Model, new[] { ForecastModel.LinearTrend, ForecastModel.HoltTrend });
            Assert.InRange(s.Forecast[0], 1590, 1610);
            Assert.Contains(s.Scores, x => x.Model == ForecastModel.Seasonal && x.Skipped != null);   // 12 months is not 2 years
            Assert.Equal("Apr-2024", ForecastResult.Label(s.FuturePeriods[0], r.Period));
        }

        [Fact]
        public void AnIncompleteLastMonthIsLeftOutAndGroupsGetTheirOwnForecast()
        {
            var (d, v, g) = Monthly(10, i => 500, "Pune");
            var (d2, v2, g2) = Monthly(10, i => 200 + 10 * i, "Goa");
            d.AddRange(d2); v.AddRange(v2); g.AddRange(g2);
            // Only the 3rd of the 11th month so far.
            d.Add(new DateTime(2024, 2, 3).ToOADate()); v.Add(40.0); g.Add("Pune");
            // A row without a number is skipped, not an error.
            d.Add(new DateTime(2024, 1, 9).ToOADate()); v.Add("n/a"); g.Add("Pune");
            var r = Forecaster.Run(d, v, g, new ForecastSpec { DateColumn = "Date", ValueColumn = "Amount", GroupColumn = "Center", Horizon = 2 });
            Assert.Equal(3, r.Series.Count);
            Assert.Equal("Total", r.Main.Name);
            Assert.Equal(10, r.Main.Actual.Count);
            Assert.Equal(new DateTime(2024, 2, 1), r.Main.FuturePeriods[0]);
            Assert.Contains(r.Warnings, w => w.Contains("Feb-2024") && w.Contains("incomplete"));
            Assert.Contains(r.Warnings, w => w.Contains("1 row(s)"));
            var pune = r.Series.Single(x => x.Name == "Pune");
            Assert.InRange(pune.Forecast[0], 499, 501);
            var goa = r.Series.Single(x => x.Name == "Goa");
            Assert.True(goa.Forecast[0] > 280);
            Assert.InRange(r.Main.Actual[0], 699.99, 700.01);
        }

        [Fact]
        public void ShortHistoryAndPeriodChoice()
        {
            var (d, v, _) = Monthly(3, i => 10);
            var ex = Assert.Throws<ArgumentException>(() => Forecaster.Run(d, v, null, new ForecastSpec { DateColumn = "D", ValueColumn = "V" }));
            Assert.Contains("at least 4", ex.Message);

            // Text dates and amounts (dd-MM-yyyy, "1,200"), forecast by quarter.
            var dates = new List<object>(); var vals = new List<object>();
            for (int i = 0; i < 24; i++) { dates.Add(new DateTime(2024, 1, 1).AddMonths(i).ToString("dd-MM-yyyy")); vals.Add((1000 + i).ToString("N0", System.Globalization.CultureInfo.InvariantCulture)); }
            var q = Forecaster.Run(dates, vals, null, new ForecastSpec { DateColumn = "D", ValueColumn = "V", Period = ForecastPeriod.Quarter, Horizon = 2 });
            Assert.Equal(8, q.Main.Actual.Count);
            Assert.Equal(1000 + 1001 + 1002, q.Main.Actual[0]);
            Assert.Equal("Q1 2026", ForecastResult.Label(q.Main.FuturePeriods[0], q.Period));

            // Daily data over 3 weeks: too short for months, so it is forecast by day.
            var days = Enumerable.Range(0, 21).Select(i => (object)new DateTime(2026, 3, 1).AddDays(i).ToOADate()).ToList();
            Assert.Equal(ForecastPeriod.Day, Forecaster.ChoosePeriod(days.Select(x => DateTime.FromOADate((double)x)).ToList()));
            Assert.Equal(new DateTime(2025, 4, 1), Forecaster.ToDate("FY 2025-26"));
        }

        [Fact]
        public void AChosenModelIsUsedAsAsked()
        {
            var (d, v, _) = Monthly(12, i => 1000 + 50 * i);
            var r = Forecaster.Run(d, v, null, new ForecastSpec { DateColumn = "D", ValueColumn = "V", Model = ForecastModel.MovingAverage, Horizon = 2 });
            Assert.Equal(ForecastModel.MovingAverage, r.Main.Model);
            Assert.InRange(r.Main.Forecast[0], 1499, 1501);   // average of 1450, 1500, 1550
            Assert.Single(r.Main.Scores);
        }
    }
}
