using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ExcelAI.Core.Models
{
    /// <summary>The time bucket the history is added up into.</summary>
    public enum ForecastPeriod { Auto, Day, Week, Month, Quarter, Year }

    /// <summary>Calendar arithmetic for periods (weeks start on Monday).</summary>
    public static class PeriodMath
    {
        public static DateTime Start(DateTime d, ForecastPeriod p)
        {
            d = d.Date;
            switch (p)
            {
                case ForecastPeriod.Day: return d;
                case ForecastPeriod.Week: return d.AddDays(-(((int)d.DayOfWeek + 6) % 7));
                case ForecastPeriod.Quarter: return new DateTime(d.Year, (d.Month - 1) / 3 * 3 + 1, 1);
                case ForecastPeriod.Year: return new DateTime(d.Year, 1, 1);
                default: return new DateTime(d.Year, d.Month, 1);
            }
        }

        public static DateTime Next(DateTime d, ForecastPeriod p, int count = 1) => p switch
        {
            ForecastPeriod.Day => d.AddDays(count),
            ForecastPeriod.Week => d.AddDays(7 * count),
            ForecastPeriod.Quarter => d.AddMonths(3 * count),
            ForecastPeriod.Year => d.AddYears(count),
            _ => d.AddMonths(count)
        };
    }

    /// <summary>The forecasting methods. Auto tries every one that the history is long enough for and keeps the most accurate.</summary>
    public enum ForecastModel { Auto, MovingAverage, LinearTrend, ExponentialSmoothing, HoltTrend, Seasonal }

    /// <summary>What to forecast: a date column and a value column of a table, optionally one forecast per group.</summary>
    public sealed class ForecastSpec
    {
        public string SourceName { get; set; }
        public string DateColumn { get; set; }
        public string ValueColumn { get; set; }
        /// <summary>Optional: one forecast per value of this column (plus the total).</summary>
        public string GroupColumn { get; set; }
        /// <summary>True: the values are added up per period (sales, cost, count); false: averaged (price, rate, balance).</summary>
        public bool Sum { get; set; } = true;
        public ForecastPeriod Period { get; set; } = ForecastPeriod.Auto;
        /// <summary>How many periods ahead.</summary>
        public int Horizon { get; set; } = 6;
        public ForecastModel Model { get; set; } = ForecastModel.Auto;
        /// <summary>Leave out the last period when it is clearly not complete yet (e.g. a month with data up to the 7th).</summary>
        public bool SkipPartialLast { get; set; } = true;
        /// <summary>Width of the low-high range, e.g. 0.8 = 80% of outcomes expected inside it.</summary>
        public double Confidence { get; set; } = 0.8;
        /// <summary>Groups beyond this many (largest totals first) are left out; the total still includes them.</summary>
        public int MaxGroups { get; set; } = 30;
    }

    /// <summary>How well one method predicted the held-back last part of the history.</summary>
    public sealed class ModelScore
    {
        public ForecastModel Model { get; set; }
        public string Name { get; set; }
        /// <summary>Mean absolute error on the held-back periods.</summary>
        public double Mae { get; set; }
        /// <summary>Sum of absolute errors / sum of actual values (0 = perfect).</summary>
        public double Wape { get; set; }
        /// <summary>1 - WAPE, at least 0.</summary>
        public double Accuracy => Math.Max(0, 1 - Wape);
        public bool Chosen { get; set; }
        /// <summary>Why the method was not tried (too little history), else null.</summary>
        public string Skipped { get; set; }
    }

    /// <summary>One forecast line: the total, or one group.</summary>
    public sealed class ForecastSeries
    {
        public string Name { get; set; }
        public bool IsTotal { get; set; }
        /// <summary>Start date of each history period.</summary>
        public List<DateTime> Periods { get; } = new List<DateTime>();
        public List<double> Actual { get; } = new List<double>();
        /// <summary>The chosen model's one-step-ahead fit of the history (null where it has none).</summary>
        public List<double?> Fitted { get; } = new List<double?>();
        /// <summary>Start date of each forecast period.</summary>
        public List<DateTime> FuturePeriods { get; } = new List<DateTime>();
        public List<double> Forecast { get; } = new List<double>();
        public List<double> Low { get; } = new List<double>();
        public List<double> High { get; } = new List<double>();
        public ForecastModel Model { get; set; }
        public string ModelName { get; set; }
        public string ModelDetail { get; set; }
        public List<ModelScore> Scores { get; } = new List<ModelScore>();
        public ModelScore Best => Scores.FirstOrDefault(s => s.Chosen);
        public double HistoryTotal => Actual.Sum();
        public double ForecastTotal => Forecast.Sum();
        /// <summary>Set when this line could not be forecast (too little history).</summary>
        public string Error { get; set; }
    }

    public sealed class ForecastResult
    {
        public ForecastSpec Spec { get; set; }
        public ForecastPeriod Period { get; set; }
        public List<ForecastSeries> Series { get; } = new List<ForecastSeries>();
        public List<string> Warnings { get; } = new List<string>();
        public int RowsUsed { get; set; }
        public int RowsSkipped { get; set; }
        public ForecastSeries Main => Series.FirstOrDefault();

        public static string Label(DateTime d, ForecastPeriod p) => p switch
        {
            ForecastPeriod.Day => d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture),
            ForecastPeriod.Week => "Week of " + d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture),
            ForecastPeriod.Quarter => $"Q{(d.Month - 1) / 3 + 1} {d.Year}",
            ForecastPeriod.Year => d.Year.ToString(CultureInfo.InvariantCulture),
            _ => d.ToString("MMM-yyyy", CultureInfo.InvariantCulture)
        };

        public static string Plural(ForecastPeriod p, int n) => p switch
        {
            ForecastPeriod.Day => n == 1 ? "day" : "days",
            ForecastPeriod.Week => n == 1 ? "week" : "weeks",
            ForecastPeriod.Quarter => n == 1 ? "quarter" : "quarters",
            ForecastPeriod.Year => n == 1 ? "year" : "years",
            _ => n == 1 ? "month" : "months"
        };
    }
}
