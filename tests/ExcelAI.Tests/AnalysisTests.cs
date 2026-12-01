using System;
using System.Diagnostics;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.Pivot;
using Xunit;
using Xunit.Abstractions;

namespace ExcelAI.Tests
{
    public class ProfilerTests
    {
        private readonly DatasetProfiler _profiler = new DatasetProfiler();

        [Fact]
        public void ClassifiesBusinessColumns()
        {
            var p = _profiler.Profile(TestData.Sales(2000));
            Assert.Equal(ColumnRole.Identifier, p.Column("Txn ID").Role);
            Assert.Equal(ColumnRole.Date, p.Column("Txn Date").Role);
            Assert.Equal(ColumnDataType.Date, p.Column("Txn Date").DataType);
            Assert.Equal(ColumnRole.Category, p.Column("Center").Role);
            Assert.Equal(SemanticTag.Location, p.Column("Center").Tag);
            Assert.Equal(SemanticTag.Status, p.Column("Status").Tag);
            Assert.Equal(ColumnRole.Measure, p.Column("Amount").Role);
            Assert.Equal(SemanticTag.Amount, p.Column("Amount").Tag);
            Assert.Equal(ColumnRole.Measure, p.Column("Qty").Role);
            Assert.Equal(2000, p.RowCount);
        }

        [Fact]
        public void NumericStatsMatchDirectCalculation()
        {
            var data = TestData.Sales(1500);
            var p = _profiler.Profile(data);
            var amounts = data.Columns[5].Cast<double>().ToArray();
            var s = p.Column("Amount").Numeric;
            Assert.Equal(amounts.Sum(), s.Sum, 6);
            Assert.Equal(amounts.Max(), s.Max);
            Assert.Equal(amounts.Min(), s.Min);
            Assert.Equal(amounts.Count(a => a < 0), s.NegativeCount);
            Assert.Equal(amounts.Average(), s.Mean, 6);
        }

        [Fact]
        public void PercentileMatchesExcelPercentileInc()
        {
            var sorted = new double[] { 1, 2, 3, 4, 10 };
            Assert.Equal(3, DatasetProfiler.Percentile(sorted, 0.5));
            Assert.Equal(2, DatasetProfiler.Percentile(sorted, 0.25));
            Assert.Equal(4, DatasetProfiler.Percentile(sorted, 0.75));
            Assert.Equal(6.4, DatasetProfiler.Percentile(new double[] { 1, 2, 3, 4, 10 }, 0.85), 6);
        }

        [Fact]
        public void DetectsDuplicateRowsBlankRowsAndDuplicateIds()
        {
            var rows = new[]
            {
                new object[] { "M1", "Pune", 100.0 },
                new object[] { "M2", "Delhi", 200.0 },
                new object[] { "M1", "Pune", 100.0 },   // exact duplicate of row 1
                new object[] { null, "  ", null },        // blank row (whitespace counts as blank)
                new object[] { "M2", "Delhi", 250.0 },  // duplicate ID, different amount
                new object[] { "M3", "pune ", 50.0 },    // inconsistent spelling
            };
            var data = TestData.Build(new[] { "Master ID", "Center", "Amount" }, rows);
            var p = _profiler.Profile(data);

            Assert.Equal(1, p.DuplicateRowCount);
            Assert.Equal(new[] { 4 }, p.DuplicateRowSamples);           // worksheet row = data index 2 + header row offset
            Assert.Equal(1, p.BlankRowCount);
            Assert.Equal(new[] { 5 }, p.BlankRowSamples);
            var id = p.Column("Master ID");
            Assert.Equal(ColumnRole.Identifier, id.Role);
            Assert.Equal(2, id.DuplicateValueCount);
            Assert.Contains(p.Insights, i => i.Title.Contains("repeated Master ID"));
            Assert.Contains(p.Insights, i => i.Title.Contains("Inconsistent spellings in Center"));
            Assert.Equal(1, p.Column("Center").ExtraSpacesCount);
        }

        [Fact]
        public void DetectsNumbersAndDatesStoredAsText()
        {
            var rows = Enumerable.Range(0, 30).Select(i => new object[] { i % 3 == 0 ? "1,250.50" : (object)(i * 10.0), i % 2 == 0 ? "15-04-2025" : "17/05/2025" }).ToArray();
            var p = _profiler.Profile(TestData.Build(new[] { "Amount", "Bill Date" }, rows));
            Assert.Equal(10, p.Column("Amount").NumbersStoredAsText);
            Assert.Equal(30, p.Column("Bill Date").DatesStoredAsText);
            Assert.Contains(p.Insights, i => i.Title.Contains("number(s) stored as text"));
            Assert.Contains(p.Insights, i => i.Title.Contains("date(s) stored as text"));
        }

        [Fact]
        public void FlagsOutliersWithIqr()
        {
            var rows = Enumerable.Range(0, 100).Select(i => new object[] { "C" + (i % 4), 1000.0 + (i % 10) }).ToList();
            rows.Add(new object[] { "C1", 999999.0 });
            var p = _profiler.Profile(TestData.Build(new[] { "Center", "Amount" }, rows.ToArray()));
            var s = p.Column("Amount").Numeric;
            Assert.Equal(1, s.OutlierCount);
            Assert.Equal(999999.0, s.OutlierSamples[0].Value);
            Assert.Equal(102, s.OutlierSamples[0].WorksheetRow);
        }

        [Fact]
        public void BuildsMonthlyTrend()
        {
            var p = _profiler.Profile(TestData.Sales(3000));
            Assert.Equal(12, p.MonthlyTrend.Count);
            Assert.Equal("Amount", p.TrendMeasure);
            var direct = TestData.Sales(3000);
            double janTotal = Enumerable.Range(0, 3000)
                .Where(i => DateTime.FromOADate((double)direct.Columns[1][i]).Month == 1)
                .Sum(i => (double)direct.Columns[5][i]);
            Assert.Equal(janTotal, p.MonthlyTrend[0].Total, 6);
        }

        [Theory]
        [InlineData("dd-mm-yyyy", true)]
        [InlineData("[$-409]mmm-yy;@", true)]
        [InlineData("m/d/yyyy h:mm", true)]
        [InlineData("General", false)]
        [InlineData("#,##0.00", false)]
        [InlineData("h:mm:ss", false)]
        [InlineData("\"Day \"0", false)]
        [InlineData("_(* #,##0_);_(* (#,##0)", false)]
        public void RecognisesDateFormats(string format, bool isDate) => Assert.Equal(isDate, NumberFormatInfo.IsDateFormat(format));

        [Theory]
        [InlineData("Master ID", SemanticTag.Identifier)]
        [InlineData("Center Name", SemanticTag.Location)]
        [InlineData("Bill Status", SemanticTag.Status)]
        [InlineData("Net Amount", SemanticTag.Amount)]
        [InlineData("No of Visits", SemanticTag.Quantity)]
        [InlineData("Employee Name", SemanticTag.Employee)]
        [InlineData("PaymentMode", SemanticTag.Mode)]
        [InlineData("Remarks", SemanticTag.Description)]
        [InlineData("Family", SemanticTag.Category)]
        [InlineData("Created By", SemanticTag.Employee)]
        public void TagsHeaders(string header, SemanticTag expected) => Assert.Equal(expected, SemanticDictionary.TagForHeader(header));

        [Fact]
        public void HonoursCancellation()
        {
            var cts = new System.Threading.CancellationTokenSource();
            cts.Cancel();
            Assert.Throws<OperationCanceledException>(() => _profiler.Profile(TestData.Sales(10000), null, cts.Token));
        }
    }

    public class RecommendationTests
    {
        private static RecommendationEngine Engine() =>
            new RecommendationEngine(PivotRules.All().Concat(new IRecommendationRule[] { new FormulaRecommendationRule() }));

        [Fact]
        public void RecommendsCenterWiseAndMonthlyPivots()
        {
            var p = new DatasetProfiler().Profile(TestData.Sales(5000));
            var recs = Engine().Recommend(p, new RecommendationContext { Capabilities = ExcelCapabilities.ForLevel(ExcelVersionLevel.Excel2024), TargetSheet = "Data" });

            Assert.Contains(recs, r => r.Title == "Center-wise Amount" && r.Pivot.Rows.Single() == "Center" && r.Pivot.Values[0].Aggregation == Aggregation.Sum);
            var monthly = recs.Single(r => r.Title == "Monthly Amount");
            Assert.Equal(DateGrouping.Months, monthly.Pivot.DateGrouping);
            Assert.Equal("Txn Date", monthly.Pivot.DateField);
            Assert.Contains(recs, r => r.Title == "Status-wise Transaction Summary");
            Assert.All(recs.Where(r => r.Pivot != null), r => Assert.Empty(PivotSpecValidator.Validate(r.Pivot, p)));
            Assert.True(recs.Zip(recs.Skip(1), (a, b) => a.Score >= b.Score).All(x => x), "Recommendations must be ranked by score");
            Assert.All(recs, r => Assert.False(string.IsNullOrWhiteSpace(r.Explanation)));
        }

        private sealed class ManyReportsRule : IRecommendationRule
        {
            public string Id => "test.reports";
            public string DisplayName => "Many reports";
            public string Description => "Test rule";
            public System.Collections.Generic.IEnumerable<Recommendation> Evaluate(DatasetProfile profile, RecommendationContext context) =>
                Enumerable.Range(1, 30).Select(i => new Recommendation { Kind = RecommendationKind.Report, Title = "Report " + i, Score = 99 });
        }

        [Fact]
        public void HighScoringKindCannotCrowdOutCharts()
        {
            var engine = new RecommendationEngine(PivotRules.All().Concat(new IRecommendationRule[] { new ManyReportsRule() }));
            var recs = engine.Recommend(new DatasetProfiler().Profile(TestData.Sales(1000)), new RecommendationContext());
            Assert.Equal(engine.MaxRecommendations, recs.Count);
            Assert.Contains(recs, r => r.Kind == RecommendationKind.Chart);
            Assert.Contains(recs, r => r.Kind == RecommendationKind.PivotTable);
            Assert.True(recs.Zip(recs.Skip(1), (a, b) => a.Score >= b.Score).All(x => x), "still ordered by score");
        }

        [Fact]
        public void DisabledRuleProducesNothing()
        {
            var settings = new MemorySettings();
            var engine = new RecommendationEngine(PivotRules.All(), settings);
            engine.SaveRuleSettings(engine.GetRuleSettings().Select(s => { s.Enabled = s.RuleId != "pivot.monthly"; return s; }));
            var p = new DatasetProfiler().Profile(TestData.Sales(1000));
            var recs = engine.Recommend(p, new RecommendationContext());
            Assert.DoesNotContain(recs, r => r.RuleId == "pivot.monthly");
            Assert.Contains(recs, r => r.RuleId == "pivot.categoryMeasure");
        }

        [Fact]
        public void PivotValidatorRejectsBadSpecs()
        {
            var p = new DatasetProfiler().Profile(TestData.Sales(200));
            var spec = new PivotSpec();
            spec.Rows.Add("Center");
            spec.Columns.Add("Center");
            spec.Values.Add(new PivotValueField { Field = "Status", Aggregation = Aggregation.Sum });
            spec.Values.Add(new PivotValueField { Field = "Nope", Aggregation = Aggregation.Count });
            var errors = PivotSpecValidator.Validate(spec, p);
            Assert.Contains(errors, e => e.Contains("only one of Rows"));
            Assert.Contains(errors, e => e.Contains("needs a numeric column"));
            Assert.Contains(errors, e => e.Contains("\"Nope\""));
        }

        [Fact]
        public void CacheInvalidatesBySheet()
        {
            var cache = new AnalysisCache();
            var data = TestData.Sales(10);
            var p = new DatasetProfiler().Profile(data);
            cache.Put(data.Region, p, data);
            Assert.True(cache.TryGet(data.Region, out _, out _));
            cache.InvalidateSheet(@"C:\Test.xlsx|Data");
            Assert.False(cache.TryGet(data.Region, out _, out _));
        }
    }

    public class PerformanceTests
    {
        private readonly ITestOutputHelper _out;
        public PerformanceTests(ITestOutputHelper output) => _out = output;

        [Theory]
        [InlineData(10_000, 2_000)]
        [InlineData(100_000, 10_000)]
        [Trait("Category", "Performance")]
        public void ProfilesLargeDatasetsWithinBudget(int rows, int budgetMs)
        {
            var data = TestData.Sales(rows);
            var sw = Stopwatch.StartNew();
            var p = new DatasetProfiler().Profile(data);
            sw.Stop();
            _out.WriteLine($"{rows:N0} rows x 7 columns profiled in {sw.ElapsedMilliseconds:N0} ms");
            Assert.Equal(rows, p.RowCount);
            Assert.True(sw.ElapsedMilliseconds < budgetMs, $"Profiling took {sw.ElapsedMilliseconds} ms");
        }

        [Fact]
        [Trait("Category", "Performance")]
        public void ProfilesOneMillionRows()
        {
            if (Environment.GetEnvironmentVariable("EXCELAI_RUN_1M") != "1") return; // opt-in: needs ~1.5 GB RAM
            var data = TestData.Sales(1_000_000);
            var sw = Stopwatch.StartNew();
            var p = new DatasetProfiler().Profile(data);
            sw.Stop();
            _out.WriteLine($"1,000,000 rows x 7 columns profiled in {sw.ElapsedMilliseconds:N0} ms");
            Assert.Equal(1_000_000, p.RowCount);
        }
    }

    internal sealed class MemorySettings : ISettingsStore
    {
        private readonly System.Collections.Generic.Dictionary<string, string> _d = new System.Collections.Generic.Dictionary<string, string>();
        public string Get(string key, string defaultValue = null) => _d.TryGetValue(key, out var v) ? v : defaultValue;
        public void Set(string key, string value) => _d[key] = value;
        public System.Collections.Generic.IReadOnlyDictionary<string, string> GetAll(string prefix) =>
            _d.Where(k => k.Key.StartsWith(prefix)).ToDictionary(k => k.Key, k => k.Value);
    }
}
