using System;
using System.IO;
using System.Linq;
using ExcelAI.Analysis;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.Storage;
using Xunit;

namespace ExcelAI.Tests
{
    public class ParserTests
    {
        [Theory]
        [InlineData("=SUM(A1:A10)", "SUM(A1:A10)")]
        [InlineData("=sumifs($C$2:$C$100,$A$2:$A$100,\"Pune\")", "SUMIFS($C$2:$C$100,$A$2:$A$100,\"Pune\")")]
        [InlineData("='Sales Data'!B2*2", "'Sales Data'!B2*2")]
        [InlineData("=XLOOKUP(A2,Master[ID],Master[Amount],\"\")", "XLOOKUP(A2,Master[ID],Master[Amount],\"\")")]
        [InlineData("=Table1[@[Net Amount]]*1.18", "Table1[@[Net Amount]]*1.18")]
        [InlineData("=SUM(A:A)", "SUM(A:A)")]
        [InlineData("=-2^2", "-2^2")]
        [InlineData("=IF(A1>=10%,\"Say \"\"hi\"\"\",{1,2;3,4})", "IF(A1>=10%,\"Say \"\"hi\"\"\",{1,2;3,4})")]
        [InlineData("=_xlfn.XLOOKUP(1,A:A,B:B)", "XLOOKUP(1,A:A,B:B)")]
        [InlineData("=SUM(A2#)", "SUM(A2#)")]
        [InlineData("=LAMBDA(x,x+1)(5)", "LAMBDA(x,x+1)(5)")]
        [InlineData("=IFERROR(VLOOKUP(A2,Sheet2!$A$2:$D$500,3,FALSE),0)", "IFERROR(VLOOKUP(A2,Sheet2!$A$2:$D$500,3,FALSE),0)")]
        [InlineData("=@A1:A10", "@A1:A10")]
        public void RoundTrips(string formula, string rendered) => Assert.Equal(rendered, FormulaParser.Parse(formula).Render());

        [Fact]
        public void RespectsPrecedence()
        {
            var root = (BinaryNode)FormulaParser.Parse("=1+2*3&\"x\"=\"7x\"");
            Assert.Equal("=", root.Operator);
            var concat = (BinaryNode)root.Left;
            Assert.Equal("&", concat.Operator);
            Assert.Equal("+", ((BinaryNode)concat.Left).Operator);
        }

        [Theory]
        [InlineData("=SUM(A1:A10", "missing a closing parenthesis")]
        [InlineData("=SUM(A1))", "closing parenthesis without")]
        [InlineData("=\"abc", "closing quote")]
        [InlineData("=1+", "ends unexpectedly")]
        [InlineData("=A1 ~ 2", "Unexpected character")]
        public void ReportsSyntaxErrors(string formula, string message)
        {
            var ex = Assert.Throws<FormulaSyntaxException>(() => FormulaParser.Parse(formula));
            Assert.Contains(message, ex.Message);
        }
    }

    public class ExplainerAndValidatorTests
    {
        private readonly FunctionLibrary _lib = FunctionLibrary.BuiltIn;
        private static ExcelCapabilities Caps(ExcelVersionLevel l) => ExcelCapabilities.ForLevel(l);

        [Fact]
        public void LibraryLoadsRequiredFunctions()
        {
            foreach (var name in new[] { "SUMIFS", "COUNTIFS", "FILTER", "UNIQUE", "SORT", "LET", "LAMBDA", "XLOOKUP", "XMATCH", "INDEX", "MATCH", "SUMPRODUCT", "SCAN", "TAKE", "DROP", "HSTACK", "VSTACK" })
                Assert.NotNull(_lib.Find(name));
            Assert.Equal(ExcelVersionLevel.Excel2024, _lib.Find("VSTACK").MinLevel);
            Assert.Equal(3, _lib.Find("SUMIFS").MinArgs);
            Assert.Equal(255, _lib.Find("SUMIFS").MaxArgs);
            Assert.Equal("criteria_range3", _lib.Find("SUMIFS").ArgumentName(5));
            Assert.Equal("number3", _lib.Find("SUM").ArgumentName(2));
        }

        [Fact]
        public void ExplainsInnermostStepsFirst()
        {
            var e = new FormulaExplainer(_lib).Explain("=SUM(FILTER(C2:C100,(A2:A100=\"Pune\")*(B2:B100>1000),0))");
            Assert.Equal(2, e.Steps.Count);
            Assert.Equal("FILTER", e.Steps[0].FunctionName);
            Assert.Equal("SUM", e.Steps[1].FunctionName);
            Assert.Contains("result of step 1", e.Steps[1].Arguments[0].Meaning);
            Assert.Contains("all conditions", e.Steps[0].Arguments[1].Meaning);
            Assert.Equal(ExcelVersionLevel.Excel2021, e.RequiredLevel);
            Assert.Contains("C2:C100", e.References);
        }

        [Fact]
        public void FlagsCompatibilityAndArgumentErrors()
        {
            var v = new FormulaValidator(_lib);
            var r = v.Check("=XLOOKUP(A2,B:B)", Caps(ExcelVersionLevel.Excel2016));
            Assert.False(r.IsValid);
            Assert.Contains(r.Issues, i => i.Title.Contains("not available in Excel 2016"));
            Assert.Contains(r.Issues, i => i.Title.Contains("needs more arguments"));

            var unpaired = v.Check("=SUMIFS(C:C,A:A)", Caps(ExcelVersionLevel.Microsoft365));
            Assert.Contains(unpaired.Issues, i => i.Severity == IssueSeverity.Error);
        }

        [Fact]
        public void SuggestsXlookupForVlookup()
        {
            var r = new FormulaValidator(_lib).Check("=IFERROR(VLOOKUP(A2,Sheet2!$A$2:$D$500,3,FALSE),0)", Caps(ExcelVersionLevel.Microsoft365));
            var s = r.Issues.Single(i => i.HasSuggestion);
            Assert.Equal("=XLOOKUP(A2,Sheet2!$A$2:$A$500,Sheet2!$C$2:$C$500,0)", s.SuggestedFormula);
            Assert.True(new FormulaValidator(_lib).Check(s.SuggestedFormula, Caps(ExcelVersionLevel.Microsoft365)).IsValid);

            var old = new FormulaValidator(_lib).Check("=VLOOKUP(A2,$A$2:$D$500,4,FALSE)", Caps(ExcelVersionLevel.Excel2016));
            Assert.Equal("=INDEX($D$2:$D$500,MATCH(A2,$A$2:$A$500,0))", old.Issues.Single(i => i.HasSuggestion).SuggestedFormula);
        }

        [Fact]
        public void WarnsApproximateVlookupAndVolatility()
        {
            var r = new FormulaValidator(_lib).Check("=VLOOKUP(A2,B2:D9,2)+SUM(OFFSET(A1,1,0,5,1))+TODAY()", Caps(ExcelVersionLevel.Microsoft365));
            Assert.Contains(r.Issues, i => i.Title == "VLOOKUP uses approximate match");
            Assert.Contains(r.Issues, i => i.Title == "OFFSET is volatile");
            Assert.Contains(r.Issues, i => i.Title == "TODAY is volatile");
        }

        [Fact]
        public void ConvertsNestedIfToIfs()
        {
            var r = new FormulaValidator(_lib).Check("=IF(A1>90,\"A\",IF(A1>75,\"B\",IF(A1>50,\"C\",\"D\")))", Caps(ExcelVersionLevel.Excel2019));
            Assert.Equal("=IFS(A1>90,\"A\",A1>75,\"B\",A1>50,\"C\",TRUE,\"D\")", r.Issues.Single(i => i.HasSuggestion).SuggestedFormula);
        }

        [Fact]
        public void WarnsWholeColumnsInArrayMathOnly()
        {
            var v = new FormulaValidator(_lib);
            Assert.Contains(v.Check("=SUMPRODUCT((A:A=\"Pune\")*B:B)", Caps(ExcelVersionLevel.Microsoft365)).Issues, i => i.Title.StartsWith("Whole-column"));
            Assert.DoesNotContain(v.Check("=SUMIFS(B:B,A:A,\"Pune\")", Caps(ExcelVersionLevel.Microsoft365)).Issues, i => i.Title.StartsWith("Whole-column"));
        }

        [Fact]
        public void LetVariablesAreNotUnknownFunctions()
        {
            var r = new FormulaValidator(_lib).Check("=LET(f,LAMBDA(x,x*2),f(5))", Caps(ExcelVersionLevel.Microsoft365));
            Assert.DoesNotContain(r.Issues, i => i.Title.StartsWith("Unknown function"));
        }
    }

    public class GeneratorTests
    {
        private static readonly DatasetProfile Profile = new DatasetProfiler().Profile(TestData.Sales(3000));
        private static FormulaContext Ctx(ExcelVersionLevel level, string target = "Data") => FormulaContext.From(Profile, ExcelCapabilities.ForLevel(level), target);
        private static GenerationResult Gen(string text, ExcelVersionLevel level = ExcelVersionLevel.Microsoft365, string target = "Data") =>
            new FormulaGenerator().Generate(text, Ctx(level, target));

        [Fact]
        public void SumWithCategoryValueAndStatus()
        {
            var r = Gen("total amount for Pune where status is Paid");
            Assert.True(r.Success, string.Join("; ", r.Warnings));
            Assert.Equal("=SUMIFS($F$2:$F$3001,$C$2:$C$3001,\"Pune\",$E$2:$E$3001,\"Paid\")", r.Suggestions[0].Formula);
        }

        [Fact]
        public void PrefixesSheetWhenTargetDiffers()
        {
            var r = Gen("sum of amount for Delhi", target: "Summary");
            Assert.Equal("=SUMIFS(Data!$F$2:$F$3001,Data!$C$2:$C$3001,\"Delhi\")", r.Suggestions[0].Formula);
        }

        [Fact]
        public void NumericAndDateConditions()
        {
            var r = Gen("count transactions with amount above 5000 in March 2025");
            Assert.Equal("=COUNTIFS($F$2:$F$3001,\">5000\",$B$2:$B$3001,\">=\"&DATE(2025,3,1),$B$2:$B$3001,\"<\"&DATE(2025,4,1))", r.Suggestions[0].Formula);
        }

        [Fact]
        public void NegationAndUnits()
        {
            var r = Gen("total amount where status is not Void and amount > 1.5k");
            Assert.Equal("=SUMIFS($F$2:$F$3001,$E$2:$E$3001,\"<>Void\",$F$2:$F$3001,\">1500\")", r.Suggestions[0].Formula);
        }

        [Fact]
        public void GroupedSummaryUsesDynamicArraysWhenAvailable()
        {
            var r = Gen("center-wise amount", ExcelVersionLevel.Excel2024);
            Assert.StartsWith("=LET(k,UNIQUE(FILTER($C$2:$C$3001,$C$2:$C$3001<>\"\")),v,SUMIFS($F$2:$F$3001,$C$2:$C$3001,k)", r.Suggestions[0].Formula);
            Assert.Contains(r.Suggestions, s => s.Formula == "=SUMIFS($F$2:$F$3001,$C$2:$C$3001,$A2)");

            var m365 = Gen("center wise amount", ExcelVersionLevel.Microsoft365);
            Assert.Equal("=GROUPBY($C$2:$C$3001,$F$2:$F$3001,SUM,0,1,-2)", m365.Suggestions[0].Formula);
        }

        [Fact]
        public void OlderExcelGetsCompatibleFormulas()
        {
            var r = Gen("maximum amount for Mumbai", ExcelVersionLevel.Excel2016);
            Assert.All(r.Suggestions, s => Assert.True(s.RequiredLevel <= ExcelVersionLevel.Excel2016));
            Assert.Equal("=AGGREGATE(14,6,$F$2:$F$3001/(($C$2:$C$3001=\"Mumbai\")),1)", r.Suggestions[0].Formula);
            var unique = Gen("unique center", ExcelVersionLevel.Excel2016);
            Assert.False(unique.Success);
            Assert.Contains(unique.Warnings, w => w.Contains("PivotTable"));
        }

        [Fact]
        public void DuplicatesTopNAndLookup()
        {
            Assert.StartsWith("=LET(v,FILTER($A$2:$A$3001", Gen("find duplicate txn id").Suggestions[0].Formula);
            Assert.Equal("=TAKE(SORTBY($A$2:$G$3001,$F$2:$F$3001,-1),5)", Gen("top 5 transactions by amount").Suggestions[0].Formula);
            Assert.Equal("=XLOOKUP(H2,$A$2:$A$3001,$F$2:$F$3001,\"Not found\")", Gen("find the amount for txn id in H2").Suggestions[0].Formula);
        }

        [Fact]
        public void UsesStructuredReferencesForTables()
        {
            var data = TestData.Sales(50);
            data.Region.TableName = "Sales";
            var p = new DatasetProfiler().Profile(data);
            var r = new FormulaGenerator().Generate("total amount for Pune", FormulaContext.From(p, ExcelCapabilities.ForLevel(ExcelVersionLevel.Microsoft365), "Other"));
            Assert.Equal("=SUMIFS(Sales[Amount],Sales[Center],\"Pune\")", r.Suggestions[0].Formula);
            var r2 = new FormulaGenerator().Generate("count where txn id is \"TXN000001\"", FormulaContext.From(p, ExcelCapabilities.ForLevel(ExcelVersionLevel.Microsoft365), "Other"));
            Assert.Equal("=COUNTIFS(Sales[[Txn ID]],\"TXN000001\")", r2.Suggestions[0].Formula);
        }

        [Fact]
        public void EveryGeneratedFormulaPassesValidation()
        {
            var validator = new FormulaValidator(FunctionLibrary.BuiltIn);
            foreach (var level in new[] { ExcelVersionLevel.Excel2016, ExcelVersionLevel.Excel2021, ExcelVersionLevel.Excel2024, ExcelVersionLevel.Microsoft365 })
            foreach (var q in new[] { "total amount for Pune", "average amount by department", "count of unique center", "top 3 center by amount",
                                      "show rows where status is Refund", "minimum amount for Chennai", "find duplicate txn id", "total qty in 2025" })
            {
                var r = Gen(q, level);
                foreach (var s in r.Suggestions)
                {
                    var check = validator.Check(s.Formula, ExcelCapabilities.ForLevel(level));
                    Assert.True(check.IsValid, $"{level} '{q}' -> {s.Formula}: {string.Join("; ", check.Issues.Select(i => i.Title))}");
                }
            }
        }

        [Fact]
        public void UnknownRequestExplainsWhatToSay()
        {
            var r = Gen("hello there");
            Assert.False(r.Success);
            Assert.NotEmpty(r.Warnings);
        }
    }

    public class StorageTests : IDisposable
    {
        private readonly string _path = Path.Combine(Path.GetTempPath(), "excelai-test-" + Guid.NewGuid().ToString("N") + ".db");

        [Fact]
        public void CreatesSchemaAndPersistsSettingsHistoryAndLibrary()
        {
            var db = new SqliteDatabase(_path);
            var settings = new SqliteSettingsStore(db);
            settings.Set("a.b", "1");
            Assert.Equal("1", new SqliteSettingsStore(new SqliteDatabase(_path)).Get("a.b"));

            var history = new SqliteHistoryStore(db);
            history.Add(new HistoryEntry { Kind = "analysis", Title = "Analyzed Data!A1:G100", Success = true });
            history.Add(new HistoryEntry { Kind = "pivot", Title = "Created PivotTable", Success = false });
            Assert.Equal(2, history.GetRecent(10).Count);
            Assert.Single(history.GetRecent(10, "pivot"));
            Assert.Equal("Created PivotTable", history.GetRecent(1)[0].Title);

            var lib = new SqliteFormulaLibraryStore(db);
            lib.SeedBuiltIn(FunctionLibrary.LoadEmbedded(), "v1", settings);
            var fromDb = lib.GetFunctions();
            Assert.Equal(FunctionLibrary.LoadEmbedded().Count, fromDb.Count);
            Assert.Equal(ExcelVersionLevel.Excel2024, fromDb.Single(f => f.Name == "SCAN").MinLevel);

            lib.SaveFormula(new SavedFormula { Request = "total", Formula = "=SUM(A1:A5)" });
            Assert.Equal("=SUM(A1:A5)", lib.GetSavedFormulas(5).Single().Formula);
            history.Clear();
            Assert.Empty(history.GetRecent(10));
        }

        public void Dispose()
        {
            System.Data.SQLite.SQLiteConnection.ClearAllPools();
            GC.Collect();
            GC.WaitForPendingFinalizers();
            foreach (var f in new[] { _path, _path + "-wal", _path + "-shm" })
                try { if (File.Exists(f)) File.Delete(f); } catch (IOException) { }
        }
    }
}
