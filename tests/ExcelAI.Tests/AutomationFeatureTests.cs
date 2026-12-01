using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class RuleMatcherTests
    {
        private static SourceTable Fin(params object[][] rows)
        {
            var headers = new[] { "Txn ID", "Date", "Item", "Amount", "Entry By" };
            var t = new SourceTable { Name = "FIN 14", Headers = headers, NumberFormats = new[] { "General", "dd-mm-yyyy", "General", "#,##0.00", "General" }, FirstDataRow = 2, Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static SourceTable Month1() => Fin(
            new object[] { "T1", 45962.0, "Billing Adjustment Credit - Billing Error", -604.0, "ASA" },
            new object[] { "T2", 45962.0, "Billing Adjustment Charge - Billing Error", 604.0, "ASA" },
            new object[] { "T3", 45963.0, "  billing adjustment   CREDIT –Billing Error (Oct) ", -10.0, "asa " },
            new object[] { "T4", 45963.0, "Billing Adjustment Credit - Billing Error", -55.0, "KRN" },
            new object[] { "T5", 45964.0, "Billing Adjustment Credit - Goodwill", -20.0, "ASA" },
            new object[] { "T6", 45964.0, "Service Fee", 15.0, "ASA" },
            new object[] { "T2", 45962.0, "Billing Adjustment Charge - Billing Error", 604.0, "ASA" }); // repeated transaction

        private static RuleRecoSpec Spec(string key = "Txn ID") => new RuleRecoSpec
        {
            SourceName = "FIN 14", ItemColumn = "Item", EntryByColumn = "Entry By", TargetSheet = "Reco",
            KeyColumns = key == null ? new List<string>() : new List<string> { key },
            Rules = new List<MatchRule>
            {
                new MatchRule { Pattern = "Billing Adjustment Credit - Billing Error", Match = RuleMatchType.StartsWith, EntryBy = "ASA" },
                new MatchRule { Pattern = "Billing Adjustment Charge - Billing Error", Match = RuleMatchType.StartsWith, EntryBy = "ASA" }
            }
        };

        [Theory]
        [InlineData("Billing Adjustment Credit - Billing Error", "billing adjustment credit-billing error")]
        [InlineData("  Billing  Adjustment Credit – Billing Error ", "BILLING ADJUSTMENT CREDIT - BILLING ERROR")]
        public void NormalizeIgnoresCaseSpacesAndDashes(string a, string b) => Assert.Equal(RuleMatcher.Normalize(a), RuleMatcher.Normalize(b));

        [Theory]
        [InlineData(RuleMatchType.StartsWith, "Fee", "Fee - Late", true)]
        [InlineData(RuleMatchType.StartsWith, "Late", "Fee - Late", false)]
        [InlineData(RuleMatchType.Contains, "late", "Fee - Late payment", true)]
        [InlineData(RuleMatchType.ExactMatch, "fee", " FEE ", true)]
        [InlineData(RuleMatchType.ExactMatch, "fee", "Fee - Late", false)]
        [InlineData(RuleMatchType.EndsWith, "error", "Billing Error", true)]
        [InlineData(RuleMatchType.EndsWith, "billing", "Billing Error", false)]
        public void MatchTypes(RuleMatchType type, string pattern, string text, bool expected) =>
            Assert.Equal(expected, RuleMatcher.IsMatch(RuleMatcher.Normalize(text), RuleMatcher.Normalize(pattern), type));

        [Fact]
        public void PicksRecordsByRuleAndEntryBy()
        {
            var r = RuleMatcher.Run(Month1(), Spec(), new RecoTargetState(), new DateTime(2026, 11, 23));
            // T1, T3 (case/space/dash variants) by rule 1; T2 by rule 2; T4 has another Entry By; T5/T6 other items; second T2 repeats.
            Assert.Equal(new[] { "T1", "T2", "T3" }, r.NewRecords.Select(m => (string)r.Source.Rows[m.Row, 0]).ToArray());
            Assert.Equal(new[] { 2, 2 }, r.RuleMatched);
            Assert.Equal(new[] { 2, 1 }, r.RuleNew);
            Assert.Equal(1, r.Count(RuleRecoState.DuplicateInSource));
            Assert.Contains("Matched Rule", r.OutputHeaders);
            Assert.Contains("Source", r.OutputHeaders);
            var first = r.OutputRows[0];
            Assert.Equal("Billing Adjustment Credit - Billing Error", first[r.OutputHeaders.IndexOf("Item")]);  // original text kept
            Assert.Equal(-604.0, first[r.OutputHeaders.IndexOf("Amount")]);
            Assert.Equal("FIN 14 row 2", first[r.OutputHeaders.IndexOf("Source")]);
            var third = r.OutputRows[2];
            Assert.Equal("  billing adjustment   CREDIT –Billing Error (Oct) ", third[r.OutputHeaders.IndexOf("Item")]);
        }

        [Fact]
        public void NextMonthAddsOnlyNewRecordsAndRespectsRemovedAndManualRows()
        {
            var spec = Spec();
            var first = RuleMatcher.Run(Month1(), spec, new RecoTargetState(), DateTime.Now);
            // The Reco sheet now holds the 3 added rows; the user deleted T3 from it and moved T9 in by hand (extra column Remarks).
            var headers = first.OutputHeaders.Concat(new[] { "Remarks" }).ToArray();
            var kept = first.OutputRows.Where(row => (string)row[0] != "T3").ToList();
            var reco = new SourceTable { Name = "Reco", Headers = headers, Rows = new object[kept.Count + 1, headers.Length] };
            for (int i = 0; i < kept.Count; i++) for (int c = 0; c < kept[i].Length; c++) reco.Rows[i, c] = kept[i][c];
            reco.Rows[kept.Count, 0] = "T9"; reco.Rows[kept.Count, 2] = "Billing Adjustment Charge - Billing Error"; reco.Rows[kept.Count, headers.Length - 1] = "moved by hand";
            var target = new RecoTargetState { Exists = true, Table = reco, Logged = new HashSet<string>(first.NewRecords.Select(m => m.Fingerprint)) };

            var month2 = Fin(
                new object[] { "T1", 45962.0, "Billing Adjustment Credit - Billing Error", -604.0, "ASA" },   // already there
                new object[] { "T3", 45963.0, "Billing Adjustment Credit - Billing Error", -10.0, "ASA" },    // removed by the user
                new object[] { "T9", 45993.0, "Billing Adjustment Charge - Billing Error", 70.0, "ASA" },     // moved in by hand
                new object[] { "T10", 45993.0, "Billing Adjustment Charge - Billing Error", 80.0, "ASA" });   // new
            var second = RuleMatcher.Run(month2, spec, target, DateTime.Now);
            Assert.Equal(1, second.NewCount);
            Assert.Equal("T10", second.OutputRows[0][0]);
            Assert.Equal(2, second.Count(RuleRecoState.AlreadyInTarget));
            Assert.Equal(1, second.Count(RuleRecoState.RemovedBefore));
            Assert.Equal(headers, second.OutputHeaders.ToArray());   // existing layout (with Remarks) is kept

            spec.SkipRemoved = false;
            Assert.Equal(2, RuleMatcher.Run(month2, spec, target, DateTime.Now).NewCount);
        }

        [Fact]
        public void WholeRowIdentityTreatsIdenticalRowsAsOneUnlessAsked()
        {
            var spec = Spec(key: null);
            Assert.Equal(3, RuleMatcher.Run(Month1(), spec, null, DateTime.Now).NewCount);
            spec.KeepIdenticalRows = true;
            Assert.Equal(4, RuleMatcher.Run(Month1(), spec, null, DateTime.Now).NewCount);
        }

        [Fact]
        public void InactiveRulesAndLabelsWithoutEntryByColumn()
        {
            var spec = Spec();
            spec.Rules[1].Active = false;
            spec.EntryByColumn = null;   // Entry By becomes a label; T4 (KRN) now qualifies
            var r = RuleMatcher.Run(Month1(), spec, null, DateTime.Now);
            Assert.Equal(new[] { "T1", "T3", "T4" }, r.NewRecords.Select(m => (string)r.Source.Rows[m.Row, 0]).ToArray());
            Assert.Contains("Rule Entry By", r.OutputHeaders);   // the source already has an "Entry By" column
            Assert.Contains(r.Warnings, w => w.Contains("label"));
        }

        [Fact]
        public void RulesRoundTripAsText()
        {
            var rules = Spec().Rules;
            rules.Add(new MatchRule { Pattern = "Fee", Match = RuleMatchType.EndsWith, Active = false });
            var back = RuleMatcher.Deserialize(RuleMatcher.Serialize(rules));
            Assert.Equal(rules.Select(r => r.Label + r.Active), back.Select(r => r.Label + r.Active));
            Assert.Equal(RuleMatchType.ExactMatch, MatchRule.ParseMatch("Exact Match"));
            Assert.Equal(RuleMatchType.EndsWith, MatchRule.ParseMatch("ends with"));
        }

        [Fact]
        public void RulesPickRecordsForATwoSheetReconciliation()
        {
            var fin = Month1();
            // Bank: T1 same amount, T2 different amount, T3 missing, T4 (not picked: KRN), an unrelated fee and an extra adjustment.
            var bank = new SourceTable { Name = "Bank", Headers = new[] { "Txn No", "Narration", "Amount" }, FirstDataRow = 2, Rows = new object[,]
            {
                { "T1", "Billing Adjustment Credit - Billing Error", -604.0 },
                { "T2", "Billing Adjustment Charge - Billing Error", 600.0 },
                { "T4", "Billing Adjustment Credit - Billing Error", -55.0 },
                { "T6", "Service Fee", 15.0 },
                { "T8", "Billing Adjustment Charge - Billing Error", 9.0 }
            } };
            var spec = new ReconSpec { NameA = "FIN 14", NameB = "Bank", Keys = { new ColumnPair("Txn ID", "Txn No") }, Compare = { new ColumnPair("Amount", "Amount") } };
            var rules = Spec().Rules;
            var perA = new int[2]; var perB = new int[2];
            SourceTable a = fin, b = bank;
            var note = RuleMatcher.PickForReconcile(ref a, ref b, spec, "Item", "Entry By", "Narration", null, rules, perA, perB);
            Assert.Equal(4, a.RowCount);                                  // T1, T2, T3, repeated T2 (T4 is KRN)
            Assert.Equal(new[] { 2, 3, 4, 8 }, Enumerable.Range(0, a.RowCount).Select(a.SheetRow).ToArray());   // sheet rows kept
            Assert.Equal(4, b.RowCount);                                  // bank has no Entry By: T4 is picked there
            Assert.Equal(new[] { 2, 2 }, perA);
            Assert.Contains("Entry By is checked in FIN 14 only", note);
            var r = Reconciler.Reconcile(a, b, spec);
            Assert.Equal(1, r.Matched);       // T1
            Assert.Equal(1, r.Mismatched);    // T2 604 vs 600
            Assert.Equal(3, r.Rows.Single(x => x.Status == ReconStatus.Mismatched).RowA);   // original sheet row of T2

            // Bank without an item column: only its records with a picked key are compared.
            SourceTable a2 = fin, b2 = bank;
            var note2 = RuleMatcher.PickForReconcile(ref a2, ref b2, spec, "Item", "Entry By", null, null, rules);
            Assert.Equal(new[] { "T1", "T2" }, Enumerable.Range(0, b2.RowCount).Select(i => (string)b2.Rows[i, 0]).ToArray());
            Assert.Contains("records missing from FIN 14 are not listed", note2);

            var none = new List<MatchRule> { new MatchRule { Pattern = "Nothing like this" } };
            SourceTable a3 = fin, b3 = bank;
            Assert.Throws<UserFacingException>(() => RuleMatcher.PickForReconcile(ref a3, ref b3, spec, "Item", null, "Narration", null, none));
        }

        [Fact]
        public void RejectsTargetEqualToSource()
        {
            var spec = Spec();
            spec.TargetSheet = "fin 14";
            Assert.Throws<UserFacingException>(() => RuleMatcher.Run(Month1(), spec, null, DateTime.Now));
        }
    }

    public class ColumnSplitterTests
    {
        private static SourceTable Data()
        {
            var t = new SourceTable { Name = "Data", Headers = new[] { "Center", "Amount" }, NumberFormats = new[] { "General", "0.00" }, FirstDataRow = 2, Rows = new object[7, 2] };
            object[] centers = { "Pune", "pune ", "Delhi", null, "A/B: Test*?", "History", "Delhi" };
            for (int i = 0; i < 7; i++) { t.Rows[i, 0] = centers[i]; t.Rows[i, 1] = 10.0 * i; }
            return t;
        }

        [Fact]
        public void GroupsCaseInsensitivelyWithSafeNames()
        {
            var plan = ColumnSplitter.Plan(Data(), new SplitSpec { Column = "Center" });
            Assert.Equal(new[] { "A/B: Test*?", "Delhi", "History", "Pune", "(blank)" }.Take(4), plan.Groups.Take(4).Select(g => g.Value));
            Assert.True(plan.Groups.Last().IsBlank);
            Assert.Equal(new[] { 0, 1 }, plan.Groups.Single(g => g.Key == "PUNE").Rows);
            Assert.Equal("A-B- Test--", plan.Groups[0].SheetName);
            Assert.Equal("A_B_ Test__.xlsx", plan.Groups[0].FileName);
            Assert.Equal("History data", plan.Groups.Single(g => g.Key == "HISTORY").SheetName);
            Assert.Equal("Blank", plan.Groups.Last().SheetName);
            Assert.Equal(7, plan.RecordCount);
        }

        [Fact]
        public void ExcludesBlanksChosenValuesAndHiddenRows()
        {
            var spec = new SplitSpec { Column = "Center", IncludeBlanks = false, Values = new HashSet<string> { "DELHI", "PUNE" }, ExcludedSheetRows = new HashSet<int> { 2 } };
            var plan = ColumnSplitter.Plan(Data(), spec);
            Assert.Equal(new[] { "Delhi", "pune" }, plan.Groups.Select(g => g.Value));   // first visible spelling
            Assert.Equal(new[] { 1 }, plan.Groups[1].Rows);          // sheet row 2 (table row 0) hidden
            Assert.Equal(1, plan.FilteredOut);
            Assert.Equal(1, plan.BlankRows);
        }

        [Fact]
        public void NamesStayUniqueWithinLimits()
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var a = ColumnSplitter.Unique(ColumnSplitter.SheetName(new string('x', 40)), used, 31);
            var b = ColumnSplitter.Unique(ColumnSplitter.SheetName(new string('X', 45)), used, 31);
            Assert.Equal(31, a.Length);
            Assert.True(b.Length <= 31);
            Assert.EndsWith(" (2)", b);
            Assert.Equal("_CON", ColumnSplitter.FileName("CON"));
            Assert.Equal("Blank", ColumnSplitter.FileName("..."));
        }

        [Fact]
        public void PrefixAndDateValues()
        {
            var t = new SourceTable { Name = "D", Headers = new[] { "Day" }, NumberFormats = new[] { "dd-mm-yyyy" }, FirstDataRow = 2, Rows = new object[,] { { 45962.0 }, { 45963.0 } } };
            var plan = ColumnSplitter.Plan(t, new SplitSpec { Column = "Day", NamePrefix = "Nov " });
            Assert.Equal(new[] { "Nov 01-Nov-2025", "Nov 02-Nov-2025" }, plan.Groups.Select(g => g.SheetName));
        }
    }
}
