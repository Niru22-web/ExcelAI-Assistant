using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class ReconciliationTests
    {
        private static SourceTable Table(string name, string[] headers, params object[][] rows)
        {
            var t = new SourceTable { Name = name, Headers = headers, Rows = new object[rows.Length, headers.Length], NumberFormats = new string[headers.Length], FirstDataRow = 2 };
            for (int r = 0; r < rows.Length; r++)
                for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static readonly string[] BookHeaders = { "Invoice No", "Center", "Amount", "Status" };
        private static readonly string[] BankHeaders = { "Inv No", "Branch", "Amount", "Status" };

        private static SourceTable Books() => Table("Books", BookHeaders,
            new object[] { "INV001", "Pune", 1000.0, "Paid" },
            new object[] { "INV002", "Pune", 2500.0, "Paid" },
            new object[] { "INV003", "Delhi", 300.0, "Pending" },
            new object[] { "INV004", "Delhi", 450.0, "Paid" },
            new object[] { "INV005", "Mumbai", 75.0, "Paid" });

        private static SourceTable Bank() => Table("Bank", BankHeaders,
            new object[] { "inv001 ", "Pune", 1000.0, "PAID" },          // case and spaces differ: still matches
            new object[] { "INV002", "Pune", 2400.0, "Paid" },           // amount differs by 100
            new object[] { "INV003", "Delhi", 300.004, "Paid" },         // amount within tolerance, status differs
            new object[] { "INV006", "Mumbai", 90.0, "Paid" },           // only in bank
            new object[] { "INV005", "Mumbai", "75", "Paid" });          // number stored as text

        private static ReconSpec Spec(bool group = false) => new ReconSpec
        {
            NameA = "Books", NameB = "Bank",
            Keys = { new ColumnPair("Invoice No", "Inv No") },
            Compare = { new ColumnPair("Amount", "Amount"), new ColumnPair("Status", "Status") },
            GroupBy = group ? new ColumnPair("Center", "Branch") : null
        };

        [Fact]
        public void ClassifiesEveryRecord()
        {
            var r = Reconciler.Reconcile(Books(), Bank(), Spec());
            Assert.Equal(2, r.Matched);       // INV001, INV005
            Assert.Equal(2, r.Mismatched);    // INV002 (amount), INV003 (status)
            Assert.Equal(1, r.OnlyInA);       // INV004
            Assert.Equal(1, r.OnlyInB);       // INV006
            Assert.False(r.FullyReconciled);
            Assert.Equal(ReconStatus.Mismatched, r.Rows[0].Status); // problems listed first
            Assert.Equal(ReconStatus.Matched, r.Rows.Last().Status);
        }

        [Fact]
        public void ReportsColumnWiseResults()
        {
            var r = Reconciler.Reconcile(Books(), Bank(), Spec());
            var amount = r.Columns.Single(c => c.Column.A == "Amount");
            var status = r.Columns.Single(c => c.Column.A == "Status");
            Assert.True(amount.Numeric);
            Assert.False(status.Numeric);
            Assert.Equal(4, amount.Compared);
            Assert.Equal(1, amount.Mismatched);
            Assert.Equal(1, status.Mismatched);
            Assert.Equal(4325.0, amount.TotalA, 6);
            Assert.Equal(1000 + 2400 + 300.004 + 90 + 75, amount.TotalB, 6);
            Assert.Equal(100 - 0.004, amount.MatchedRecordsDifference, 6);

            var inv2 = r.Rows.Single(x => (string)x.Keys[0] == "INV002");
            Assert.Equal(100.0, inv2.Differences[0].Value, 6);
            Assert.True(inv2.Differs[0]);
            Assert.False(inv2.Differs[1]);
            Assert.Equal(3, inv2.RowA);
            Assert.Equal(3, inv2.RowB);
        }

        [Fact]
        public void ToleranceAndOptionsAreHonoured()
        {
            var spec = Spec();
            spec.Tolerance = 0;
            spec.IgnoreCase = false;
            var r = Reconciler.Reconcile(Books(), Bank(), spec);
            // "inv001 " no longer matches "INV001"; INV003 amount now differs too.
            Assert.Contains(r.Rows, x => x.Status == ReconStatus.OnlyInB && (string)x.Keys[0] == "inv001 ");
            Assert.True(r.Rows.Single(x => (string)x.Keys[0] == "INV003").Differs[0]);
        }

        [Fact]
        public void GroupWiseTotals()
        {
            var r = Reconciler.Reconcile(Books(), Bank(), Spec(group: true));
            var pune = r.Groups.Single(g => g.Group == "Pune");
            Assert.Equal(2, pune.RowsA);
            Assert.Equal(2, pune.RowsB);
            Assert.Equal(3500.0, pune.TotalsA[0], 6);
            Assert.Equal(3400.0, pune.TotalsB[0], 6);
            var mumbai = r.Groups.Single(g => g.Group == "Mumbai");
            Assert.Equal(75.0, mumbai.TotalsA[0], 6);
            Assert.Equal(165.0, mumbai.TotalsB[0], 6);
        }

        [Fact]
        public void DuplicateKeysPairInOrderAndWarn()
        {
            var a = Table("A", new[] { "ID", "Amt" }, new object[] { "X", 1.0 }, new object[] { "X", 2.0 }, new object[] { "Y", 3.0 });
            var b = Table("B", new[] { "ID", "Amt" }, new object[] { "X", 1.0 }, new object[] { "X", 5.0 }, new object[] { "X", 9.0 });
            var spec = new ReconSpec { NameA = "A", NameB = "B", Keys = { new ColumnPair("ID", "ID") }, Compare = { new ColumnPair("Amt", "Amt") } };
            var r = Reconciler.Reconcile(a, b, spec);
            Assert.Equal(1, r.Matched);
            Assert.Equal(1, r.Mismatched);
            Assert.Equal(1, r.OnlyInA);
            Assert.Equal(1, r.OnlyInB);
            Assert.Equal(2, r.Warnings.Count(w => w.Contains("more than once")));
        }

        [Fact]
        public void CompositeKeysNumericTextKeysAndBlankKeys()
        {
            var a = Table("A", new[] { "Center", "Code", "Amt" },
                new object[] { "Pune", "00123", 10.0 }, new object[] { "Delhi", 123.0, 20.0 }, new object[] { null, null, 5.0 });
            var b = Table("B", new[] { "Center", "Code", "Amt" },
                new object[] { "Pune", 123.0, 10.0 }, new object[] { "Delhi", "123", 20.0 });
            var spec = new ReconSpec { Keys = { new ColumnPair("Center", "Center"), new ColumnPair("Code", "Code") }, Compare = { new ColumnPair("Amt", "Amt") } };
            var r = Reconciler.Reconcile(a, b, spec);
            Assert.Equal(2, r.Matched);
            Assert.True(r.FullyReconciled);
            Assert.Contains(r.Warnings, w => w.Contains("empty key"));
        }

        [Fact]
        public void KeyColumnsAreNotComparedAndMissingColumnsAreReported()
        {
            var spec = Spec();
            spec.Compare.Add(new ColumnPair("Invoice No", "Inv No"));
            var r = Reconciler.Reconcile(Books(), Bank(), spec);
            Assert.Equal(2, r.Columns.Count);

            var bad = Spec();
            bad.Compare.Add(new ColumnPair("Amount", "Value"));
            var ex = Assert.Throws<UserFacingException>(() => Reconciler.Reconcile(Books(), Bank(), bad));
            Assert.Contains("Value", ex.Message);
            Assert.Throws<UserFacingException>(() => Reconciler.Reconcile(Books(), Bank(), new ReconSpec()));
        }

        [Fact]
        public void DateColumnsAreComparedExactlyNotTotalled()
        {
            var a = Table("A", new[] { "ID", "Bill Date" }, new object[] { "X", 45658.0 }, new object[] { "Y", 45659.0 });
            var b = Table("B", new[] { "ID", "Bill Date" }, new object[] { "X", 45658.0 }, new object[] { "Y", 45660.0 });
            a.NumberFormats[1] = "dd-mm-yyyy";
            b.NumberFormats[1] = "[$-409]d-mmm-yy;@";
            var r = Reconciler.Reconcile(a, b, new ReconSpec { Keys = { new ColumnPair("ID", "ID") }, Compare = { new ColumnPair("Bill Date", "Bill Date") } });
            var col = r.Columns.Single();
            Assert.False(col.Numeric);
            Assert.Equal("Date", col.TypeName);
            Assert.Equal(1, col.Mismatched);
            Assert.False(Reconciler.IsNumericColumn(a, "Bill Date", new ReconSpec()));
            Assert.True(Reconciler.IsDateColumn(a, "Bill Date"));
        }

        // Fin 14 vs Adjustments style data: the same amounts with the opposite sign, dates as text vs real dates.
        private static (SourceTable fin, SourceTable adj) Ledger()
        {
            var fin = Table("Fin 14", new[] { "Family ID", "Date", "Amount", "Description" },
                new object[] { 465298.0, "10/27/2026", -604.65, "Refund" },
                new object[] { 347855.0, "10/27/2026", -1308.51, "Refund" },
                new object[] { 432601.0, "10/27/2026", -135.0, "Write-off" },
                new object[] { 488908.0, "10/28/2026", 100.0, "Fee" },
                new object[] { 111111.0, "10/29/2026", -50.0, "Fee" });
            var adj = Table("Adjustments", new[] { "Family ID", "Date", "Amt", "Narration" },
                new object[] { 465298.0, 46322.0, 604.65, "refund A" },     // 46322 = 27-Oct-2026
                new object[] { 347855.0, 46322.0, 1308.51, "refund B" },
                new object[] { 432601.0, 46322.25, 135.0, "w/o" },         // same day, with a time
                new object[] { 488908.0, 46323.0, 150.0, "fee" },          // differs by 50 after sign flip
                new object[] { 222222.0, 46324.0, 75.0, "fee" });
            adj.NumberFormats[1] = "General";                               // real dates shown as numbers
            return (fin, adj);
        }

        private static ReconSpec LedgerSpec(ReconSignMode signs) => new ReconSpec
        {
            NameA = "Fin 14", NameB = "Adjustments", Signs = signs,
            Keys = { new ColumnPair("Family ID", "Family ID") },
            Compare = { new ColumnPair("Date", "Date"), new ColumnPair("Amount", "Amt") },
            Show = { new ColumnPair { A = "Description", B = "Narration" } },
            GroupBy = new ColumnPair("Description", "Narration")
        };

        [Fact]
        public void OppositeSignsNetToZero()
        {
            var (fin, adj) = Ledger();
            var same = Reconciler.Reconcile(fin, adj, LedgerSpec(ReconSignMode.Same));
            Assert.Equal(4, same.Mismatched);
            Assert.Contains(same.Warnings, w => w.Contains("opposite sign"));
            Assert.Equal(-1209.30, same.Rows.Single(r => (double)r.Keys[0] == 465298).Differences[1].Value, 6);

            var (fin2, adj2) = Ledger();
            var r = Reconciler.Reconcile(fin2, adj2, LedgerSpec(ReconSignMode.Opposite));
            Assert.Equal(3, r.Matched);     // -604.65 + 604.65 = 0 etc.
            Assert.Equal(1, r.Mismatched);  // 100 + 150 = 250
            Assert.Equal(1, r.OnlyInA);
            Assert.Equal(1, r.OnlyInB);
            var fee = r.Rows.Single(x => (double)x.Keys[0] == 488908);
            Assert.Equal(250.0, fee.Differences[1].Value, 6);
            var amount = r.Columns.Single(c => c.Column.A == "Amount");
            Assert.Equal(-1998.16, amount.TotalA, 6);
            Assert.Equal(2273.16, amount.TotalB, 6);
            Assert.Equal(275.0, amount.Difference, 6);           // A + B
            Assert.DoesNotContain(r.Warnings, w => w.Contains("opposite sign"));
        }

        [Fact]
        public void IgnoreSignComparesSizes()
        {
            var (fin, adj) = Ledger();
            var r = Reconciler.Reconcile(fin, adj, LedgerSpec(ReconSignMode.IgnoreSign));
            Assert.Equal(3, r.Matched);
            Assert.Equal(-50.0, r.Rows.Single(x => (double)x.Keys[0] == 488908).Differences[1].Value, 6); // |100| - |150|
        }

        [Fact]
        public void TextDatesMatchRealDatesByDay()
        {
            var (fin, adj) = Ledger();
            var r = Reconciler.Reconcile(fin, adj, LedgerSpec(ReconSignMode.Opposite));
            var date = r.Columns.Single(c => c.Column.A == "Date");
            Assert.True(date.IsDate);
            Assert.Equal(0, date.Mismatched);                     // "10/27/2026" = 46322, and 46322.25 is the same day
            Assert.True(Reconciler.IsDateColumn(fin, "Date"));

            var (fin2, adj2) = Ledger();
            var exact = LedgerSpec(ReconSignMode.Opposite);
            exact.DatesByDay = false;
            Assert.Equal(1, Reconciler.Reconcile(fin2, adj2, exact).Columns.Single(c => c.Column.A == "Date").Mismatched);
        }

        [Fact]
        public void ShownColumnsMayExistInOneSheetOnly()
        {
            var (fin, adj) = Ledger();
            var spec = LedgerSpec(ReconSignMode.Opposite);
            spec.GroupBy = null;
            spec.Show = new List<ColumnPair> { new ColumnPair { A = null, B = "Narration" }, new ColumnPair { A = "Description", B = null } };
            var r = Reconciler.Reconcile(fin, adj, spec);
            var refund = r.Rows.Single(x => (double)x.Keys[0] == 465298);
            Assert.Null(refund.ShowA[0]);
            Assert.Equal("refund A", refund.ShowB[0]);      // column of sheet B only
            Assert.Equal("Refund", refund.ShowA[1]);        // column of sheet A only
            Assert.Null(refund.ShowB[1]);
            var onlyB = r.Rows.Single(x => x.Status == ReconStatus.OnlyInB);
            Assert.Equal("fee", onlyB.ShowB[0]);
            Assert.Null(r.ShowFormatsA[0]);
        }

        [Fact]
        public void ShownColumnsAndDescriptionWiseStatusCounts()
        {
            var (fin, adj) = Ledger();
            var r = Reconciler.Reconcile(fin, adj, LedgerSpec(ReconSignMode.Opposite));
            var refund = r.Rows.Single(x => (double)x.Keys[0] == 465298);
            Assert.Equal("Refund", refund.ShowA[0]);
            Assert.Equal("refund A", refund.ShowB[0]);
            var onlyB = r.Rows.Single(x => x.Status == ReconStatus.OnlyInB);
            Assert.Null(onlyB.ShowA[0]);
            Assert.Equal("fee", onlyB.ShowB[0]);

            // Description-wise: "Fee" (A) and "fee" (B) are one item when case is ignored.
            var fee = r.Groups.Single(g => g.Group == "Fee");
            Assert.Equal(2, fee.RowsA);
            Assert.Equal(2, fee.RowsB);
            Assert.Equal(1, fee.Mismatched);
            Assert.Equal(1, fee.OnlyInA);
            Assert.Equal(1, fee.OnlyInB);
            Assert.Equal(50.0 + 225.0, fee.Differences[0], 6);   // (100 - 50) + (150 + 75), opposite signs
            var refundGroup = r.Groups.Single(g => g.Group == "Refund");
            Assert.Equal(2, refundGroup.Matched);                 // grouped by the A description for records in both
        }

        [Fact]
        public void ReconcilesOnlyTheChosenItems()
        {
            var (fin, adj) = Ledger();
            var spec = LedgerSpec(ReconSignMode.Opposite);
            spec.FilterColumn = spec.GroupBy;
            spec.FilterValues = new List<string> { "fee" };            // case-insensitive: matches "Fee" in A and "fee" in B
            var r = Reconciler.Reconcile(fin, adj, spec);
            Assert.Equal(0, r.Matched);
            Assert.Equal(1, r.Mismatched);
            Assert.Equal(1, r.OnlyInA);
            Assert.Equal(1, r.OnlyInB);
            Assert.Equal(2, r.RowsA);
            Assert.Single(r.Groups);
            var amount = r.Columns.Single(c => c.Column.A == "Amount");
            Assert.Equal(50.0, amount.TotalA, 6);                      // 100 - 50
            Assert.Equal(225.0, amount.TotalB, 6);                     // 150 + 75
            Assert.Equal(5, r.Rows.Single(x => x.Status == ReconStatus.Mismatched).RowA);   // sheet row kept after filtering
            Assert.Contains(r.Warnings, w => w.StartsWith("Only Description = fee"));

            var items = Reconciler.DistinctItems(fin, "Description", adj, "Narration", new ReconSpec());
            var fee = items.Single(i => i.Value == "Fee");
            Assert.Equal(2, fee.CountA);
            Assert.Equal(2, fee.CountB);
        }

        [Fact]
        public void SuggestsPairsAndKey()
        {
            var pairs = Reconciler.SuggestPairs(BookHeaders, new[] { "amount", "STATUS", "Invoice  No.", "Branch" });
            Assert.Equal("Invoice  No.", pairs.Single(p => p.A == "Invoice No").B);
            Assert.Equal("amount", pairs.Single(p => p.A == "Amount").B);
            Assert.Null(pairs.Single(p => p.A == "Center").B);
            var abbreviated = Reconciler.SuggestPairs(new[] { "Invoice No", "Amount", "Txn Date", "Center" }, new[] { "Inv No", "Amt", "Transaction Dt", "Branch" });
            Assert.Equal("Inv No", abbreviated[0].B);
            Assert.Equal("Amt", abbreviated[1].B);
            Assert.Equal("Transaction Dt", abbreviated[2].B);
            Assert.Null(abbreviated[3].B);
            Assert.Equal("Invoice No", Reconciler.SuggestKey(Books(), pairs));
            Assert.True(Reconciler.IsNumericColumn(Books(), "Amount", new ReconSpec()));
            Assert.False(Reconciler.IsNumericColumn(Books(), "Status", new ReconSpec()));
        }
    }
}
