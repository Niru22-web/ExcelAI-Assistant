using System;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class BankMatchTests
    {
        private static double D(int day) => new DateTime(2026, 10, day).ToOADate();

        private static SourceTable Table(string name, string[] headers, params object[][] rows)
        {
            var t = new SourceTable { Name = name, Headers = headers, FirstDataRow = 2, Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        // Bank statement: Debit / Credit columns, references only inside the narration.
        private static SourceTable Bank() => Table("Bank", new[] { "Value Date", "Narration", "Debit", "Credit" },
            new object[] { null, "Opening balance", null, null },
            new object[] { D(1), "NEFT/UTIBN52026100112345/ASHA TRADERS", null, 15000.0 },   // ref inside the narration
            new object[] { D(2), "CHQ DEP 001234 BALA & CO", null, 8000.0 },                  // cheque no.
            new object[] { D(5), "UPI/612345678901/CHITRA", null, 2500.0 },                   // same day as ledger
            new object[] { D(9), "IMPS/P2A/612399887766/DELTA", null, 4000.0 },               // ledger 2 days earlier
            new object[] { D(12), "NEFT/FORTUNE MART", null, 10000.0 },                       // = 6000 + 4000 in ledger (split)
            new object[] { D(15), "Bank charges", 250.0, null },                              // not in the ledger
            new object[] { D(20), "NEFT/UTIBN52026102099999/ESHAN", null, 1200.0 });         // ref same as ledger, amount differs

        // Ledger (books): receipts as negative amounts (credit side of the customer), own reference column.
        private static SourceTable Ledger() => Table("Ledger", new[] { "Date", "Particulars", "Ref No", "Amount" },
            new object[] { D(1), "Asha Traders", "UTIBN52026100112345", -15000.0 },
            new object[] { D(3), "Bala & Co chq", "1234", -8000.0 },
            new object[] { D(5), "Chitra", null, -2500.0 },
            new object[] { D(7), "Delta Pharma", null, -4000.0 },
            new object[] { D(11), "Fortune Mart part 1", null, -6000.0 },
            new object[] { D(12), "Fortune Mart part 2", null, -4000.0 },
            new object[] { D(20), "Eshan Labs", "UTIBN52026102099999", -1250.0 },
            new object[] { D(25), "Gamma Ltd", null, -3000.0 });                             // not in the bank

        private static BankMatchSpec Spec() => new BankMatchSpec
        {
            NameA = "Bank", NameB = "Ledger", Signs = ReconSignMode.Opposite, DateWindow = 3, MaxGroup = 3,
            A = new BankSide { DateColumn = "Value Date", DebitColumn = "Debit", CreditColumn = "Credit", TextColumn = "Narration" },
            B = new BankSide { DateColumn = "Date", AmountColumn = "Amount", RefColumn = "Ref No", TextColumn = "Particulars" }
        };

        private static BankEntry A(BankMatchResult r, string text) => r.A.Single(e => e.Text.StartsWith(text, StringComparison.Ordinal));
        private static BankEntry B(BankMatchResult r, string text) => r.B.Single(e => e.Text.StartsWith(text, StringComparison.Ordinal));

        [Fact]
        public void MatchesByReferenceDateWindowAndSplits()
        {
            var r = BankMatcher.Match(Bank(), Ledger(), Spec());
            Assert.Equal(7, r.A.Count);                       // opening balance line left out
            Assert.Equal(1, r.RowsSkippedA);
            Assert.Equal(BankMatchRule.Reference, A(r, "NEFT/UTIBN5202610011").Rule);   // ledger ref found inside the narration
            Assert.Equal(BankMatchRule.Reference, A(r, "CHQ DEP").Rule);                 // 001234 = 1234
            Assert.Equal(BankMatchRule.SameDate, A(r, "UPI/").Rule);
            var delta = A(r, "IMPS/");
            Assert.Equal(BankMatchRule.NearDate, delta.Rule);
            Assert.Equal(-2, B(r, "Delta").DayDiff);
            var fortune = A(r, "NEFT/FORTUNE");
            Assert.Equal(BankMatchRule.Split, fortune.Rule);
            Assert.Equal(2, r.B.Count(e => e.MatchId == fortune.MatchId));
            Assert.False(A(r, "Bank charges").Matched);
            Assert.False(B(r, "Gamma").Matched);
            Assert.False(A(r, "NEFT/UTIBN5202610209").Matched);   // reference only in the narration and a different amount: not paired
            Assert.Equal(5, r.Matches);
        }

        [Fact]
        public void AmountDifferenceOnTheSameReferenceIsShown()
        {
            // With a reference column on both sides, the same reference with a different amount is paired as "amount differs".
            var bank = Bank();
            var withRef = Table("Bank", new[] { "Value Date", "Narration", "Debit", "Credit", "UTR" },
                Enumerable.Range(0, bank.RowCount).Select(i => new object[] { bank.Rows[i, 0], bank.Rows[i, 1], bank.Rows[i, 2], bank.Rows[i, 3], i == 7 ? "UTIBN52026102099999" : null }).ToArray());
            var spec = Spec();
            spec.A.RefColumn = "UTR";
            var r = BankMatcher.Match(withRef, Ledger(), spec);
            var eshan = A(r, "NEFT/UTIBN5202610209");
            Assert.Equal(BankMatchRule.AmountDiffers, eshan.Rule);
            Assert.Equal(eshan.MatchId, B(r, "Eshan").MatchId);
        }

        [Fact]
        public void SignsMatterAndAreSuggested()
        {
            var spec = Spec();
            spec.Signs = ReconSignMode.Same;
            spec.UseReferences = false;
            var r = BankMatcher.Match(Bank(), Ledger(), spec);
            Assert.Equal(0, r.Matches);
            Assert.Contains(r.Warnings, w => w.Contains("Opposite signs"));
            Assert.Equal(ReconSignMode.Opposite, BankMatcher.SuggestSigns(new[] { 100.0, 250.5, 75.0 }, new[] { -100.0, -250.5, 10.0 }));
            Assert.Equal(ReconSignMode.Same, BankMatcher.SuggestSigns(new[] { 100.0, 250.5 }, new[] { 100.0, 250.5 }));
        }

        [Fact]
        public void OneToOneOnlyAndDateWindow()
        {
            var spec = Spec();
            spec.MaxGroup = 1;
            spec.DateWindow = 1;
            var r = BankMatcher.Match(Bank(), Ledger(), spec);
            Assert.False(A(r, "NEFT/FORTUNE").Matched);       // no splits
            Assert.False(A(r, "IMPS/").Matched);              // 2 days apart, window is 1
            Assert.Equal("1234", BankMatcher.NormalizeRef("001234"));
            Assert.Null(BankMatcher.NormalizeRef("12"));
            Assert.Null(BankMatcher.NormalizeRef("ASHA"));
        }

        [Fact]
        public void SuggestsColumns()
        {
            var bank = BankMatcher.Suggest(Bank());
            Assert.Equal("Value Date", bank.DateColumn);
            Assert.Equal("Debit", bank.DebitColumn);
            Assert.Equal("Credit", bank.CreditColumn);
            Assert.Equal("Narration", bank.TextColumn);
            var ledger = BankMatcher.Suggest(Ledger());
            Assert.Equal("Date", ledger.DateColumn);
            Assert.Equal("Amount", ledger.AmountColumn);
            Assert.Equal("Ref No", ledger.RefColumn);
        }
    }
}
