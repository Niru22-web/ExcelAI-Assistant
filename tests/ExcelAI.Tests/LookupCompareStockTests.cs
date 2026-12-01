using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class LookupCompareStockTests
    {
        private static SourceTable Table(string name, string[] headers, params object[][] rows)
        {
            var t = new SourceTable { Name = name, Headers = headers, FirstDataRow = 2, SheetColumns = Enumerable.Range(1, headers.Length).ToArray(), NumberFormats = headers.Select(h => "General").ToArray(), Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static double D(int m, int d) => new DateTime(2026, m, d).ToOADate();

        private static SourceTable Bills() => Table("Bills", new[] { "Center", "Item", "Bill Date", "Qty" },
            new object[] { "Pune", "Paper", D(4, 10), 5.0 },
            new object[] { "pune ", "TONER", D(6, 2), 1.0 },
            new object[] { "Delhi", "Paper", D(5, 1), 2.0 },
            new object[] { "Delhi", "Pens", D(5, 1), 3.0 });

        private static SourceTable Rates() => Table("Rates", new[] { "Center", "Item", "From", "Rate", "Vendor" },
            new object[] { "Pune", "Paper", D(4, 1), 250.0, "Asha" },
            new object[] { "Pune", "Toner", D(4, 1), 1800.0, "Bala" },
            new object[] { "Pune", "Toner", D(6, 1), 1900.0, "Bala" },
            new object[] { "Delhi", "Paper", D(4, 1), 240.0, "Chitra" },
            new object[] { "Delhi", "Paper", D(4, 15), 245.0, "Delta" });

        [Fact]
        public void LookupWithTwoConditionsAndAsOfDate()
        {
            var spec = new LookupSpec { TargetName = "Bills", SourceName = "Rates", Keys = LookupMerger.SuggestKeys(Bills(), Rates()), Bring = { "Rate", "Vendor" }, AsOfDate = new ColumnPair("Bill Date", "From") };
            Assert.Equal(new[] { "Center", "Item" }, spec.Keys.Select(k => k.A));
            var r = LookupMerger.Lookup(Bills(), Rates(), spec);
            Assert.Equal(250.0, r.Values[0, 0]);
            Assert.Equal(1900.0, r.Values[1, 0]);              // June bill: the rate from 1 June ("pune " / "TONER" match)
            Assert.Equal(245.0, r.Values[2, 0]);               // the latest rate on or before 1 May
            Assert.Equal("Delta", r.Values[2, 1]);
            Assert.Null(r.Values[3, 0]);                       // no rate for Pens
            Assert.Equal(3, r.Matched);
            Assert.Equal(new[] { 3 }, r.MissingRows);
            Assert.Equal(new[] { "Rate", "Vendor" }, r.Fields.Select(f => f.Name));
        }

        [Fact]
        public void LookupSeveralMatchesAndFormulas()
        {
            var spec = new LookupSpec { TargetName = "Bills", SourceName = "Rates", Keys = { new ColumnPair("Center", "Center"), new ColumnPair("Item", "Item") }, Bring = { "Rate" }, Multiple = LookupMultiple.Count, NotFound = "-" };
            var r = LookupMerger.Lookup(Bills(), Rates(), spec);
            Assert.Equal(2.0, r.Values[1, 0]);                 // two Toner rates for Pune
            Assert.Equal("-", r.Values[3, 0]);
            Assert.Equal("Rate (count)", r.Fields[0].Name);
            spec.Multiple = LookupMultiple.First;
            spec.Formulas = true;
            r = LookupMerger.Lookup(Bills(), Rates(), spec);
            Assert.Equal("=XLOOKUP(1,(Rates!$A$2:$A$6=$A2)*(Rates!$B$2:$B$6=$B2),Rates!$D$2:$D$6,\"-\")", r.Values[0, 0]);
            Assert.True(r.Fields[0].IsFormula);
            spec.AsOfDate = new ColumnPair("Bill Date", "From");
            Assert.Throws<UserFacingException>(() => LookupMerger.Lookup(Bills(), Rates(), spec));
        }

        [Fact]
        public void ComparesThreeSources()
        {
            var books = Table("Books", new[] { "Invoice", "Amount" }, new object[] { "INV1", 100.0 }, new object[] { "INV2", 200.0 }, new object[] { "INV3", 300.0 }, new object[] { "INV3", 50.0 });
            var bank = Table("Bank", new[] { "Ref", "Amt" }, new object[] { "inv1", 100.0 }, new object[] { "INV2", 210.0 }, new object[] { "INV3", 350.0 });
            var gst = Table("GSTR", new[] { "Invoice no", "Value" }, new object[] { "INV1", "100" }, new object[] { "INV3", 350.0 }, new object[] { "INV4", 10.0 });
            var r = MultiCompare.Compare(new List<CompareSource>
            {
                new CompareSource { Name = "Books", Table = books, KeyColumn = "Invoice", ValueColumn = "Amount" },
                new CompareSource { Name = "Bank", Table = bank, KeyColumn = "Ref", ValueColumn = "Amt" },
                new CompareSource { Name = "GSTR", Table = gst, KeyColumn = "Invoice no", ValueColumn = "Value" }
            }, 0.01);
            var byKey = r.Lines.ToDictionary(l => l.Key.ToUpperInvariant(), l => l);
            Assert.Equal("In all, values agree", byKey["INV1"].Status);          // "inv1" and "100" as text match
            Assert.Equal("In all, values agree", byKey["INV3"].Status);          // 300 + 50 in the books
            Assert.Equal("Missing in GSTR", byKey["INV2"].Status);
            Assert.Equal("Missing in Books, Bank", byKey["INV4"].Status);
            Assert.True(r.Lines.First().Problem);
            Assert.Contains(r.Warnings, w => w.Contains("added up"));
        }

        [Fact]
        public void StockAgainstPhysicalCount()
        {
            var ledger = Table("Stock Ledger", new[] { "Item Code", "Item Name", "Opening", "Inward", "Outward", "Rate" },
                new object[] { "A001", "Paper A4", 100.0, 50.0, 30.0, 250.0 },        // 120
                new object[] { "A002", "Toner", 10.0, 0.0, 4.0, 1800.0 },             // 6
                new object[] { "A002", null, 0.0, 2.0, 0.0, null },                    // +2 = 8
                new object[] { "A003", "Pens", 500.0, 0.0, 100.0, 10.0 },              // 400
                new object[] { "A004", "Stapler", 5.0, 0.0, 0.0, 120.0 });             // 5, not counted
            var count = Table("Physical", new[] { "Code", "Counted" },
                new object[] { "a001", 120.0 }, new object[] { "A002", 7.0 }, new object[] { "A003", 380.0 }, new object[] { "A003", 25.0 }, new object[] { "A009", 3.0 });
            var r = StockReconciler.Reconcile(ledger, count, new StockSpec { BookName = "Stock Ledger", CountName = "Physical", BookItem = "Item Code", BookDescription = "Item Name", Opening = "Opening", Inward = "Inward", Outward = "Outward", Rate = "Rate", CountItem = "Code", CountQty = "Counted" });
            var by = r.Lines.ToDictionary(l => l.Item.ToUpperInvariant(), l => l);
            Assert.Equal("Matched", by["A001"].Status);
            Assert.Equal("Shortage", by["A002"].Status);
            Assert.Equal(-1, by["A002"].Difference);
            Assert.Equal(-1800, by["A002"].DifferenceValue);
            Assert.Equal("Excess", by["A003"].Status);                                // 380 + 25 counted vs 400
            Assert.Equal(50, by["A003"].DifferenceValue);
            Assert.Equal("Not counted", by["A004"].Status);
            Assert.Equal("Not in books", by["A009"].Status);
            Assert.Equal("Shortage", r.Lines[0].Status);
        }
    }
}
