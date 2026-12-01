using System;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class GstRecoTests
    {
        private const string Asha = "27AAPFU0939F1ZV", Bala = "29AABCT1332L1ZA", Chitra = "33AACCB1234M1ZZ", Delta = "07AAACR5055K1Z9", Gamma = "24AAGFG8888Q1ZD";
        private static double D(int day) => new DateTime(2026, 10, day).ToOADate();

        private static SourceTable Table(string name, string[] headers, params object[][] rows)
        {
            var t = new SourceTable { Name = name, Headers = headers, FirstDataRow = 2, Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        // Purchase register (books).
        private static SourceTable Books() => Table("Purchase Register", new[] { "Supplier GSTIN", "Supplier Name", "Invoice No", "Invoice Date", "Taxable Value", "IGST", "CGST", "SGST" },
            new object[] { Asha, "Asha Traders", "INV-2045", D(1), 10000.0, 0.0, 900.0, 900.0 },              // exact
            new object[] { Bala, "Bala & Co", "BC/0778/26-27", D(3), 5000.0, 900.0, 0.0, 0.0 },              // 2B has "778" (format)
            new object[] { Chitra, "Chitra Stores", "C-15", D(5), 8000.0, 0.0, 720.0, 720.0 },               // taxable differs
            new object[] { Delta, "Delta Pharma", "D901", D(7), 2000.0, 360.0, 0.0, 0.0 },                   // IGST vs CGST/SGST
            new object[] { Asha, "Asha Traders", "INV-2050", D(9), 3000.0, 0.0, 270.0, 270.0 },             // not in 2B
            new object[] { " 27aapfu0939f1zv ", "Asha Traders", "inv 2051", D(10), 1000.0, 0.0, 90.0, 90.0 },// GSTIN spacing/case; 2B "INV2051"
            new object[] { Delta, "Delta Pharma", "D-77", D(12), 4000.0, 720.0, 0.0, 0.0 },                  // 2B "D/0077-B"? -> amount match
            new object[] { "27AAPFU0939F1ZX", "Typo Supplier", "T1", D(13), 500.0, 90.0, 0.0, 0.0 },         // invalid GSTIN
            new object[] { null, "Total", null, null, 33500.0, 2070.0, 1980.0, 1980.0 });                     // totals row

        // GSTR-2B (B2B sheet).
        private static SourceTable Gstr2b() => Table("GSTR-2B", new[] { "GSTIN of supplier", "Trade/Legal name", "Invoice number", "Invoice Date", "Taxable Value (₹)", "Integrated Tax(₹)", "Central Tax(₹)", "State/UT Tax(₹)" },
            new object[] { Asha, "ASHA TRADERS", "INV-2045", D(1), 10000.0, 0.0, 900.0, 900.0 },
            new object[] { Bala, "BALA AND CO", "778", D(3), 5000.0, 900.0, 0.0, 0.0 },
            new object[] { Chitra, "CHITRA STORES", "C-15", D(5), 8500.0, 0.0, 765.0, 765.0 },
            new object[] { Delta, "DELTA PHARMA", "D901", D(7), 2000.0, 0.0, 180.0, 180.0 },
            new object[] { Asha, "ASHA TRADERS", "INV2051", D(10), 1000.5, 0.0, 90.0, 90.0 },              // within ₹1
            new object[] { Delta, "DELTA PHARMA", "DP-SPL-A", D(12), 4000.0, 720.0, 0.0, 0.0 },
            new object[] { Gamma, "GAMMA LTD", "G-1", D(20), 7000.0, 1260.0, 0.0, 0.0 });                  // not in books

        private static GstSpec Spec(SourceTable a, SourceTable b) => new GstSpec { NameA = "Books", NameB = "GSTR-2B", A = GstReconciler.Suggest(a), B = GstReconciler.Suggest(b) };

        private static GstRecord ByInvoice(GstResult r, string inv) => r.Records.Single(x => x.A?.InvoiceNo == inv || x.A == null && x.B?.InvoiceNo == inv);

        [Fact]
        public void GstinCheckDigit()
        {
            Assert.True(GstReconciler.IsValidGstin(Asha));
            Assert.True(GstReconciler.IsValidGstin(Delta));
            Assert.False(GstReconciler.IsValidGstin("27AAPFU0939F1ZX"));
            Assert.False(GstReconciler.IsValidGstin("27AAPFU0939F1Z"));
            Assert.Equal(Asha, GstReconciler.NormalizeGstin(" 27aapfu0939f1zv "));
        }

        [Fact]
        public void InvoiceNumberForms()
        {
            Assert.Equal("INV2045", GstReconciler.InvoiceKey("inv/2045"));
            Assert.Equal(GstReconciler.InvoiceKey("INV-2051"), GstReconciler.InvoiceKey("inv 2051"));
            Assert.Equal("778", GstReconciler.InvoiceCore("BC/0778/26-27"));
            Assert.Equal("778", GstReconciler.InvoiceCore("778"));
            Assert.Equal("2045", GstReconciler.InvoiceCore("INV/2045/2026-27"));
            Assert.Null(GstReconciler.InvoiceCore("ABC"));
        }

        [Fact]
        public void SuggestsPortalAndRegisterColumns()
        {
            var b = GstReconciler.Suggest(Gstr2b());
            Assert.Equal("GSTIN of supplier", b.Gstin);
            Assert.Equal("Trade/Legal name", b.Supplier);
            Assert.Equal("Invoice number", b.InvoiceNo);
            Assert.Equal("Invoice Date", b.InvoiceDate);
            Assert.Equal("Taxable Value (₹)", b.Taxable);
            Assert.Equal("Integrated Tax(₹)", b.Igst);
            Assert.Equal("Central Tax(₹)", b.Cgst);
            Assert.Equal("State/UT Tax(₹)", b.Sgst);
            var a = GstReconciler.Suggest(Books());
            Assert.Equal("Supplier GSTIN", a.Gstin);
            Assert.Equal("Supplier Name", a.Supplier);
            Assert.Equal("Invoice No", a.InvoiceNo);
        }

        [Fact]
        public void ReconcilesInvoices()
        {
            var books = Books(); var g2b = Gstr2b();
            var r = GstReconciler.Reconcile(books, g2b, Spec(books, g2b));
            Assert.Equal(new[] { "IGST", "CGST", "SGST" }, r.Compared);
            Assert.Equal(1, r.SkippedA);                                          // totals row
            var asha = ByInvoice(r, "INV-2045");
            Assert.Equal(GstStatus.Matched, asha.Status);
            Assert.Equal(GstMatchRule.Exact, asha.Rule);
            var bala = ByInvoice(r, "BC/0778/26-27");
            Assert.Equal(GstStatus.Matched, bala.Status);
            Assert.Equal(GstMatchRule.InvoiceFormat, bala.Rule);
            var chitra = ByInvoice(r, "C-15");
            Assert.Equal(GstStatus.Mismatched, chitra.Status);
            Assert.Equal(new[] { "Taxable value", "CGST", "SGST" }, chitra.Reasons);
            Assert.Equal(-90, chitra.TaxDifference, 6);
            Assert.Equal(new[] { "IGST vs CGST/SGST" }, ByInvoice(r, "D901").Reasons);
            Assert.Equal(GstStatus.OnlyInA, ByInvoice(r, "INV-2050").Status);
            var spaced = ByInvoice(r, "inv 2051");
            Assert.Equal(GstStatus.Matched, spaced.Status);                       // GSTIN case/spaces, invoice symbols, ₹0.50 within tolerance
            var amount = ByInvoice(r, "D-77");
            Assert.Equal(GstMatchRule.Amount, amount.Rule);
            Assert.Equal("DP-SPL-A", amount.B.InvoiceNo);
            Assert.Equal(GstStatus.OnlyInB, ByInvoice(r, "G-1").Status);
            Assert.Equal(GstStatus.OnlyInA, ByInvoice(r, "T1").Status);
            Assert.Contains(r.Warnings, w => w.Contains("not valid") && w.Contains("27AAPFU0939F1ZX"));
            var supplier = r.Suppliers.Single(s => s.Gstin == Asha);
            Assert.Equal(3, supplier.InA);
            Assert.Equal(2, supplier.InB);
            Assert.Equal(1, supplier.OnlyInA);
            Assert.Equal(540, supplier.Difference, 6);
        }

        [Fact]
        public void StrictMatchingOptions()
        {
            var books = Books(); var g2b = Gstr2b();
            var spec = Spec(books, g2b);
            spec.LenientInvoiceNo = false;
            spec.MatchOnAmount = false;
            var r = GstReconciler.Reconcile(books, g2b, spec);
            Assert.Equal(GstStatus.OnlyInA, ByInvoice(r, "BC/0778/26-27").Status);
            Assert.Equal(GstStatus.OnlyInA, ByInvoice(r, "D-77").Status);
        }

        [Fact]
        public void PortalHeadersOnTwoRowsAreMerged()
        {
            // As read from the GSTR-2B Excel: title rows, "Invoice details" / "Tax Amount" over the real headers.
            var raw = Table("B2B", new[] { "Taxpayer's GSTIN", "27AAPFU0939F1ZV", "", "", "", "" },
                new object[] { "Trade/Legal name", "My Company", null, null, null, null },
                new object[] { "GSTIN of supplier", "Trade/Legal name", "Invoice details", null, null, "Tax Amount" },
                new object[] { null, null, "Invoice number", "Invoice Date", "Taxable Value (₹)", "Integrated Tax(₹)" },
                new object[] { Asha, "ASHA TRADERS", "INV-2045", "01-10-2026", 10000.0, 0.0 },
                new object[] { Gamma, "GAMMA LTD", "G-1", "20-10-2026", 7000.0, 1260.0 });
            var t = GstReconciler.FixHeaders(raw);
            Assert.Equal(new[] { "GSTIN of supplier", "Trade/Legal name", "Invoice number", "Invoice Date", "Taxable Value (₹)", "Integrated Tax(₹)" }, t.Headers);
            Assert.Equal(2, t.RowCount);
            Assert.Equal(Asha, t.Rows[0, 0]);
            Assert.Equal(5, t.SheetRow(0));
            Assert.Same(Books().GetType(), GstReconciler.FixHeaders(Books()).GetType());
            Assert.Equal("Supplier GSTIN", GstReconciler.FixHeaders(Books()).Headers[0]);
        }
    }
}
