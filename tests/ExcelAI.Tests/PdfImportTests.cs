using System;
using System.IO;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;
using Xunit;

namespace ExcelAI.Tests
{
    public class PdfImportTests
    {
        // Column x positions of the statement: Date, Narration, Chq/Ref No, Debit, Credit, Balance.
        private static readonly double[] X = { 30, 95, 280, 360, 430, 500 };

        private static string Statement()
        {
            var b = new PdfDocumentBuilder();
            var font = b.AddStandard14Font(Standard14Font.Helvetica);
            var bold = b.AddStandard14Font(Standard14Font.HelveticaBold);
            void Row(PdfPageBuilder p, double y, PdfDocumentBuilder.AddedFont f, params string[] cells)
            {
                for (int i = 0; i < cells.Length; i++) if (!string.IsNullOrEmpty(cells[i])) p.AddText(cells[i], 9, new PdfPoint(X[i], y), f);
            }
            var p1 = b.AddPage(PageSize.A4);
            p1.AddText("ABC Bank - Statement of account", 14, new PdfPoint(30, 800), bold);
            p1.AddText("Account: XXXX1234   Period: 01-04-2026 to 30-04-2026", 9, new PdfPoint(30, 780), font);
            string[] head = { "Date", "Narration", "Chq/Ref No", "Debit", "Credit", "Balance" };
            Row(p1, 740, bold, head);
            Row(p1, 720, font, "", "Opening Balance", "", "", "", "10,000.00 Cr");
            Row(p1, 700, font, "02-04-2026", "NEFT/UTIB123/ASHA TRADERS", "UTIB123", "", "15,000.00", "25,000.00 Cr");
            Row(p1, 688, font, "", "INV-2045", "", "", "", "");
            Row(p1, 668, font, "05-04-2026", "CHQ 001234 BALA", "001234", "2,500.00", "", "22,500.00 Cr");
            Row(p1, 648, font, "07-04-2026", "Bank charges", "", "250.00", "", "22,250.00 Cr");
            p1.AddText("Page 1 of 2", 8, new PdfPoint(280, 30), font);
            var p2 = b.AddPage(PageSize.A4);
            Row(p2, 800, bold, head);
            Row(p2, 780, font, "10-04-2026", "UPI/612345678901/CHITRA", "612345678901", "", "1,000.00", "23,250.00 Cr");
            Row(p2, 760, font, "", "Closing Balance", "", "", "", "23,250.00 Cr");
            p2.AddText("Page 2 of 2", 8, new PdfPoint(280, 30), font);
            var path = Path.Combine(Path.GetTempPath(), "ExcelAI-statement-" + Guid.NewGuid().ToString("N") + ".pdf");
            File.WriteAllBytes(path, b.Build());
            return path;
        }

        [Fact]
        public void ReadsABankStatement()
        {
            var path = Statement();
            try
            {
                var t = PdfTableReader.Read(new PdfImportSpec { Path = path });
                Assert.True(t.HeaderFound);
                Assert.Equal(new[] { "Date", "Narration", "Chq/Ref No", "Debit", "Credit", "Balance" }, t.Headers);
                Assert.Equal(2, t.PageCount);
                Assert.Equal(4, t.Rows.Count);                                            // opening / closing balance and page footers left out
                Assert.Equal(new DateTime(2026, 4, 2).ToOADate(), t.Rows[0][0]);
                Assert.Equal("NEFT/UTIB123/ASHA TRADERS INV-2045", t.Rows[0][1]);        // wrapped narration joined
                Assert.Equal(15000.0, t.Rows[0][4]);
                Assert.Equal(25000.0, t.Rows[0][5]);
                Assert.Equal("001234", t.Rows[1][2]);                                     // reference column stays text
                Assert.Equal(2500.0, t.Rows[1][3]);
                Assert.Null(t.Rows[1][4]);
                Assert.Equal(250.0, t.Rows[2][3]);
                Assert.Equal(2, t.RowPages[3]);                                           // header repeated on page 2 skipped
                Assert.Equal("UPI/612345678901/CHITRA", t.Rows[3][1]);
                Assert.Contains(t.Warnings, w => w.Contains("left out"));

                var page2 = PdfTableReader.Read(new PdfImportSpec { Path = path, Pages = "2" });
                Assert.Single(page2.Rows);
            }
            finally { File.Delete(path); }
        }

        [Fact]
        public void PagesAmountsAndErrors()
        {
            Assert.Equal(new[] { 1, 2, 3, 5 }, PdfTableReader.ParsePages("1-3, 5, 9", 6));
            Assert.Throws<UserFacingException>(() => PdfTableReader.ParsePages("x", 3));
            Assert.Equal(-250.0, PdfTableReader.ParseAmount("250.00 Dr", true));
            Assert.Equal(250.0, PdfTableReader.ParseAmount("250.00 Dr", false));
            Assert.Equal(123456.5, PdfTableReader.ParseAmount("1,23,456.50", false));
            Assert.Equal(-300.0, PdfTableReader.ParseAmount("(300.00)", false));
            Assert.Throws<UserFacingException>(() => PdfTableReader.Read(new PdfImportSpec { Path = @"C:\nope\missing.pdf" }));
            var notPdf = Path.GetTempFileName();
            File.WriteAllText(notPdf, "hello");
            try { Assert.Throws<UserFacingException>(() => PdfTableReader.Read(new PdfImportSpec { Path = notPdf })); }
            finally { File.Delete(notPdf); }
        }

        [Fact]
        public void InvoiceLinesWithoutDates()
        {
            var b = new PdfDocumentBuilder();
            var font = b.AddStandard14Font(Standard14Font.Helvetica);
            var p = b.AddPage(PageSize.A4);
            double[] x = { 30, 80, 300, 360, 430 };
            void Row(double y, params string[] cells) { for (int i = 0; i < cells.Length; i++) p.AddText(cells[i], 9, new PdfPoint(x[i], y), font); }
            p.AddText("TAX INVOICE  INV-2045  Date: 12-10-2026", 12, new PdfPoint(30, 800), font);
            Row(760, "Sr No", "Item", "Qty", "Rate", "Amount");
            Row(740, "1", "Printer paper A4", "10", "250.00", "2,500.00");
            Row(720, "2", "Toner cartridge", "2", "1,800.00", "3,600.00");
            Row(708, "", "(black, compatible)", "", "", "");
            p.AddText("Total  6,100.00", 9, new PdfPoint(360, 680), font);
            var path = Path.Combine(Path.GetTempPath(), "ExcelAI-invoice-" + Guid.NewGuid().ToString("N") + ".pdf");
            File.WriteAllBytes(path, b.Build());
            try
            {
                var t = PdfTableReader.Read(new PdfImportSpec { Path = path });
                Assert.Equal(new[] { "Sr No", "Item", "Qty", "Rate", "Amount" }, t.Headers);
                Assert.Equal(-1, t.DateColumn);
                Assert.Equal("Toner cartridge (black, compatible)", t.Rows[1][1]);
                Assert.Equal(3600.0, t.Rows[1][4]);
                Assert.Equal(10.0, t.Rows[0][2]);
                Assert.Equal("1", t.Rows[0][0]);                                          // "Sr No" is an ID column
            }
            finally { File.Delete(path); }
        }
    }
}
