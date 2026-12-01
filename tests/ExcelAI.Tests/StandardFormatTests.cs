using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class StandardFormatTests
    {
        private static ColumnKind K(string header, string format, params object[] values) => SheetStandardizer.Classify(header, values, format);

        [Fact]
        public void ClassifiesColumns()
        {
            Assert.Equal(ColumnKind.Amount, K("Amount", "General", 1200.0, 500.0, 75.0));          // amount word
            Assert.Equal(ColumnKind.Amount, K("Qty x Rate", "General", 12.5, 3.0));                 // decimals
            Assert.Equal(ColumnKind.Count, K("Qty", "General", 1.0, 25.0, 300.0));
            Assert.Equal(ColumnKind.Id, K("Invoice No", "General", 2045.0, 2046.0, 2047.0));        // not 2,045
            Assert.Equal(ColumnKind.Id, K("Year", "General", 2025.0, 2026.0));
            Assert.Equal(ColumnKind.Id, K("Mobile", "General", 9876543210.0));
            Assert.Equal(ColumnKind.Id, K("Ref", "General", 100001.0, 100002.0, 100003.0, 100004.0, 100005.0));
            Assert.Equal(ColumnKind.Id, K("Customer", "General", 100001.0, 100002.0, 100003.0, 100004.0, 100005.0)); // long unique numbers
            Assert.Equal(ColumnKind.Amount, K("Bill Amount", "General", 2045.0, 2046.0));         // amount word wins over "bill"
            Assert.Equal(ColumnKind.Date, K("Anything", "dd-mm-yyyy", 46000.0, 46001.0));
            Assert.Equal(ColumnKind.Date, K("Bill Date", "General", 46000.0, 46010.0));            // date serials shown as numbers
            Assert.Equal(ColumnKind.Percent, K("Margin", "0.0%", 0.25, 0.3));
            Assert.Equal(ColumnKind.Percent, K("Share", "General", 0.25, 0.3));
            Assert.Equal(ColumnKind.Text, K("Center", "General", "Pune", "Delhi"));
            Assert.Equal(ColumnKind.Text, K("Empty", "General", null, ""));
            Assert.Equal(ColumnKind.Text, K("Total", "General", 10.0, 20.0, "n/a"));               // 2 of 3 is not 80% numbers -> text
        }

        [Fact]
        public void FormatsAndHeaderRow()
        {
            var f = new StandardFormat();
            Assert.Equal("#,##0.00", SheetStandardizer.FormatFor(ColumnKind.Amount, f));
            Assert.Equal("dd-mmm-yyyy", SheetStandardizer.FormatFor(ColumnKind.Date, f));
            Assert.Null(SheetStandardizer.FormatFor(ColumnKind.Id, f));
            Assert.Null(SheetStandardizer.FormatFor(ColumnKind.Percent, f));
            var v = (object[,])System.Array.CreateInstance(typeof(object), new[] { 4, 3 }, new[] { 1, 1 });
            v[1, 1] = "Monthly report";
            v[3, 1] = "Center"; v[3, 2] = "Amount";
            v[4, 1] = "Pune"; v[4, 2] = 10.0;
            Assert.Equal(3, SheetStandardizer.HeaderRow(v));
            Assert.True(SheetStandardizer.HeaderColours.Count >= 4);
        }
    }
}
