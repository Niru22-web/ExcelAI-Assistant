using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class TextExtractionTests
    {
        private static object First(ExtractKind kind, string text, string a1 = null, string a2 = null) =>
            TextExtractor.FindAll(new ExtractField { Kind = kind, Name = kind.ToString(), Arg1 = a1, Arg2 = a2 }, text).FirstOrDefault();

        private static List<object> All(ExtractKind kind, string text) =>
            TextExtractor.FindAll(new ExtractField { Kind = kind, Name = kind.ToString() }, text);

        [Theory]
        [InlineData("NEFT/UTIBN52026101512345/ASHA TRADERS/INV-2045", "UTIBN52026101512345")]
        [InlineData("UPI/612345678901/asha@okhdfcbank/Payment", "612345678901")]
        [InlineData("IMPS/P2A/612399887766/BALA AND CO", "612399887766")]
        [InlineData("Payment recd UTR No: HDFCR52026101512345678 dt 12.10.2026", "HDFCR52026101512345678")]
        [InlineData("RTGS HDFCR52026101598765432 FORTUNE MART", "HDFCR52026101598765432")]
        [InlineData("Ref# 7788991122 settlement", "7788991122")]
        [InlineData("Cash deposit at branch", null)]
        [InlineData("Transfer to savings", null)]
        public void References(string text, string expected) => Assert.Equal(expected, First(ExtractKind.Reference, text));

        [Theory]
        [InlineData("NEFT/UTIB123/ASHA TRADERS/INV-2045 dt 12.10", "INV-2045")]
        [InlineData("Against Invoice No. 2045/26 balance", "2045/26")]
        [InlineData("bill no 77 paid", "77")]
        [InlineData("INV2051 and INV2052", "INV2051")]
        [InlineData("Invoice dt 12.10.2026", null)]
        [InlineData("Billdesk payment", null)]
        public void InvoiceNumbers(string text, string expected) => Assert.Equal(expected, First(ExtractKind.InvoiceNo, text));

        [Fact]
        public void AllInvoicesOfARow()
        {
            Assert.Equal(new object[] { "INV2051", "INV2052" }, All(ExtractKind.InvoiceNo, "INV2051 and INV2052"));
            Assert.Equal("INV2051, INV2052", TextExtractor.ValueOf(All(ExtractKind.InvoiceNo, "INV2051 and INV2052"), true, ExtractKind.InvoiceNo));
        }

        [Fact]
        public void IdentifiersAndContacts()
        {
            Assert.Equal("001234", First(ExtractKind.ChequeNo, "CHQ NO 001234 CLG"));
            Assert.Equal("456789", First(ExtractKind.ChequeNo, "By Cheque No.456789"));
            Assert.Equal("001234", First(ExtractKind.ChequeNo, "CHQ DEP 001234 BALA & CO"));
            Assert.Equal("998877", First(ExtractKind.ChequeNo, "CLG/RTN/998877 insufficient funds"));
            Assert.Equal("27AAPFU0939F1ZV", First(ExtractKind.Gstin, "gstin 27aapfu0939f1zv tax invoice"));
            Assert.Null(First(ExtractKind.Pan, "GSTIN 27AAPFU0939F1ZV"));                  // PAN inside a GSTIN is not a PAN
            Assert.Equal("AAPFU0939F", First(ExtractKind.Pan, "PAN: AAPFU0939F TDS"));
            Assert.Equal("HDFC0001234", First(ExtractKind.Ifsc, "IFSC HDFC0001234 Pune"));
            Assert.Equal("9876543210", First(ExtractKind.Mobile, "call +91 98765 43210 for details"));
            Assert.Null(First(ExtractKind.Mobile, "UPI/612345678901/x"));                  // part of a longer number
            Assert.Equal("accounts@asha.in", First(ExtractKind.Email, "mail Accounts@Asha.in today"));
            Assert.Equal("asha@okhdfcbank", First(ExtractKind.UpiId, "UPI/612345678901/asha@okhdfcbank/Pay"));
            Assert.Null(First(ExtractKind.UpiId, "mail accounts@asha.in"));                // an e-mail is not a UPI ID
            Assert.Equal("XXXX1234", First(ExtractKind.AccountNo, "ATM WDL A/C XXXX1234 PUNE"));
            Assert.Equal("50100123456789", First(ExtractKind.AccountNo, "Acct No: 50100123456789"));
        }

        [Fact]
        public void PaymentModes()
        {
            Assert.Equal("NEFT", First(ExtractKind.PaymentMode, "neft/utib/asha"));
            Assert.Equal("Cheque", First(ExtractKind.PaymentMode, "CHQ DEP 001234"));
            Assert.Equal("Cash", First(ExtractKind.PaymentMode, "Cash deposit"));
            Assert.Equal("Net banking", First(ExtractKind.PaymentMode, "INB/transfer"));
            Assert.Null(First(ExtractKind.PaymentMode, "Cashback offer"));
        }

        [Fact]
        public void DatesAndAmounts()
        {
            double Oct12 = new DateTime(2026, 10, 12).ToOADate();
            Assert.Equal(Oct12, First(ExtractKind.Date, "INV-2045 dt 12.10.2026"));
            Assert.Equal(Oct12, First(ExtractKind.Date, "paid on 12-Oct-26"));
            Assert.Equal(Oct12, First(ExtractKind.Date, "value date 2026-10-12"));
            Assert.Equal(Oct12, First(ExtractKind.Date, "Oct 12, 2026 settlement"));
            Assert.Equal(new DateTime(2026, 12, 25).ToOADate(), First(ExtractKind.Date, "12/25/2026"));   // month first only when it must be
            Assert.Null(First(ExtractKind.Date, "Rs 1,500.50"));
            Assert.Equal(1500.5, First(ExtractKind.Amount, "INV-2045 Rs 1,500.50 dt 12.10.2026"));
            Assert.Equal(125000.0, First(ExtractKind.Amount, "INR 1,25,000 received"));
            Assert.Equal(2000.0, First(ExtractKind.Amount, "amount 2,000.00 against 12.10.2026"));
            Assert.Null(First(ExtractKind.Amount, "INV-2045 dt 12.10.2026"));
        }

        [Fact]
        public void CustomFields()
        {
            Assert.Equal("ASHA TRADERS", First(ExtractKind.Part, "NEFT/UTIB123/ASHA TRADERS/INV-2045", "/", "3"));
            Assert.Equal("INV-2045", First(ExtractKind.Part, "NEFT/UTIB123/ASHA TRADERS/INV-2045/", "/", "-1"));
            Assert.Null(First(ExtractKind.Part, "NEFT/UTIB123", "/", "5"));
            Assert.Equal("Rent for October", First(ExtractKind.TextAfter, "CHQ 123456 Remarks: Rent for October / Pune", "Remarks"));
            Assert.Equal("Rent", First(ExtractKind.TextAfter, "Remarks - Rent for October", "Remarks", " for"));
            Assert.Equal("4521", First(ExtractKind.Pattern, "Order ORD-4521 shipped", @"ORD-(\d+)"));
            Assert.Contains("not valid", TextExtractor.Validate(new ExtractField { Kind = ExtractKind.Pattern, Name = "X", Arg1 = "(" }));
            Assert.NotNull(TextExtractor.Validate(new ExtractField { Kind = ExtractKind.Part, Name = "X", Arg1 = "/", Arg2 = "zero" }));
        }

        [Fact]
        public void ExtractsATable()
        {
            var t = new SourceTable { Name = "Bank", Headers = new[] { "Date", "Narration", "Amount" }, FirstDataRow = 2, Rows = new object[4, 3] };
            t.Rows[0, 1] = "NEFT/UTIBN52026101512345/ASHA TRADERS/INV-2045";
            t.Rows[1, 1] = "CHQ 001234 BALA & CO INV-2046";
            t.Rows[2, 1] = null;
            t.Rows[3, 1] = "Cash deposit";
            var spec = new ExtractSpec
            {
                SourceColumn = "Narration",
                Fields = { new ExtractField { Kind = ExtractKind.Reference, Name = "UTR" }, new ExtractField { Kind = ExtractKind.InvoiceNo, Name = "Invoice" }, new ExtractField { Kind = ExtractKind.Part, Name = "Party", Arg1 = "/", Arg2 = "3" } }
            };
            var r = TextExtractor.Extract(t, spec);
            Assert.Equal(3, r.RowsWithText);
            Assert.Equal(new[] { 1, 2, 1 }, r.Found);
            Assert.Equal("UTIBN52026101512345", r.Values[0, 0]);
            Assert.Equal("INV-2046", r.Values[1, 1]);
            Assert.Equal("ASHA TRADERS", r.Values[0, 2]);
            Assert.Null(r.Values[3, 0]);

            spec.Fields.Add(new ExtractField { Kind = ExtractKind.Amount, Name = "Narration" });
            Assert.Throws<UserFacingException>(() => TextExtractor.Extract(t, spec));     // same name as the text column
        }

        [Fact]
        public void SuggestsTheNarrationColumnAndFields()
        {
            var t = new SourceTable { Name = "Bank", Headers = new[] { "Txn Date", "Particulars", "Debit" }, FirstDataRow = 2, Rows = new object[2, 3] };
            t.Rows[0, 1] = "UPI/612345678901/asha@okhdfcbank";
            t.Rows[1, 1] = "NEFT/UTIBN52026101512345/BALA";
            Assert.Equal("Particulars", TextExtractor.SuggestColumn(t));
            var counts = TextExtractor.Sample(t, "Particulars", 100, out int rows);
            Assert.Equal(2, rows);
            Assert.Equal(2, counts[ExtractKind.Reference]);
            Assert.Equal(1, counts[ExtractKind.UpiId]);
            Assert.Equal(2, counts[ExtractKind.PaymentMode]);
            Assert.Equal(0, counts[ExtractKind.Gstin]);
        }
    }
}
