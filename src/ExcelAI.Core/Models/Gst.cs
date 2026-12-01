using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>The columns of one side of a GST reconciliation (purchase register or GSTR-2B).</summary>
    public sealed class GstSide
    {
        public string Gstin { get; set; }
        public string Supplier { get; set; }
        public string InvoiceNo { get; set; }
        public string InvoiceDate { get; set; }
        public string Taxable { get; set; }
        public string Igst { get; set; }
        public string Cgst { get; set; }
        public string Sgst { get; set; }
        public string Cess { get; set; }
    }

    public sealed class GstSpec
    {
        public string NameA { get; set; } = "Books";
        public string NameB { get; set; } = "GSTR-2B";
        public GstSide A { get; set; } = new GstSide();
        public GstSide B { get; set; } = new GstSide();
        /// <summary>Amounts within this many rupees are equal (GST returns round to the rupee).</summary>
        public double Tolerance { get; set; } = 1.0;
        /// <summary>Invoice numbers that differ only in prefix, year or symbols ("INV/2045/26-27" = "2045") match.</summary>
        public bool LenientInvoiceNo { get; set; } = true;
        /// <summary>Same GSTIN, same date and same taxable value match even when the invoice numbers differ.</summary>
        public bool MatchOnAmount { get; set; } = true;
        /// <summary>A different invoice date makes the record mismatched.</summary>
        public bool CompareDates { get; set; } = true;
    }

    public enum GstStatus { Matched, Mismatched, OnlyInA, OnlyInB }

    /// <summary>How the two records were paired.</summary>
    public enum GstMatchRule { None, Exact, InvoiceFormat, Amount }

    public sealed class GstInvoice
    {
        public int Index { get; set; }
        public int SheetRow { get; set; }
        public string Gstin { get; set; }
        public string GstinRaw { get; set; }
        public bool GstinValid { get; set; }
        public string Supplier { get; set; }
        public string InvoiceNo { get; set; }
        public string InvoiceKey { get; set; }
        public string InvoiceCore { get; set; }
        public double? Date { get; set; }
        public double Taxable { get; set; }
        public double? Igst { get; set; }
        public double? Cgst { get; set; }
        public double? Sgst { get; set; }
        public double? Cess { get; set; }
        public double Tax => (Igst ?? 0) + (Cgst ?? 0) + (Sgst ?? 0) + (Cess ?? 0);
    }

    public sealed class GstRecord
    {
        public GstStatus Status { get; set; }
        public GstMatchRule Rule { get; set; }
        public GstInvoice A { get; set; }
        public GstInvoice B { get; set; }
        /// <summary>Why a pair is mismatched, e.g. "Taxable value", "CGST", "Invoice date".</summary>
        public List<string> Reasons { get; } = new List<string>();
        public string Gstin => A?.Gstin ?? B?.Gstin;
        public string Supplier => !string.IsNullOrWhiteSpace(A?.Supplier) ? A.Supplier : B?.Supplier;
        public double TaxDifference => (A?.Tax ?? 0) - (B?.Tax ?? 0);
    }

    public sealed class GstSupplierLine
    {
        public string Gstin { get; set; }
        public string Supplier { get; set; }
        public int InA { get; set; }
        public int InB { get; set; }
        public int Matched { get; set; }
        public int Mismatched { get; set; }
        public int OnlyInA { get; set; }
        public int OnlyInB { get; set; }
        public double TaxA { get; set; }
        public double TaxB { get; set; }
        public double Difference => TaxA - TaxB;
    }

    public sealed class GstResult
    {
        public GstSpec Spec { get; set; }
        public List<GstRecord> Records { get; } = new List<GstRecord>();
        public List<GstSupplierLine> Suppliers { get; } = new List<GstSupplierLine>();
        public int SkippedA { get; set; }
        public int SkippedB { get; set; }
        /// <summary>Tax components mapped on both sides (others are not compared).</summary>
        public List<string> Compared { get; } = new List<string>();
        public List<string> Warnings { get; } = new List<string>();
    }
}
