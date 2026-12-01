using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>What a field takes out of a description / narration text.</summary>
    public enum ExtractKind
    {
        InvoiceNo, Reference, ChequeNo, Pan, Gstin, Mobile, Email, Date, Amount, PaymentMode, UpiId, Ifsc, AccountNo,
        /// <summary>Text after a keyword, up to a stop text (or the next / | , ; separator).</summary>
        TextAfter,
        /// <summary>The n-th part when the text is split by a separator (e.g. part 3 of "NEFT/UTR/NAME/...").</summary>
        Part,
        /// <summary>A regular expression typed by the user (the first group, or the whole match). Data, never code.</summary>
        Pattern
    }

    public sealed class ExtractField
    {
        public ExtractKind Kind { get; set; }
        /// <summary>Header of the output column.</summary>
        public string Name { get; set; }
        /// <summary>Number format of the output column (null = by kind).</summary>
        public string NumberFormat { get; set; }
        /// <summary>The values are formulas ("=...") to write as such.</summary>
        public bool IsFormula { get; set; }
        /// <summary>TextAfter: the keyword; Part: the separator; Pattern: the regular expression.</summary>
        public string Arg1 { get; set; }
        /// <summary>TextAfter: where the value ends (blank = next separator); Part: the part number (1 = first, -1 = last).</summary>
        public string Arg2 { get; set; }
    }

    public enum ExtractTarget { Columns, NewSheet }

    public sealed class ExtractSpec
    {
        public string SourceColumn { get; set; }
        public List<ExtractField> Fields { get; set; } = new List<ExtractField>();
        /// <summary>All matches joined with ", " instead of the first one.</summary>
        public bool AllMatches { get; set; }
        public ExtractTarget Target { get; set; } = ExtractTarget.Columns;
        /// <summary>Worksheet rows to leave empty (hidden by a filter).</summary>
        public HashSet<int> ExcludedSheetRows { get; set; }
        /// <summary>Columns: output headers that already exist in the table may be replaced (the user confirmed).</summary>
        public bool ReplaceExisting { get; set; }
    }

    public sealed class ExtractResult
    {
        public ExtractSpec Spec { get; set; }
        public SourceTable Source { get; set; }
        public List<ExtractField> Fields { get; set; }
        /// <summary>[row, field]: string, double (amount) or date serial (Date); null when not found.</summary>
        public object[,] Values { get; set; }
        public int[] Found { get; set; }
        public int RowsWithText { get; set; }
        public int RowsSkipped { get; set; }
        public List<string> Warnings { get; } = new List<string>();
    }
}
