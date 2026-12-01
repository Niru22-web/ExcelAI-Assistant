using System.Collections.Generic;
using System.Linq;

namespace ExcelAI.Core.Models
{
    /// <summary>Outcome of one reconciled record.</summary>
    public enum ReconStatus { Mismatched, OnlyInA, OnlyInB, Matched }

    /// <summary>How the signs of the numbers in sheet B relate to sheet A.</summary>
    public enum ReconSignMode
    {
        /// <summary>A must equal B; difference = A - B.</summary>
        Same,
        /// <summary>B carries the opposite sign (debit/credit, refund/adjustment); A + B must be 0; difference = A + B.</summary>
        Opposite,
        /// <summary>Only the size matters: |A| must equal |B|; difference = |A| - |B|.</summary>
        IgnoreSign
    }

    /// <summary>A column of sheet A paired with a column of sheet B.</summary>
    public sealed class ColumnPair
    {
        public ColumnPair() { }
        public ColumnPair(string a, string b) { A = a; B = b ?? a; }
        public string A { get; set; }
        public string B { get; set; }
        public string Label => string.Equals(A, B, System.StringComparison.OrdinalIgnoreCase) ? A : $"{A} / {B}";
        public override string ToString() => Label;
    }

    /// <summary>What goes on the output sheet.</summary>
    public sealed class ReconOutput
    {
        public bool RecordSummary { get; set; } = true;
        public bool ColumnSummary { get; set; } = true;
        public bool GroupSummary { get; set; } = true;
        /// <summary>Statuses listed in the record details (all by default).</summary>
        public HashSet<ReconStatus> DetailStatuses { get; set; } = new HashSet<ReconStatus> { ReconStatus.Mismatched, ReconStatus.OnlyInA, ReconStatus.OnlyInB, ReconStatus.Matched };
        public bool Details => DetailStatuses.Count > 0;
    }

    /// <summary>What to reconcile: two tables, the key columns that identify a record, and the columns to compare.</summary>
    public sealed class ReconSpec
    {
        public string NameA { get; set; } = "A";
        public string NameB { get; set; } = "B";
        /// <summary>Columns that together identify a record (for example Invoice No, or Center + Date).</summary>
        public List<ColumnPair> Keys { get; set; } = new List<ColumnPair>();
        /// <summary>Columns whose values are compared for records found in both tables.</summary>
        public List<ColumnPair> Compare { get; set; } = new List<ColumnPair>();
        /// <summary>Columns only shown next to each record (e.g. Description), not compared. B may be null (A only).</summary>
        public List<ColumnPair> Show { get; set; } = new List<ColumnPair>();
        /// <summary>Optional column for a group/description-wise summary, e.g. Center or Description.</summary>
        public ColumnPair GroupBy { get; set; }
        /// <summary>Optional item filter: only records whose value in this column is one of <see cref="FilterValues"/> are reconciled.</summary>
        public ColumnPair FilterColumn { get; set; }
        public List<string> FilterValues { get; set; } = new List<string>();
        public bool IsFiltered => FilterColumn != null && FilterValues != null && FilterValues.Count > 0;
        /// <summary>Numbers whose absolute difference is at most this are treated as equal.</summary>
        public double Tolerance { get; set; } = 0.01;
        public ReconSignMode Signs { get; set; } = ReconSignMode.Same;
        public bool IgnoreCase { get; set; } = true;
        public bool TrimSpaces { get; set; } = true;
        /// <summary>"00123" and 123 count as the same key/value.</summary>
        public bool NumbersStoredAsText { get; set; } = true;
        /// <summary>In numeric columns a blank cell counts as 0.</summary>
        public bool BlankAsZero { get; set; } = true;
        /// <summary>Dates are compared by calendar day (times ignored).</summary>
        public bool DatesByDay { get; set; } = true;
        public ReconOutput Output { get; set; } = new ReconOutput();

        public string DifferenceFormula => Signs switch
        {
            ReconSignMode.Opposite => "A + B (opposite signs)",
            ReconSignMode.IgnoreSign => "|A| - |B| (signs ignored)",
            _ => "A - B"
        };
    }

    public sealed class ReconRow
    {
        public ReconStatus Status { get; set; }
        /// <summary>Key values as found in A (or in B for records only in B).</summary>
        public object[] Keys { get; set; }
        /// <summary>Per compared column: value in A and B (null when the record is missing on that side).</summary>
        public object[] ValuesA { get; set; }
        public object[] ValuesB { get; set; }
        /// <summary>Per compared column: true when the values differ (only for records in both tables).</summary>
        public bool[] Differs { get; set; }
        /// <summary>Per compared column: the difference (see <see cref="ReconSpec.DifferenceFormula"/>) for numeric columns, else null.</summary>
        public double?[] Differences { get; set; }
        /// <summary>Per shown column: value in A and B.</summary>
        public object[] ShowA { get; set; }
        public object[] ShowB { get; set; }
        /// <summary>Group/description value of the record (from A, or from B for records only in B).</summary>
        public string Group { get; set; }
        /// <summary>Worksheet rows (0 when the record is not in that table).</summary>
        public int RowA { get; set; }
        public int RowB { get; set; }
        public int DifferenceCount => Differs?.Count(d => d) ?? 0;
    }

    /// <summary>Column-wise reconciliation result.</summary>
    public sealed class ReconColumnSummary
    {
        public ColumnPair Column { get; set; }
        public bool Numeric { get; set; }
        public bool IsDate { get; set; }
        public string TypeName => Numeric ? "Number" : IsDate ? "Date" : "Text";
        /// <summary>Number formats of the column in A and in B (used on the output sheet).</summary>
        public string NumberFormat { get; set; }
        public string NumberFormatB { get; set; }
        /// <summary>Records present in both tables.</summary>
        public int Compared { get; set; }
        public int Matched { get; set; }
        public int Mismatched { get; set; }
        /// <summary>Totals over every row of each table (numeric columns).</summary>
        public double TotalA { get; set; }
        public double TotalB { get; set; }
        /// <summary>Difference of the totals, using the sign rule.</summary>
        public double Difference { get; set; }
        /// <summary>Sum of the record differences over the records present in both tables.</summary>
        public double MatchedRecordsDifference { get; set; }
    }

    /// <summary>Group/description-wise result (one row per group value).</summary>
    public sealed class ReconGroupSummary
    {
        public string Group { get; set; }
        public int RowsA { get; set; }
        public int RowsB { get; set; }
        public int Matched { get; set; }
        public int Mismatched { get; set; }
        public int OnlyInA { get; set; }
        public int OnlyInB { get; set; }
        /// <summary>Per numeric compared column (same order as <see cref="ReconResult.NumericColumns"/>).</summary>
        public double[] TotalsA { get; set; }
        public double[] TotalsB { get; set; }
        public double[] Differences { get; set; }
    }

    public sealed class ReconResult
    {
        public ReconSpec Spec { get; set; }
        /// <summary>Number formats of the key columns in A, and of the shown columns in A and B.</summary>
        public string[] KeyFormats { get; set; }
        public string[] ShowFormatsA { get; set; }
        public string[] ShowFormatsB { get; set; }
        public int RowsA { get; set; }
        public int RowsB { get; set; }
        public List<ReconRow> Rows { get; } = new List<ReconRow>();
        public List<ReconColumnSummary> Columns { get; } = new List<ReconColumnSummary>();
        /// <summary>Indexes into Spec.Compare of the numeric columns (used by the group summary).</summary>
        public List<int> NumericColumns { get; } = new List<int>();
        public List<ReconGroupSummary> Groups { get; } = new List<ReconGroupSummary>();
        public List<string> Warnings { get; } = new List<string>();

        public int Count(ReconStatus s) => Rows.Count(r => r.Status == s);
        public int Matched => Count(ReconStatus.Matched);
        public int Mismatched => Count(ReconStatus.Mismatched);
        public int OnlyInA => Count(ReconStatus.OnlyInA);
        public int OnlyInB => Count(ReconStatus.OnlyInB);
        public bool FullyReconciled => Rows.All(r => r.Status == ReconStatus.Matched);
    }
}
