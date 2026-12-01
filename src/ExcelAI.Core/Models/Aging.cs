using System;
using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>What the date column holds: the due date itself, or the invoice/transaction date (due = date + credit days).</summary>
    public enum AgingBasis { DueDate, DocumentDate }

    /// <summary>Settings of an aging analysis (receivables, payables, pending items).</summary>
    public sealed class AgingSpec
    {
        public string DateColumn { get; set; }
        public AgingBasis Basis { get; set; } = AgingBasis.DueDate;
        /// <summary>Credit period added to a document date to get the due date (ignored for DueDate).</summary>
        public int CreditDays { get; set; }
        /// <summary>Optional amount/balance column totalled per bucket.</summary>
        public string AmountColumn { get; set; }
        /// <summary>Optional party/center/customer column for the group-wise aging table.</summary>
        public string GroupColumn { get; set; }
        /// <summary>Optional status column; only rows whose (normalized) status is in <see cref="IncludeStatuses"/> are aged.</summary>
        public string StatusColumn { get; set; }
        public HashSet<string> IncludeStatuses { get; set; }
        /// <summary>Upper bounds of the day buckets, e.g. 30, 60, 90, 180 → 0-30, 31-60, 61-90, 91-180, Over 180.</summary>
        public List<int> Bounds { get; set; } = new List<int> { 30, 60, 90, 180 };
        public DateTime AsOf { get; set; } = DateTime.Today;
        /// <summary>Rows with a zero or blank amount (e.g. fully paid balances) are left out.</summary>
        public bool SkipZeroAmounts { get; set; }
        /// <summary>Worksheet rows to leave out (hidden by a filter).</summary>
        public HashSet<int> ExcludedSheetRows { get; set; }
    }

    public sealed class AgingBucket
    {
        public string Label { get; set; }
        /// <summary>Smallest number of days in the bucket (null = no lower limit, i.e. "Not due").</summary>
        public int? MinDays { get; set; }
        /// <summary>Largest number of days in the bucket (null = no upper limit).</summary>
        public int? MaxDays { get; set; }
        public int Records { get; set; }
        public double Amount { get; set; }
    }

    public sealed class AgingGroup
    {
        public string Name { get; set; }
        public int[] Counts { get; set; }
        public double[] Amounts { get; set; }
        public int Records { get; set; }
        public double Total { get; set; }
        public int MaxDays { get; set; }
    }

    public sealed class AgingRow
    {
        /// <summary>0-based row in the source table.</summary>
        public int Index { get; set; }
        public double? DueSerial { get; set; }
        /// <summary>Days past the due date (negative = not due yet); null when the date is missing or invalid.</summary>
        public int? Days { get; set; }
        /// <summary>Index in <see cref="AgingResult.Buckets"/>; -1 = no valid date.</summary>
        public int Bucket { get; set; } = -1;
        public double? Amount { get; set; }
    }

    public sealed class AgingResult
    {
        public AgingSpec Spec { get; set; }
        public SourceTable Source { get; set; }
        public List<AgingBucket> Buckets { get; } = new List<AgingBucket>();
        public List<AgingGroup> Groups { get; } = new List<AgingGroup>();
        public List<AgingRow> Rows { get; } = new List<AgingRow>();
        public int RowsRead { get; set; }
        public int FilteredOut { get; set; }
        public int NoDate { get; set; }
        public double NoDateAmount { get; set; }
        public int Records { get; set; }
        public double TotalAmount { get; set; }
        public int OverdueRecords { get; set; }
        public double OverdueAmount { get; set; }
        public double AverageDaysOverdue { get; set; }
        public int MaxDays { get; set; }
        public bool HasAmount => Spec?.AmountColumn != null;
        public List<string> Warnings { get; } = new List<string>();

        public string BucketLabel(int bucket) => bucket >= 0 && bucket < Buckets.Count ? Buckets[bucket].Label : NoDateLabel;
        public const string NoDateLabel = "No date";
    }
}
