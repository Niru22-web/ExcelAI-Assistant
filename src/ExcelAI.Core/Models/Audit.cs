using System;
using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>One recorded change: who changed which cell, when, from what to what.</summary>
    public sealed class AuditEntry
    {
        public DateTime Time { get; set; }
        public string User { get; set; }
        public string Sheet { get; set; }
        public string Cell { get; set; }
        public string OldValue { get; set; }
        public string NewValue { get; set; }
        public string Note { get; set; }
    }

    public sealed class AuditStatus
    {
        public string Workbook { get; set; }
        public bool HasWorkbook { get; set; }
        public bool Tracking { get; set; }
        public int Total { get; set; }
        /// <summary>Changes kept in memory, written to the log when the workbook is saved (so Undo keeps working).</summary>
        public int Pending { get; set; }
        /// <summary>The latest entries, newest first.</summary>
        public List<AuditEntry> Entries { get; } = new List<AuditEntry>();
    }
}
