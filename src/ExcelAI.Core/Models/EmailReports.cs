using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    public enum EmailOutput { OutlookDrafts, OutlookOpen, OutlookSend, EmlFiles }

    /// <summary>One email per value of a column (e.g. per Center), each with its own rows.</summary>
    public sealed class EmailSpec
    {
        public string SplitColumn { get; set; }
        /// <summary>Group keys to send (null = all).</summary>
        public HashSet<string> Values { get; set; }
        /// <summary>Recipients from an email column of the data sheet...</summary>
        public string EmailColumn { get; set; }
        /// <summary>...or from a recipients sheet: key (same values as the split column), email, optional CC and name.</summary>
        public string RecipientKeyColumn { get; set; }
        public string RecipientEmailColumn { get; set; }
        public string RecipientCcColumn { get; set; }
        public string RecipientNameColumn { get; set; }
        public string Subject { get; set; } = "{Value} report - {Month}";
        public string Body { get; set; } = "Dear {Name},\n\nPlease find attached the {Value} report for {Month} ({Rows} records, total {Total}).\n\nRegards";
        /// <summary>Column summed for {Total}.</summary>
        public string AmountColumn { get; set; }
        public bool AttachExcel { get; set; } = true;
        /// <summary>Also show the rows in the email (first 50) as a table.</summary>
        public bool TableInBody { get; set; }
        public EmailOutput Output { get; set; } = EmailOutput.OutlookDrafts;
        public string Folder { get; set; }
        /// <summary>.eml files only: the From address (Outlook uses its own account).</summary>
        public string From { get; set; }
    }

    public sealed class EmailItem
    {
        public string Key { get; set; }
        public string Value { get; set; }
        public List<int> Rows { get; } = new List<int>();
        public string To { get; set; }
        public string Cc { get; set; }
        public string Name { get; set; }
        public string Subject { get; set; }
        public string Body { get; set; }
        public double? Total { get; set; }
        /// <summary>Why this email cannot be made (no or invalid address); null when fine.</summary>
        public string Problem { get; set; }
    }

    public sealed class EmailPlan
    {
        public EmailSpec Spec { get; set; }
        public SourceTable Source { get; set; }
        public List<EmailItem> Items { get; } = new List<EmailItem>();
        public List<string> Warnings { get; } = new List<string>();
    }
}
