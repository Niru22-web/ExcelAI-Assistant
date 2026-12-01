using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelAI.Core.Models
{
    // ---- Rule-based item matching (Reconcile, one sheet) ----------------------------------------------

    /// <summary>How a rule's pattern is compared with the item/description text.</summary>
    public enum RuleMatchType { StartsWith, Contains, ExactMatch, EndsWith }

    /// <summary>One item rule, e.g. "Billing Adjustment Credit - Billing Error" | Starts With | ASA.</summary>
    public sealed class MatchRule
    {
        public string Pattern { get; set; }
        public RuleMatchType Match { get; set; } = RuleMatchType.StartsWith;
        /// <summary>Entry By value(s) the record must have (several separated by comma); empty = any.</summary>
        public string EntryBy { get; set; }
        public bool Active { get; set; } = true;

        public string MatchText => MatchName(Match);
        public string Label => $"{MatchText} \"{Pattern}\"" + (string.IsNullOrWhiteSpace(EntryBy) ? string.Empty : $" / {EntryBy}");

        public static string MatchName(RuleMatchType m) => m switch
        {
            RuleMatchType.Contains => "Contains",
            RuleMatchType.ExactMatch => "Exact Match",
            RuleMatchType.EndsWith => "Ends With",
            _ => "Starts With"
        };

        public static RuleMatchType ParseMatch(string s)
        {
            var t = (s ?? string.Empty).Replace(" ", string.Empty).Trim().ToLowerInvariant();
            return t switch
            {
                "contains" => RuleMatchType.Contains,
                "exactmatch" or "exact" or "equals" or "is" => RuleMatchType.ExactMatch,
                "endswith" or "ends" => RuleMatchType.EndsWith,
                _ => RuleMatchType.StartsWith
            };
        }
    }

    /// <summary>What to pick from the source sheet and where it goes.</summary>
    public sealed class RuleRecoSpec
    {
        public string SourceName { get; set; }
        /// <summary>The Description/Item column the rules look at.</summary>
        public string ItemColumn { get; set; }
        /// <summary>Optional column holding who made the entry; when set, a rule's Entry By must match it. When null the rule's Entry By is written as a tag.</summary>
        public string EntryByColumn { get; set; }
        public List<MatchRule> Rules { get; set; } = new List<MatchRule>();
        /// <summary>Columns that identify a transaction (e.g. Txn ID). Empty = the whole row.</summary>
        public List<string> KeyColumns { get; set; } = new List<string>();
        /// <summary>Sheet that collects the matched records (created on the first run, appended to afterwards).</summary>
        public string TargetSheet { get; set; } = "Reco";
        /// <summary>Records the user deleted from the target sheet are not added again.</summary>
        public bool SkipRemoved { get; set; } = true;
        /// <summary>Without key columns: identical rows count as separate transactions (else the repeats are skipped).</summary>
        public bool KeepIdenticalRows { get; set; }
    }

    /// <summary>The current target sheet (if any) and the record log kept in the workbook.</summary>
    public sealed class RecoTargetState
    {
        public bool Exists { get; set; }
        /// <summary>The table already on the target sheet (null when the sheet is new or empty).</summary>
        public SourceTable Table { get; set; }
        /// <summary>Fingerprints of every record added to this target before (including ones the user removed since).</summary>
        public HashSet<string> Logged { get; set; } = new HashSet<string>(StringComparer.Ordinal);
    }

    public sealed class RuleRecoMatch
    {
        /// <summary>0-based row in the source table.</summary>
        public int Row { get; set; }
        public int SheetRow { get; set; }
        public int RuleIndex { get; set; }
        public string Fingerprint { get; set; }
        public RuleRecoState State { get; set; }
    }

    public enum RuleRecoState { New, AlreadyInTarget, RemovedBefore, DuplicateInSource }

    public sealed class RuleRecoResult
    {
        public RuleRecoSpec Spec { get; set; }
        public SourceTable Source { get; set; }
        public RecoTargetState Target { get; set; }
        public int Scanned { get; set; }
        public List<RuleRecoMatch> Matches { get; } = new List<RuleRecoMatch>();
        public IEnumerable<RuleRecoMatch> NewRecords => Matches.Where(m => m.State == RuleRecoState.New);
        public int NewCount => Matches.Count(m => m.State == RuleRecoState.New);
        public int Count(RuleRecoState s) => Matches.Count(m => m.State == s);
        /// <summary>Per rule (same order as Spec.Rules): records matched and records that are new.</summary>
        public int[] RuleMatched { get; set; }
        public int[] RuleNew { get; set; }
        /// <summary>Headers of the target sheet after the run (existing ones first, then the added ones).</summary>
        public List<string> OutputHeaders { get; } = new List<string>();
        public List<string> OutputFormats { get; } = new List<string>();
        /// <summary>One value array per new record, in OutputHeaders order.</summary>
        public List<object[]> OutputRows { get; } = new List<object[]>();
        public List<string> Warnings { get; } = new List<string>();
    }

    // ---- Column split -----------------------------------------------------------------------------------

    public enum SplitTarget { Sheets, Files }

    public sealed class SplitSpec
    {
        public string Column { get; set; }
        public bool IncludeBlanks { get; set; } = true;
        /// <summary>Group keys (see <see cref="SplitGroup.Key"/>) to split; null or empty = every value.</summary>
        public HashSet<string> Values { get; set; }
        /// <summary>Worksheet rows to leave out (rows hidden by a filter, when only visible rows are split).</summary>
        public HashSet<int> ExcludedSheetRows { get; set; }
        public SplitTarget Target { get; set; } = SplitTarget.Sheets;
        public string NamePrefix { get; set; }
        public string Folder { get; set; }
        public bool Zip { get; set; }
        public bool KeepFilesAfterZip { get; set; } = true;
    }

    public sealed class SplitGroup
    {
        /// <summary>The value as shown (first spelling seen).</summary>
        public string Value { get; set; }
        /// <summary>Normalised value (trimmed, case-insensitive) that defines the group.</summary>
        public string Key { get; set; }
        public bool IsBlank { get; set; }
        public List<int> Rows { get; } = new List<int>();
        public string SheetName { get; set; }
        public string FileName { get; set; }
    }

    public sealed class SplitPlan
    {
        public SourceTable Source { get; set; }
        public SplitSpec Spec { get; set; }
        public int ColumnIndex { get; set; }
        public List<SplitGroup> Groups { get; } = new List<SplitGroup>();
        public int TotalRows { get; set; }
        public int BlankRows { get; set; }
        public int FilteredOut { get; set; }
        public int RecordCount => Groups.Sum(g => g.Rows.Count);
        public List<string> Warnings { get; } = new List<string>();
    }

    /// <summary>Writes the groups of a split one at a time (so the caller can report progress and cancel).</summary>
    public interface ISplitWriter : IDisposable
    {
        /// <summary>Writes one group; returns the sheet name or file path created.</summary>
        string Write(SplitGroup group, string filePath);
        List<string> Warnings { get; }
    }

    // ---- Auto formatting ------------------------------------------------------------------------------

    public enum BorderOption { All, Outside, Inside, Header }

    public enum FormatScope { Selection, Sheet }

    public sealed class AutoFormatOptions
    {
        public FormatScope Scope { get; set; } = FormatScope.Selection;
        public bool ColumnWidth { get; set; } = true;
        /// <summary>Widest a column may become (Excel character units).</summary>
        public double MaxColumnWidth { get; set; } = 60;
        /// <summary>Columns cut at the maximum width get wrapped text, so nothing is hidden.</summary>
        public bool WrapCappedColumns { get; set; } = true;
        public bool RowHeight { get; set; } = true;
        public bool Borders { get; set; } = true;
        public BorderOption BorderStyle { get; set; } = BorderOption.All;
    }
}
