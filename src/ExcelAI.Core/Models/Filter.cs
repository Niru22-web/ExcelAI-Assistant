using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    public enum FilterOp
    {
        Equals, NotEquals, Contains, NotContains, StartsWith, EndsWith, OneOf, NotOneOf,
        Greater, GreaterOrEqual, Less, LessOrEqual, Between, IsBlank, NotBlank
    }

    public sealed class FilterCondition
    {
        public string Column { get; set; }
        public FilterOp Op { get; set; }
        public string Value { get; set; }
        /// <summary>Upper bound for Between.</summary>
        public string Value2 { get; set; }
    }

    public enum FilterTarget { NewSheet, FlagColumn }

    public sealed class FilterSpec
    {
        public List<FilterCondition> Conditions { get; set; } = new List<FilterCondition>();
        /// <summary>True: every condition must hold (AND); false: any one is enough (OR).</summary>
        public bool MatchAll { get; set; } = true;
        public FilterTarget Target { get; set; } = FilterTarget.NewSheet;
        /// <summary>FlagColumn: header of the Yes/No column.</summary>
        public string FlagName { get; set; } = "Matches filter";
        /// <summary>FlagColumn: a same-named column may be replaced (the user confirmed).</summary>
        public bool ReplaceExisting { get; set; }
        /// <summary>Worksheet rows to leave out (hidden by an Excel filter).</summary>
        public HashSet<int> ExcludedSheetRows { get; set; }
    }

    public sealed class FilterResult
    {
        public FilterSpec Spec { get; set; }
        public SourceTable Source { get; set; }
        /// <summary>0-based source rows that match, in sheet order.</summary>
        public List<int> Rows { get; } = new List<int>();
        /// <summary>Rows each condition matches on its own.</summary>
        public int[] PerCondition { get; set; }
        public int RowsChecked { get; set; }
        public string Description { get; set; }
        public List<string> Warnings { get; } = new List<string>();
    }
}
