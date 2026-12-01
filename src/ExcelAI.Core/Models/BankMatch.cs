using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>The columns of one sheet for amount-and-date matching (a bank statement or a ledger).</summary>
    public sealed class BankSide
    {
        public string DateColumn { get; set; }
        /// <summary>One signed amount column; or leave empty and use Debit / Credit.</summary>
        public string AmountColumn { get; set; }
        public string DebitColumn { get; set; }
        public string CreditColumn { get; set; }
        /// <summary>Optional reference (UTR, cheque no., RRN) matched first.</summary>
        public string RefColumn { get; set; }
        /// <summary>Optional narration / description: shown, and searched for the other side's reference.</summary>
        public string TextColumn { get; set; }
        public bool UsesDebitCredit => !string.IsNullOrWhiteSpace(DebitColumn) || !string.IsNullOrWhiteSpace(CreditColumn);
    }

    public sealed class BankMatchSpec
    {
        public string NameA { get; set; } = "A";
        public string NameB { get; set; } = "B";
        public BankSide A { get; set; } = new BankSide();
        public BankSide B { get; set; } = new BankSide();
        /// <summary>Same: A = B; Opposite: A = -B (bank credit = ledger debit); IgnoreSign: |A| = |B|.</summary>
        public ReconSignMode Signs { get; set; } = ReconSignMode.Same;
        /// <summary>Entries up to this many days apart can match.</summary>
        public int DateWindow { get; set; } = 3;
        public double Tolerance { get; set; } = 0.01;
        /// <summary>1 = one-to-one only; 2-4 = one entry may match up to this many entries of the other sheet with the same total.</summary>
        public int MaxGroup { get; set; } = 3;
        public bool UseReferences { get; set; } = true;
    }

    public enum BankMatchRule { None, Reference, SameDate, NearDate, Split, AmountDiffers }

    public sealed class BankEntry
    {
        public bool IsA { get; set; }
        /// <summary>0-based row of the source table.</summary>
        public int Index { get; set; }
        public int SheetRow { get; set; }
        /// <summary>Whole-day date serial; null when the row has no valid date.</summary>
        public double? Date { get; set; }
        /// <summary>The amount as on the sheet (Amount, or Credit - Debit).</summary>
        public double Amount { get; set; }
        /// <summary>The amount used for matching (B is turned around for Opposite, both are absolute for IgnoreSign).</summary>
        public double Key { get; set; }
        public string Ref { get; set; }
        public string Text { get; set; }
        public object RefDisplay { get; set; }
        public int MatchId { get; set; }
        public BankMatchRule Rule { get; set; }
        public int? DayDiff { get; set; }
        public bool Matched => Rule != BankMatchRule.None;
    }

    public sealed class BankMatchResult
    {
        public BankMatchSpec Spec { get; set; }
        public List<BankEntry> A { get; } = new List<BankEntry>();
        public List<BankEntry> B { get; } = new List<BankEntry>();
        public int RowsSkippedA { get; set; }
        public int RowsSkippedB { get; set; }
        public int Matches { get; set; }
        public List<string> Warnings { get; } = new List<string>();

        public IEnumerable<BankEntry> All { get { foreach (var e in A) yield return e; foreach (var e in B) yield return e; } }
    }
}
