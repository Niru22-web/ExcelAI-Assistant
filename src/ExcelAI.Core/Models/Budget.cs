using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>How the budget sheet holds its amounts.</summary>
    public enum BudgetLayout
    {
        /// <summary>One budget amount per row (for the whole period).</summary>
        SingleColumn,
        /// <summary>One column per month (Apr, May ... or Apr-26, 2026-05 ...).</summary>
        MonthColumns,
        /// <summary>A month/date column and an amount column (one row per group and month).</summary>
        MonthRows
    }

    public enum BudgetNature { Expense, Income }

    public sealed class BudgetSpec
    {
        public string ActualName { get; set; } = "Actual";
        public string BudgetName { get; set; } = "Budget";
        /// <summary>Group columns paired between the sheets (A = actual sheet, B = budget sheet), e.g. Account head, Center.</summary>
        public List<ColumnPair> Groups { get; set; } = new List<ColumnPair>();
        public string ActualAmount { get; set; }
        /// <summary>Optional: date of each actual transaction (needed for a period and month-wise figures).</summary>
        public string ActualDate { get; set; }
        public BudgetLayout Layout { get; set; } = BudgetLayout.SingleColumn;
        /// <summary>SingleColumn / MonthRows: the budget amount column.</summary>
        public string BudgetAmount { get; set; }
        /// <summary>MonthRows: the month or date column of the budget.</summary>
        public string BudgetMonth { get; set; }
        /// <summary>MonthColumns: the month columns of the budget (empty = every column that looks like a month).</summary>
        public List<string> MonthColumns { get; set; } = new List<string>();
        /// <summary>Period as yyyymm (inclusive); 0 = no limit.</summary>
        public int FromMonth { get; set; }
        public int ToMonth { get; set; }
        public BudgetNature Nature { get; set; } = BudgetNature.Expense;
        /// <summary>Within this percentage of the budget the line is "On track".</summary>
        public double ThresholdPercent { get; set; } = 5;
    }

    public sealed class BudgetLine
    {
        public string[] Keys { get; set; }
        public string Label => string.Join(" / ", Keys);
        public double Budget { get; set; }
        public double Actual { get; set; }
        public double Variance => Actual - Budget;
        /// <summary>Variance as a share of the budget; null without a budget.</summary>
        public double? VariancePercent => Budget == 0 ? (double?)null : Variance / System.Math.Abs(Budget);
        public double? Utilisation => Budget == 0 ? (double?)null : Actual / Budget;
        public string Status { get; set; }
        /// <summary>Over budget (expense) or below target (income), beyond the threshold.</summary>
        public bool Unfavourable { get; set; }
        /// <summary>yyyymm (or 0..12 for month-only budgets) → amounts.</summary>
        public Dictionary<int, double> BudgetByMonth { get; } = new Dictionary<int, double>();
        public Dictionary<int, double> ActualByMonth { get; } = new Dictionary<int, double>();
    }

    public sealed class BudgetMonthLine
    {
        public int Month { get; set; }
        public string Label { get; set; }
        public double Budget { get; set; }
        public double Actual { get; set; }
        public double Variance => Actual - Budget;
    }

    public sealed class BudgetResult
    {
        public BudgetSpec Spec { get; set; }
        public List<BudgetLine> Lines { get; } = new List<BudgetLine>();
        public List<BudgetMonthLine> Months { get; } = new List<BudgetMonthLine>();
        public double TotalBudget { get; set; }
        public double TotalActual { get; set; }
        public double TotalVariance => TotalActual - TotalBudget;
        public string PeriodText { get; set; }
        public bool HasMonths => Months.Count > 0;
        public List<string> Warnings { get; } = new List<string>();
    }
}
