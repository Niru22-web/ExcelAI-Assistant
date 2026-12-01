using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelAI.Core.Models
{
    public enum ReportKind
    {
        FinancialMis, MonthlyMis, CategoryPerformance, RevenueExpense, BillingPending,
        EmployeeProductivity, Reconciliation, TransactionSummary, Variance, TopBottom
    }

    /// <summary>
    /// What to build, expressed only in terms of column names. A recommendation rule creates it from the
    /// profile; the report builder turns it into a <see cref="ReportDocument"/> using the dataset itself.
    /// </summary>
    public sealed class ReportRequest
    {
        public ReportKind Kind { get; set; }
        public string Title { get; set; }
        public string Category { get; set; }
        public string Category2 { get; set; }
        public List<string> Measures { get; set; } = new List<string>();
        public string Date { get; set; }
        public string Status { get; set; }
        public string Identifier { get; set; }
        /// <summary>Status values that mean pending/outstanding (billing pending report).</summary>
        public List<string> PendingValues { get; set; } = new List<string>();
        public List<string> RefundValues { get; set; } = new List<string>();
        public List<string> VoidValues { get; set; } = new List<string>();
        /// <summary>Type column values that mean income / expense (revenue and expense report).</summary>
        public string TypeColumn { get; set; }
        public List<string> IncomeValues { get; set; } = new List<string>();
        public List<string> ExpenseValues { get; set; } = new List<string>();
        public int TopN { get; set; } = 10;

        public ReportRequest Clone()
        {
            var c = (ReportRequest)MemberwiseClone();
            c.Measures = new List<string>(Measures);
            c.PendingValues = new List<string>(PendingValues);
            c.RefundValues = new List<string>(RefundValues);
            c.VoidValues = new List<string>(VoidValues);
            c.IncomeValues = new List<string>(IncomeValues);
            c.ExpenseValues = new List<string>(ExpenseValues);
            return c;
        }
    }

    public enum CellFormat { Text, Integer, Number, Percent, Month, Date }

    public sealed class ReportColumn
    {
        public ReportColumn(string header, CellFormat format, object headerValue = null)
        {
            Header = header; Format = format; HeaderValue = headerValue;
        }
        public string Header { get; }
        public CellFormat Format { get; }
        /// <summary>Value written in the header cell when it is not the header text (e.g. a month as a date serial).</summary>
        public object HeaderValue { get; }
        /// <summary>Format of the header cell when HeaderValue is set (e.g. Month).</summary>
        public CellFormat HeaderFormat { get; set; } = CellFormat.Text;
        /// <summary>Colour negative values red and positive green (variance / growth columns).</summary>
        public bool SignColoured { get; set; }
    }

    /// <summary>
    /// A cell's computed value (used for preview and "values only" output) and an optional live formula.
    /// Formula tokens resolved by the writer: {L} label cell of the row, {H} header cell of this column,
    /// {Cn} cell n (1-based) of this row, {COLn} data range of column n, {TOTn} total-row cell of column n.
    /// </summary>
    public sealed class ReportCell
    {
        public ReportCell(object value, string formula = null) { Value = value; Formula = formula; }
        public object Value { get; }
        public string Formula { get; }
    }

    public sealed class ReportRow
    {
        public List<ReportCell> Cells { get; } = new List<ReportCell>();
        public bool IsTotal { get; set; }
    }

    public sealed class ReportTable
    {
        public string Title { get; set; }
        public string Note { get; set; }
        public List<ReportColumn> Columns { get; } = new List<ReportColumn>();
        public List<ReportRow> Rows { get; } = new List<ReportRow>();
        public ReportRow Total { get; set; }
        public IEnumerable<ReportRow> AllRows => Total == null ? Rows : Rows.Concat(new[] { Total });
    }

    public sealed class ReportKpi
    {
        public ReportKpi(string label, object value, CellFormat format, string formula = null)
        {
            Label = label; Value = value; Format = format; Formula = formula;
        }
        public string Label { get; }
        public object Value { get; }
        public CellFormat Format { get; }
        public string Formula { get; }
    }

    public sealed class ReportDocument
    {
        public string Title { get; set; }
        public string Subtitle { get; set; }
        public ReportKind Kind { get; set; }
        public List<ReportKpi> Kpis { get; } = new List<ReportKpi>();
        public List<ReportTable> Tables { get; } = new List<ReportTable>();
        public List<string> Notes { get; } = new List<string>();
        public int FormulaCount => Kpis.Count(k => k.Formula != null) + Tables.Sum(t => t.AllRows.Sum(r => r.Cells.Count(c => c.Formula != null)));
    }
}
