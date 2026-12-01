using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;

namespace ExcelAI.Reports
{
    /// <summary>Column and value detection shared by the report rules.</summary>
    internal static class ReportSignals
    {
        private static readonly Regex Pending = new Regex(@"pend|\bdue\b|unpaid|outstanding|overdue|not\s*paid|unbilled|awaiting|partial|open\b|in\s*process", RegexOptions.IgnoreCase);
        private static readonly Regex Refund = new Regex(@"refund|revers|returned|chargeback|credit\s*note", RegexOptions.IgnoreCase);
        private static readonly Regex Void = new Regex(@"\bvoid|cancel", RegexOptions.IgnoreCase);
        private static readonly Regex Income = new Regex(@"^(income|revenue|sales?|receipts?|credit|inflow|collection)s?$", RegexOptions.IgnoreCase);
        private static readonly Regex Expense = new Regex(@"^(expenses?|costs?|purchases?|payments?|debit|outflow|expenditure)$", RegexOptions.IgnoreCase);
        private static readonly Regex PendingMeasure = new Regex(@"pending|outstanding|\bdue\b|balance|receivable|unpaid", RegexOptions.IgnoreCase);

        public static List<ColumnProfile> Measures(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Measure && c.Numeric != null && c.Tag != SemanticTag.Price)
                .OrderByDescending(c => c.Tag == SemanticTag.Revenue ? 6 : c.Tag == SemanticTag.Amount ? 5 : c.Tag == SemanticTag.Salary || c.Tag == SemanticTag.Expense ? 4 : c.Tag == SemanticTag.Quantity ? 2 : 3)
                .ThenByDescending(c => c.NumberCount).ThenBy(c => c.Index).ToList();

        public static List<ColumnProfile> MoneyMeasures(DatasetProfile p) =>
            Measures(p).Where(c => c.Tag != SemanticTag.Quantity).ToList();

        public static List<ColumnProfile> Categories(DatasetProfile p, int max = 200) =>
            p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && c.DistinctCount <= max && !string.IsNullOrWhiteSpace(c.Name))
                .OrderByDescending(c => Priority(c.Tag) * 10 + (c.DistinctCount >= 3 && c.DistinctCount <= 40 ? 20 : 0) + 10 * c.FillRate(p.RowCount))
                .ToList();

        private static int Priority(SemanticTag t) => t switch
        {
            SemanticTag.Location => 6, SemanticTag.Department => 5, SemanticTag.Employee => 5, SemanticTag.Category => 5,
            SemanticTag.Product => 4, SemanticTag.Status => 3, SemanticTag.Customer => 3, SemanticTag.Mode => 3, _ => 2
        };

        public static ColumnProfile Date(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null).OrderByDescending(c => c.DateCount).FirstOrDefault();

        public static ColumnProfile StatusColumn(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Category && c.Tag == SemanticTag.Status && c.KnownValues.Count > 0).OrderByDescending(c => c.NonBlankCount).FirstOrDefault()
            ?? p.Columns.Where(c => c.Role == ColumnRole.Category && c.KnownValues.Count is > 1 and <= 15 && c.KnownValues.Any(v => Pending.IsMatch(v) || Refund.IsMatch(v) || Void.IsMatch(v)))
                .OrderByDescending(c => c.NonBlankCount).FirstOrDefault();

        public static List<string> PendingValues(ColumnProfile status) => Values(status, Pending);
        public static List<string> RefundValues(ColumnProfile status) => Values(status, Refund);
        public static List<string> VoidValues(ColumnProfile status) => Values(status, Void).Where(v => !Refund.IsMatch(v)).ToList();

        private static List<string> Values(ColumnProfile c, Regex r) =>
            c == null ? new List<string>() : c.KnownValues.Where(v => r.IsMatch(v)).Distinct(StringComparer.OrdinalIgnoreCase).Take(10).ToList();

        public static ColumnProfile PendingMeasureColumn(DatasetProfile p) =>
            Measures(p).FirstOrDefault(c => PendingMeasure.IsMatch(c.Name));

        public static (ColumnProfile type, List<string> income, List<string> expense) TypeColumn(DatasetProfile p)
        {
            foreach (var c in p.Columns.Where(c => c.Role == ColumnRole.Category && c.KnownValues.Count is >= 2 and <= 20))
            {
                var inc = c.KnownValues.Where(v => Income.IsMatch(v.Trim())).ToList();
                var exp = c.KnownValues.Where(v => Expense.IsMatch(v.Trim())).ToList();
                if (inc.Count > 0 && exp.Count > 0) return (c, inc, exp);
            }
            return (null, null, null);
        }

        public static ColumnProfile Identifier(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Identifier).OrderByDescending(c => c.NonBlankCount).FirstOrDefault();
    }

    /// <summary>Recommends MIS and operational reports that the dataset can support.</summary>
    public sealed class ReportRecommendationRule : IRecommendationRule
    {
        public string Id => "reports.standard";
        public string DisplayName => "Reports";
        public string Description => "MIS, performance, pending, productivity, reconciliation, variance and top/bottom reports.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile p, RecommendationContext context)
        {
            var measures = ReportSignals.Measures(p);
            var money = ReportSignals.MoneyMeasures(p);
            var cats = ReportSignals.Categories(p);
            var date = ReportSignals.Date(p);
            var m = measures.FirstOrDefault();
            var bestCat = cats.FirstOrDefault(c => c.Tag != SemanticTag.Status) ?? cats.FirstOrDefault();
            var status = ReportSignals.StatusColumn(p);
            var id = ReportSignals.Identifier(p);
            bool months = date != null && date.Dates.DistinctMonths >= 2;

            Recommendation Rec(ReportRequest r, double score, string why) =>
                new Recommendation { Kind = RecommendationKind.Report, Title = r.Title, Report = r, Score = score, Explanation = why };

            if (date != null && money.Count > 0)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.FinancialMis, Title = "Financial MIS Report", Date = date.Name, Category = bestCat?.Name,
                    Measures = money.Take(3).Select(c => c.Name).ToList()
                }, months ? 84 : 66, $"Headline figures, a month-wise summary of {string.Join(", ", money.Take(3).Select(c => c.Name))}" +
                   (bestCat != null ? $" and a {bestCat.Name}-wise breakdown." : "."));

            if (months && measures.Count > 0)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.MonthlyMis, Title = "Monthly MIS Report", Date = date.Name,
                    Category = cats.FirstOrDefault(c => c.DistinctCount <= 40 && c.Tag != SemanticTag.Status)?.Name,
                    Measures = measures.Take(3).Select(c => c.Name).ToList()
                }, 80, $"{date.Dates.DistinctMonths} months of data: transactions, totals, averages and month-on-month change, plus a category-by-month grid.");

            var location = cats.FirstOrDefault(c => c.Tag == SemanticTag.Location) ?? bestCat;
            if (location != null && m != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.CategoryPerformance, Title = $"{location.Name}-wise Performance Report", Category = location.Name,
                    Date = date?.Name, Measures = new List<string> { m.Name }
                }, location.Tag == SemanticTag.Location ? 79 : 70, $"Transactions, total and average {m.Name}, share and rank for each of the {location.DistinctCount} {location.Name} values" +
                   (months ? ", with last month against the month before." : "."));

            var (type, inc, exp) = ReportSignals.TypeColumn(p);
            var revenue = measures.FirstOrDefault(c => c.Tag == SemanticTag.Revenue || c.Tag == SemanticTag.Amount);
            var expense = measures.FirstOrDefault(c => c.Tag == SemanticTag.Expense);
            if (type != null && m != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.RevenueExpense, Title = "Revenue and Expense Report", TypeColumn = type.Name, IncomeValues = inc, ExpenseValues = exp,
                    Measures = new List<string> { m.Name }, Date = date?.Name, Category = cats.FirstOrDefault(c => c != type && c.Tag != SemanticTag.Status)?.Name
                }, 78, $"{type.Name} separates income ({string.Join(", ", inc)}) from expense ({string.Join(", ", exp)}); shows income, expense, net and margin.");
            else if (revenue != null && expense != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.RevenueExpense, Title = "Revenue and Expense Report", Measures = new List<string> { revenue.Name, expense.Name },
                    Date = date?.Name, Category = bestCat?.Name
                }, 78, $"Compares {revenue.Name} with {expense.Name}: net and margin by month" + (bestCat != null ? $" and by {bestCat.Name}." : "."));

            var pendingValues = ReportSignals.PendingValues(status);
            var pendingMeasure = ReportSignals.PendingMeasureColumn(p);
            var pendCat = cats.FirstOrDefault(c => c != status && c.Tag != SemanticTag.Status);
            if (pendCat != null && (pendingValues.Count > 0 || pendingMeasure != null))
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.BillingPending, Title = "Billing Pending Report", Category = pendCat.Name,
                    Status = pendingValues.Count > 0 ? status.Name : null, PendingValues = pendingValues,
                    Measures = new List<string> { (pendingValues.Count > 0 ? m : pendingMeasure)?.Name }.Where(x => x != null).ToList(),
                    Date = date?.Name
                }, 77, pendingValues.Count > 0
                    ? $"{status.Name} has pending values ({string.Join(", ", pendingValues)}); shows pending records and amounts for each {pendCat.Name}."
                    : $"{pendingMeasure.Name} holds outstanding amounts; shows them for each {pendCat.Name}.");

            var employee = cats.FirstOrDefault(c => c.Tag == SemanticTag.Employee);
            if (employee != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.EmployeeProductivity, Title = $"{employee.Name} Productivity Report", Category = employee.Name,
                    Measures = m != null ? new List<string> { m.Name } : new List<string>(), Date = date?.Name
                }, 76, $"Workload and output per {employee.Name}: transactions, share, rank" + (m != null ? $", total and average {m.Name}." : "."));

            var refunds = ReportSignals.RefundValues(status);
            var voids = ReportSignals.VoidValues(status);
            if (bestCat != null && m != null && status != null && (refunds.Count > 0 || voids.Count > 0))
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.Reconciliation, Title = "Collection Reconciliation Report", Category = bestCat.Name, Status = status.Name,
                    RefundValues = refunds, VoidValues = voids, Measures = new List<string> { m.Name }, Identifier = id?.Name
                }, 73, $"Gross {m.Name}, refunds ({string.Join(", ", refunds.DefaultIfEmpty("none"))}), voids ({string.Join(", ", voids.DefaultIfEmpty("none"))}) and net per {bestCat.Name}" +
                       (id != null && refunds.Count > 0 && voids.Count > 0 ? $", plus {id.Name} values that have both a refund and a void." : "."));
            else if (bestCat != null && money.Count >= 2)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.Reconciliation, Title = $"{money[0].Name} vs {money[1].Name} Reconciliation", Category = bestCat.Name,
                    Measures = new List<string> { money[0].Name, money[1].Name }
                }, 68, $"Compares {money[0].Name} with {money[1].Name} for each {bestCat.Name} and flags differences.");

            var mode = cats.FirstOrDefault(c => c.Tag == SemanticTag.Mode && c != status);
            var summaryCol = status ?? mode;
            if (summaryCol != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.TransactionSummary, Title = "Transaction Summary Report", Status = summaryCol.Name,
                    Category2 = mode != null && mode != summaryCol ? mode.Name : null, Category = bestCat?.Name,
                    Measures = m != null ? new List<string> { m.Name } : new List<string>()
                }, 71, $"Counts, amounts and shares by {summaryCol.Name}" + (mode != null && mode != summaryCol ? $" and by {mode.Name}." : "."));

            if (months && bestCat != null && m != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.Variance, Title = $"{m.Name} Variance Analysis", Category = bestCat.Name, Date = date.Name,
                    Measures = new List<string> { m.Name }
                }, 72, $"Latest month against the previous month for each {bestCat.Name}" + (date.Dates.DistinctMonths >= 13 ? " and against the same month last year." : ".") + " Largest changes first.");

            var many = cats.FirstOrDefault(c => c.DistinctCount > 10 && c.Tag != SemanticTag.Status) ?? p.Columns
                .Where(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.FreeText) && c.DistinctCount > 10 && c.DistinctCount < p.RowCount)
                .OrderBy(c => c.DistinctCount).FirstOrDefault();
            if (many != null && m != null)
                yield return Rec(new ReportRequest
                {
                    Kind = ReportKind.TopBottom, Title = $"Top 10 and Bottom 10 {many.Name}", Category = many.Name, Measures = new List<string> { m.Name }, TopN = 10
                }, 69, $"The 10 highest and 10 lowest of {many.DistinctCount:N0} {many.Name} values by total {m.Name}.");
        }
    }
}
