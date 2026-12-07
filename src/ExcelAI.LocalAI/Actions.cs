using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;

namespace ExcelAI.LocalAI
{
    /// <summary>The closed set of things the assistant may do. Anything else is rejected.</summary>
    public enum ActionType
    {
        Help, Analyze, Calculate, Summarize, FilterRows, FindDuplicates, FindIdsWithValues,
        GenerateFormula, ExplainFormula, CreatePivot, CreateReport, CreateDashboard, CleanData,
        Forecast, Trend, ComparePeriods
    }

    /// <summary>A calendar period such as 2025, 2025-03, 2025-Q2 or FY2025 (April 2025 to March 2026).</summary>
    public sealed class PeriodRange
    {
        public string Label { get; set; }
        public DateTime From { get; set; }
        /// <summary>Exclusive end.</summary>
        public DateTime To { get; set; }
        public override string ToString() => Label;
    }

    public sealed class ActionCondition
    {
        public string Column { get; set; }
        /// <summary>=, !=, &gt;, &gt;=, &lt;, &lt;=, contains</summary>
        public string Op { get; set; }
        public string Value { get; set; }
    }

    /// <summary>
    /// Flat, JSON-friendly instruction produced by an intent engine (rules or a local model).
    /// It is data only: nothing in it is executed until <see cref="ActionValidator"/> has checked it.
    /// </summary>
    public sealed class AssistantAction
    {
        public string Action { get; set; }
        public string Column { get; set; }
        public string Measure { get; set; }
        public string Aggregation { get; set; }
        public string GroupBy { get; set; }
        public string Columns { get; set; }
        public string Date { get; set; }
        public List<ActionCondition> Conditions { get; set; } = new List<ActionCondition>();
        public List<string> Values { get; set; } = new List<string>();
        public string Report { get; set; }
        public string Formula { get; set; }
        public string Request { get; set; }
        public string Message { get; set; }
        public int? TopN { get; set; }
        /// <summary>day | week | month | quarter | year (Forecast, Trend).</summary>
        public string Period { get; set; }
        /// <summary>Periods ahead (Forecast).</summary>
        public int? Horizon { get; set; }
        /// <summary>asc = smallest first (lowest / bottom), else largest first.</summary>
        public string Order { get; set; }

        public AssistantAction Clone()
        {
            var c = (AssistantAction)MemberwiseClone();
            c.Conditions = Conditions.Select(x => new ActionCondition { Column = x.Column, Op = x.Op, Value = x.Value }).ToList();
            c.Values = Values.ToList();
            return c;
        }
    }

    /// <summary>A checked action with resolved columns and typed conditions.</summary>
    public sealed class ValidatedAction
    {
        public ActionType Type { get; set; }
        public ColumnProfile Column { get; set; }
        public ColumnProfile Measure { get; set; }
        public Aggregation Aggregation { get; set; } = Aggregation.Sum;
        public ColumnProfile GroupBy { get; set; }
        public ColumnProfile Columns2 { get; set; }
        public ColumnProfile Date { get; set; }
        public List<Condition> Conditions { get; } = new List<Condition>();
        public List<string> Values { get; } = new List<string>();
        public ReportKind? Report { get; set; }
        public string Formula { get; set; }
        public string Request { get; set; }
        public string Message { get; set; }
        public int TopN { get; set; }
        public bool Ascending { get; set; }
        public ForecastPeriod Period { get; set; } = ForecastPeriod.Month;
        public int Horizon { get; set; } = 6;
        public List<PeriodRange> Ranges { get; } = new List<PeriodRange>();

        private string Of => Aggregation == Aggregation.Count && Measure == null ? "Number of rows" : $"{Aggregation} of {(Measure?.Name ?? "rows")}";

        /// <summary>Plain-language restatement shown to the user before results.</summary>
        public string Describe()
        {
            string conds = Conditions.Count == 0 ? string.Empty : " where " + string.Join(" and ", Conditions.Select(DescribeCondition));
            switch (Type)
            {
                case ActionType.Calculate: return $"{Aggregation} of {(Measure?.Name ?? "rows")}{conds}";
                case ActionType.Summarize: return $"{Aggregation} of {(Measure?.Name ?? "rows")} by {GroupBy?.Name}{conds}" + (TopN > 0 ? $" ({(Ascending ? "lowest" : "highest")} {TopN})" : string.Empty);
                case ActionType.Forecast: return $"Forecast of {(Aggregation == Aggregation.Count ? "the number of rows" : Measure?.Name)} for the next {Horizon} {ForecastResult.Plural(Period, Horizon)}" + (GroupBy != null ? $" per {GroupBy.Name}" : string.Empty) + conds;
                case ActionType.Trend: return $"{Of} by {ForecastResult.Plural(Period, 1)}{conds}";
                case ActionType.ComparePeriods: return $"{Of}: {string.Join(" vs ", Ranges.Select(r => r.Label))}" + (GroupBy != null ? $" by {GroupBy.Name}" : string.Empty) + conds;
                case ActionType.FilterRows: return "Rows" + conds;
                case ActionType.FindDuplicates: return $"Duplicate values in {Column?.Name}";
                case ActionType.FindIdsWithValues: return $"{Column?.Name} values that have {string.Join(" and ", Values.Select(v => "\"" + v + "\""))} in {Columns2?.Name}";
                case ActionType.GenerateFormula: return "Formula for: " + Request;
                case ActionType.ExplainFormula: return Formula == null ? "Explain the formula in the active cell" : "Explain " + Formula;
                case ActionType.CreatePivot: return $"PivotTable of {Aggregation} of {(Measure?.Name ?? "rows")} by {GroupBy?.Name}" + (Columns2 != null ? $" and {Columns2.Name}" : string.Empty);
                case ActionType.CreateReport: return $"{Report} report";
                case ActionType.CreateDashboard: return "Dashboard";
                case ActionType.CleanData: return "Data cleaning";
                case ActionType.Analyze: return "Analyze the selected data";
                default: return "Help";
            }
        }

        public static string DescribeCondition(Condition c)
        {
            string v = c.Value is DateTime d ? d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture) : Convert.ToString(c.Value, CultureInfo.CurrentCulture);
            string op = c.Operator switch
            {
                ConditionOperator.Equal => "is", ConditionOperator.NotEqual => "is not", ConditionOperator.Greater => ">",
                ConditionOperator.GreaterOrEqual => ">=", ConditionOperator.Less => "<", ConditionOperator.LessOrEqual => "<=",
                ConditionOperator.Contains => "contains", ConditionOperator.DateFrom => "on/after", ConditionOperator.DateBefore => "before", _ => "?"
            };
            return $"{c.Column.Name} {op} {v}";
        }
    }

    /// <summary>
    /// The gatekeeper between language understanding and execution. It accepts only known action types,
    /// only columns that exist in the analyzed data, only known operators and bounded numbers, and it
    /// converts values to the column's type. Model output that fails validation is never executed.
    /// </summary>
    public static class ActionValidator
    {
        public static (ValidatedAction action, List<string> errors) Validate(AssistantAction a, DatasetProfile profile)
        {
            var errors = new List<string>();
            var v = new ValidatedAction();
            if (a == null) { errors.Add("No instruction was produced."); return (null, errors); }
            if (!TryParseAction(a.Action, out var type)) { errors.Add($"\"{a.Action}\" is not an action this assistant can perform."); return (null, errors); }
            v.Type = type;
            v.Message = Truncate(a.Message, 2000);
            v.Request = Truncate(a.Request, 500);
            v.Formula = Truncate(a.Formula, 8000);

            bool needsData = type != ActionType.Help && type != ActionType.Analyze && !(type == ActionType.ExplainFormula);
            if (profile == null)
            {
                if (needsData) errors.Add("Analyze a dataset first (Analyze Data on the ribbon), then ask again.");
                return (errors.Count == 0 ? v : null, errors);
            }

            ColumnProfile Col(string name, string role, bool required)
            {
                if (string.IsNullOrWhiteSpace(name))
                {
                    if (required) errors.Add($"The request needs a {role} column.");
                    return null;
                }
                var c = Resolve(profile, name);
                if (c == null) errors.Add($"There is no column called \"{name}\". Columns: {string.Join(", ", profile.Columns.Select(x => x.Name).Take(20))}.");
                return c;
            }

            v.Aggregation = ParseAggregation(a.Aggregation);
            v.TopN = a.TopN.HasValue ? Math.Max(1, Math.Min(1000, a.TopN.Value)) : 0;   // 0 = not specified
            v.Ascending = string.Equals(a.Order, "asc", StringComparison.OrdinalIgnoreCase) || string.Equals(a.Order, "ascending", StringComparison.OrdinalIgnoreCase);
            v.Period = ParsePeriod(a.Period) ?? (type == ActionType.Forecast ? ForecastPeriod.Auto : ForecastPeriod.Month);
            ColumnProfile DateCol()
            {
                var d = Col(a.Date, "date", false) ?? profile.Columns.Where(c => c.Role == ColumnRole.Date).OrderByDescending(c => c.NonBlankCount).FirstOrDefault();
                if (d == null) errors.Add("This data has no date column, so it cannot be followed over time.");
                else if (d.Role != ColumnRole.Date && d.DataType != ColumnDataType.Date) errors.Add($"\"{d.Name}\" does not hold dates.");
                return d;
            }
            switch (type)
            {
                case ActionType.Calculate:
                    v.Measure = Col(a.Measure, "numeric", v.Aggregation != Aggregation.Count);
                    break;
                case ActionType.Summarize:
                case ActionType.CreatePivot:
                    v.GroupBy = Col(a.GroupBy ?? a.Column, "grouping", true);
                    v.Measure = Col(a.Measure, "numeric", false);
                    v.Columns2 = Col(a.Columns, "column", false);
                    v.Date = Col(a.Date, "date", false);
                    if (v.Measure == null && v.Aggregation != Aggregation.Count) v.Aggregation = Aggregation.Count;
                    break;
                case ActionType.FindDuplicates:
                    v.Column = Col(a.Column, "identifier", false)
                               ?? profile.Columns.Where(c => c.Role == ColumnRole.Identifier).OrderByDescending(c => c.DuplicateValueCount).FirstOrDefault();
                    if (v.Column == null) errors.Add("Name the column to check for duplicates.");
                    break;
                case ActionType.FindIdsWithValues:
                    v.Column = Col(a.Column, "identifier", false) ?? profile.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier);
                    v.Columns2 = Col(a.Columns, "value", false) ?? profile.Columns.FirstOrDefault(c => a.Values.All(x => c.KnownValues.Any(k => string.Equals(k, x, StringComparison.OrdinalIgnoreCase))) && a.Values.Count > 0);
                    if (v.Column == null) errors.Add("Name the identifier column (for example Master ID).");
                    if (v.Columns2 == null) errors.Add("Name the column that holds the values.");
                    if (a.Values.Count < 2) errors.Add("Give at least two values that must all exist, e.g. Void and Refund.");
                    v.Values.AddRange(a.Values.Where(x => !string.IsNullOrWhiteSpace(x)).Take(10).Select(x => Canonical(v.Columns2, x)));
                    break;
                case ActionType.GenerateFormula:
                    if (string.IsNullOrWhiteSpace(v.Request)) errors.Add("Describe the formula you need.");
                    break;
                case ActionType.Forecast:
                case ActionType.Trend:
                case ActionType.ComparePeriods:
                    v.Date = DateCol();
                    v.Measure = Col(a.Measure, "numeric", false);
                    if (v.Measure == null && v.Aggregation != Aggregation.Count)
                    {
                        if (!string.IsNullOrWhiteSpace(a.Measure)) break;
                        v.Measure = PrimaryMeasure(profile);
                        if (v.Measure == null) v.Aggregation = Aggregation.Count;
                    }
                    if (type == ActionType.Forecast && v.Aggregation != Aggregation.Count && v.Aggregation != Aggregation.Average) v.Aggregation = Aggregation.Sum;
                    v.GroupBy = Col(a.GroupBy, "grouping", false);
                    if (v.GroupBy != null && v.GroupBy == v.Date) v.GroupBy = null;
                    v.Horizon = a.Horizon.HasValue ? Math.Max(1, Math.Min(60, a.Horizon.Value)) : 6;
                    if (type == ActionType.ComparePeriods)
                    {
                        foreach (var x in a.Values.Where(x => !string.IsNullOrWhiteSpace(x)).Take(4))
                        {
                            if (TryPeriodRange(x, out var range)) v.Ranges.Add(range);
                            else errors.Add($"\"{x}\" is not a period I can read (use 2025, 2025-03, 2025-Q1 or FY2025).");
                        }
                        if (v.Ranges.Count < 2 && errors.Count == 0) errors.Add("Name two periods to compare, e.g. 2025 vs 2026 or Jan 2026 vs Feb 2026.");
                    }
                    break;
                case ActionType.CreateReport:
                    if (!string.IsNullOrWhiteSpace(a.Report))
                    {
                        if (TryParseReport(a.Report, out var kind)) v.Report = kind;
                        else errors.Add($"\"{a.Report}\" is not a report type. Try monthly MIS, financial MIS, performance, pending, productivity, reconciliation, summary, variance or top/bottom.");
                    }
                    v.GroupBy = Col(a.GroupBy ?? a.Column, "grouping", false);
                    v.Measure = Col(a.Measure, "numeric", false);
                    break;
            }
            if (v.Measure != null && v.Measure.DataType != ColumnDataType.Number && v.Aggregation != Aggregation.Count)
                errors.Add($"\"{v.Measure.Name}\" is not numeric, so it can only be counted.");

            foreach (var c in a.Conditions ?? new List<ActionCondition>())
            {
                var col = Col(c.Column, "condition", true);
                if (col == null) continue;
                var cond = ToCondition(col, c, errors);
                if (cond != null) v.Conditions.AddRange(cond);
            }
            if (v.Conditions.Count > 20) errors.Add("Too many conditions.");
            return (errors.Count == 0 ? v : null, errors);
        }

        public static bool TryParseAction(string s, out ActionType type)
        {
            type = ActionType.Help;
            if (string.IsNullOrWhiteSpace(s)) return false;
            var k = TextUtil.Compact(s);
            foreach (ActionType t in Enum.GetValues(typeof(ActionType)))
                if (TextUtil.Compact(t.ToString()) == k) { type = t; return true; }
            return false;
        }

        public static ForecastPeriod? ParsePeriod(string s)
        {
            var k = TextUtil.Compact(s ?? string.Empty);
            if (k == "auto") return ForecastPeriod.Auto;
            if (k.StartsWith("day") || k == "daily") return ForecastPeriod.Day;
            if (k.StartsWith("week")) return ForecastPeriod.Week;
            if (k.StartsWith("quarter")) return ForecastPeriod.Quarter;
            if (k.StartsWith("year") || k == "annual" || k == "annually") return ForecastPeriod.Year;
            if (k.StartsWith("month")) return ForecastPeriod.Month;
            return null;
        }

        /// <summary>2025 | 2025-03 | 2025-Q2 | FY2025 (Apr 2025 - Mar 2026) | 2025-03-15 | Mar 2025.</summary>
        public static bool TryPeriodRange(string s, out PeriodRange range)
        {
            range = null;
            s = (s ?? string.Empty).Trim();
            var m = System.Text.RegularExpressions.Regex.Match(s, @"^(\d{4})-?Q([1-4])$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (m.Success)
            {
                var from = new DateTime(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), (int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) - 1) * 3 + 1, 1);
                range = new PeriodRange { Label = $"Q{m.Groups[2].Value} {m.Groups[1].Value}", From = from, To = from.AddMonths(3) };
                return true;
            }
            m = System.Text.RegularExpressions.Regex.Match(s, @"^FY\s*(\d{4})$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (m.Success)
            {
                int y = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                range = new PeriodRange { Label = $"FY {y}-{(y + 1) % 100:00}", From = new DateTime(y, 4, 1), To = new DateTime(y + 1, 4, 1) };
                return true;
            }
            if (!TryDate(s, out var d, out int span)) return false;
            var to = span == 2 ? d.AddYears(1) : span == 1 ? d.AddMonths(1) : d.AddDays(1);
            string label = span == 2 ? d.Year.ToString(CultureInfo.InvariantCulture) : span == 1 ? d.ToString("MMM yyyy", CultureInfo.InvariantCulture) : d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
            range = new PeriodRange { Label = label, From = d, To = to };
            return true;
        }

        /// <summary>The main amount column: revenue / amount first, never a price or an ID.</summary>
        public static ColumnProfile PrimaryMeasure(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Measure && c.DataType == ColumnDataType.Number && c.Tag != SemanticTag.Price)
                .OrderByDescending(c => c.Tag == SemanticTag.Revenue ? 6 : c.Tag == SemanticTag.Amount ? 5 : c.Tag == SemanticTag.Expense || c.Tag == SemanticTag.Salary ? 4 : c.Tag == SemanticTag.Quantity ? 3 : 2)
                .ThenByDescending(c => c.NumberCount).FirstOrDefault();

        public static Aggregation ParseAggregation(string s) => TextUtil.Compact(s ?? string.Empty) switch
        {
            "count" => Aggregation.Count,
            "average" or "avg" or "mean" => Aggregation.Average,
            "min" or "minimum" => Aggregation.Min,
            "max" or "maximum" => Aggregation.Max,
            _ => Aggregation.Sum
        };

        public static bool TryParseReport(string s, out ReportKind kind)
        {
            var k = TextUtil.Normalize(s);
            kind = ReportKind.MonthlyMis;
            if (k.Contains("financial")) kind = ReportKind.FinancialMis;
            else if (k.Contains("monthly") || k == "mis" || k.Contains("month")) kind = ReportKind.MonthlyMis;
            else if (k.Contains("revenue") && k.Contains("expense") || k.Contains("income")) kind = ReportKind.RevenueExpense;
            else if (k.Contains("pending") || k.Contains("outstanding") || k.Contains("due")) kind = ReportKind.BillingPending;
            else if (k.Contains("productiv") || k.Contains("employee") || k.Contains("staff")) kind = ReportKind.EmployeeProductivity;
            else if (k.Contains("reconcil")) kind = ReportKind.Reconciliation;
            else if (k.Contains("variance") || k.Contains("comparison")) kind = ReportKind.Variance;
            else if (k.Contains("top") || k.Contains("bottom")) kind = ReportKind.TopBottom;
            else if (k.Contains("summary") || k.Contains("transaction")) kind = ReportKind.TransactionSummary;
            else if (k.Contains("performance") || k.Contains("wise")) kind = ReportKind.CategoryPerformance;
            else return Enum.TryParse(s, true, out kind);
            return true;
        }

        /// <summary>Case/space-insensitive column lookup, also accepting simple plurals ("centers").</summary>
        public static ColumnProfile Resolve(DatasetProfile p, string name)
        {
            var k = TextUtil.Compact(name);
            return p.Columns.FirstOrDefault(c => TextUtil.Compact(c.Name) == k)
                   ?? p.Columns.FirstOrDefault(c => k.EndsWith("s") && TextUtil.Compact(c.Name) == k.Substring(0, k.Length - 1))
                   ?? p.Columns.FirstOrDefault(c => TextUtil.Compact(c.Name).Length >= 4 && (TextUtil.Compact(c.Name).StartsWith(k) && k.Length >= 4));
        }

        private static string Canonical(ColumnProfile col, string value) =>
            col?.KnownValues.FirstOrDefault(k => string.Equals(k, value.Trim(), StringComparison.OrdinalIgnoreCase)) ?? value.Trim();

        private static IEnumerable<Condition> ToCondition(ColumnProfile col, ActionCondition c, List<string> errors)
        {
            string op = (c.Op ?? "=").Trim().ToLowerInvariant();
            string raw = c.Value ?? string.Empty;
            ConditionOperator Op() => op switch
            {
                "=" or "==" or "is" or "equals" => ConditionOperator.Equal,
                "!=" or "<>" or "not" or "is not" => ConditionOperator.NotEqual,
                ">" => ConditionOperator.Greater,
                ">=" => ConditionOperator.GreaterOrEqual,
                "<" => ConditionOperator.Less,
                "<=" => ConditionOperator.LessOrEqual,
                "contains" or "like" => ConditionOperator.Contains,
                _ => (ConditionOperator)(-1)
            };
            var o = Op();
            if ((int)o < 0) { errors.Add($"\"{c.Op}\" is not a supported comparison."); return null; }

            if (col.Role == ColumnRole.Date)
            {
                if (!TryDate(raw, out var d, out int span)) { errors.Add($"\"{raw}\" is not a date I can read for {col.Name}."); return null; }
                DateTime Next(DateTime x) => span == 2 ? x.AddYears(1) : span == 1 ? x.AddMonths(1) : x.AddDays(1);
                if (o == ConditionOperator.Equal)
                    return new[] { new Condition { Column = col, Operator = ConditionOperator.DateFrom, Value = d }, new Condition { Column = col, Operator = ConditionOperator.DateBefore, Value = Next(d) } };
                if (o == ConditionOperator.GreaterOrEqual) return new[] { new Condition { Column = col, Operator = ConditionOperator.DateFrom, Value = d } };
                if (o == ConditionOperator.Greater) return new[] { new Condition { Column = col, Operator = ConditionOperator.DateFrom, Value = Next(d) } };
                if (o == ConditionOperator.Less) return new[] { new Condition { Column = col, Operator = ConditionOperator.DateBefore, Value = d } };
                if (o == ConditionOperator.LessOrEqual) return new[] { new Condition { Column = col, Operator = ConditionOperator.DateBefore, Value = Next(d) } };
                errors.Add($"Use =, <, <=, > or >= with the date column {col.Name}.");
                return null;
            }
            if (col.DataType == ColumnDataType.Number && o != ConditionOperator.Contains)
            {
                if (!double.TryParse(raw.Replace(",", string.Empty), NumberStyles.Float, CultureInfo.InvariantCulture, out double n))
                { errors.Add($"\"{raw}\" is not a number for {col.Name}."); return null; }
                return new[] { new Condition { Column = col, Operator = o, Value = n } };
            }
            if (o != ConditionOperator.Equal && o != ConditionOperator.NotEqual && o != ConditionOperator.Contains)
            { errors.Add($"{col.Name} is text; use =, != or contains."); return null; }
            if (raw.Length == 0) { errors.Add($"Give a value for {col.Name}."); return null; }
            return new[] { new Condition { Column = col, Operator = o, Value = Canonical(col, raw) } };
        }

        private static readonly string[] DateFormats = { "yyyy-MM-dd", "dd-MM-yyyy", "dd/MM/yyyy", "d-MMM-yyyy", "dd MMM yyyy", "d MMM yyyy", "MMM d, yyyy" };
        private static readonly string[] MonthFormats = { "yyyy-MM", "MMM yyyy", "MMMM yyyy", "MMM-yyyy", "MM/yyyy" };

        private static bool TryDate(string s, out DateTime d, out int span)
        {
            span = 0;
            if (DateTime.TryParseExact(s.Trim(), DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out d)) return true;
            if (DateTime.TryParseExact(s.Trim(), MonthFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out d)) { span = 1; d = new DateTime(d.Year, d.Month, 1); return true; }
            if (int.TryParse(s.Trim(), out int y) && y >= 1900 && y <= 2100) { d = new DateTime(y, 1, 1); span = 2; return true; }
            return false;
        }

        private static string Truncate(string s, int max) => s == null ? null : s.Length <= max ? s : s.Substring(0, max);
    }
}
