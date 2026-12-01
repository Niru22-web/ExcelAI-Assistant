using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Formulas
{
    /// <summary>How formulas should reference the analyzed dataset.</summary>
    public sealed class FormulaContext
    {
        public DatasetProfile Profile { get; set; }
        public ExcelCapabilities Capabilities { get; set; }
        /// <summary>Sheet that will receive the formula; references get a sheet prefix when it differs from the data sheet.</summary>
        public string TargetSheet { get; set; }

        public static FormulaContext From(DatasetProfile profile, ExcelCapabilities caps, string targetSheet) =>
            new FormulaContext { Profile = profile, Capabilities = caps ?? ExcelCapabilities.ForLevel(ExcelVersionLevel.Excel2016), TargetSheet = targetSheet };

        private DataRegion Region => Profile.Region;
        private bool UseTable => !string.IsNullOrEmpty(Region.TableName);

        private string Prefix =>
            string.Equals(TargetSheet, Region.SheetName, StringComparison.OrdinalIgnoreCase) || string.IsNullOrEmpty(TargetSheet)
                ? string.Empty : ExcelAddress.SheetPrefix(Region.SheetName);

        /// <summary>Data cells of one column, e.g. $C$2:$C$500 or Sales[Amount].</summary>
        public string Range(ColumnProfile c) =>
            UseTable ? Region.TableName + "[" + EscapeTableColumn(c.Name) + "]" : Prefix + Region.DataColumnAddress(c.Index);

        /// <summary>All data cells (no header), e.g. $A$2:$H$500 or Sales.</summary>
        public string DataRange =>
            UseTable ? Region.TableName
                     : Prefix + ExcelAddress.Range(Region.FirstDataRow, Region.FirstColumn, Math.Max(Region.FirstDataRow, Region.LastRow), Region.LastColumn);

        private static string EscapeTableColumn(string name)
        {
            var escaped = Regex.Replace(name, @"[\[\]#']", m => "'" + m.Value);
            return Regex.IsMatch(name, @"[\s\[\]#',:;{}""@!$%&()*+\-/<=>^`|~]") ? "[" + escaped + "]" : escaped;
        }
    }

    public enum FormulaIntent { Sum, Count, Average, Max, Min, CountDistinct, UniqueList, Filter, Lookup, Top, Bottom, Sort, Duplicates, GroupSummary }

    public enum ConditionOperator { Equal, NotEqual, Greater, GreaterOrEqual, Less, LessOrEqual, Contains, DateFrom, DateBefore }

    public sealed class Condition
    {
        public ColumnProfile Column { get; set; }
        public ConditionOperator Operator { get; set; }
        /// <summary>string, double or DateTime.</summary>
        public object Value { get; set; }
        public override string ToString() => $"{Column.Name} {Operator} {Value}";
    }

    public sealed class FormulaRequest
    {
        public FormulaIntent Intent { get; set; }
        public ColumnProfile Measure { get; set; }
        public ColumnProfile GroupBy { get; set; }
        public ColumnProfile LookupKey { get; set; }
        /// <summary>Cell reference or literal used as the lookup value.</summary>
        public string LookupValue { get; set; }
        public List<Condition> Conditions { get; } = new List<Condition>();
        public int N { get; set; }
        public bool Descending { get; set; } = true;
    }

    public sealed class GenerationResult
    {
        public string Interpretation { get; set; }
        public List<FormulaSuggestion> Suggestions { get; } = new List<FormulaSuggestion>();
        public List<string> Warnings { get; } = new List<string>();
        public bool Success => Suggestions.Count > 0;
    }

    /// <summary>
    /// Rule-based natural language to formula generator. It only uses the dataset's real headers and
    /// values; it never invents column names. Output is plain formula text that the validator re-checks.
    /// </summary>
    public sealed class FormulaGenerator
    {
        private static readonly string[] MonthNames = CultureInfo.InvariantCulture.DateTimeFormat.MonthNames.Take(12).Select(m => m.ToLowerInvariant()).ToArray();
        private static readonly string[] MonthAbbr = CultureInfo.InvariantCulture.DateTimeFormat.AbbreviatedMonthNames.Take(12).Select(m => m.ToLowerInvariant()).ToArray();

        public GenerationResult Generate(string request, FormulaContext ctx)
        {
            var result = new GenerationResult();
            if (string.IsNullOrWhiteSpace(request)) { result.Warnings.Add("Describe the calculation you need, for example \"total Amount for Pune where Status is Paid\"."); return result; }
            if (ctx?.Profile == null) { result.Warnings.Add("Analyze a dataset first so formulas can use its real columns."); return result; }

            var req = Understand(request, ctx, result);
            if (req == null) return result;
            result.Interpretation = Describe(req);
            Build(req, ctx, result);
            return result;
        }

        // ---- Understanding ----------------------------------------------------------------------

        public FormulaRequest Understand(string text, FormulaContext ctx, GenerationResult result)
        {
            var p = ctx.Profile;
            string lower = " " + text.ToLowerInvariant().Replace("-wise", " wise") + " ";
            var req = new FormulaRequest();

            // Columns mentioned, longest header first so "Net Amount" wins over "Amount".
            var mentions = new List<(ColumnProfile col, int pos)>();
            var masked = lower;
            foreach (var c in p.Columns.Where(c => c.DataType != ColumnDataType.Empty).OrderByDescending(c => c.Name.Length))
            {
                foreach (var form in HeaderForms(c.Name))
                {
                    var m = Regex.Match(masked, @"(?<![a-z0-9])" + Regex.Escape(form) + @"s?(?![a-z0-9])");
                    if (!m.Success) continue;
                    mentions.Add((c, m.Index));
                    masked = masked.Substring(0, m.Index) + new string('\u0001', m.Length) + masked.Substring(m.Index + m.Length);
                    break;
                }
            }
            mentions = mentions.OrderBy(m => m.pos).ToList();

            // Quoted values and known category values become equality conditions.
            foreach (Match q in Regex.Matches(text, "\"([^\"]+)\"|'([^']+)'"))
            {
                var val = q.Groups[1].Success ? q.Groups[1].Value : q.Groups[2].Value;
                var col = FindColumnForValue(p, val) ?? NearestMentionBefore(mentions, lower.IndexOf(val.ToLowerInvariant(), StringComparison.Ordinal), c => c.Role == ColumnRole.Category || c.Role == ColumnRole.Identifier || c.DataType == ColumnDataType.Text);
                if (col != null) req.Conditions.Add(new Condition { Column = col, Operator = DetectNegation(lower, val) ? ConditionOperator.NotEqual : ConditionOperator.Equal, Value = KnownSpelling(col, val) });
                masked = masked.Replace(val.ToLowerInvariant(), new string('\u0001', val.Length));
            }
            foreach (var c in p.Columns.Where(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.Flag) && c.KnownValues.Count > 0))
            {
                foreach (var v in c.KnownValues.Where(v => v.Length >= 2).OrderByDescending(v => v.Length))
                {
                    var m = Regex.Match(masked, @"(?<![a-z0-9])" + Regex.Escape(v.ToLowerInvariant()) + @"(?![a-z0-9])");
                    if (!m.Success) continue;
                    if (req.Conditions.Any(x => x.Column == c && Equals(x.Value, v))) continue;
                    req.Conditions.Add(new Condition { Column = c, Operator = DetectNegation(lower, v.ToLowerInvariant()) ? ConditionOperator.NotEqual : ConditionOperator.Equal, Value = v });
                    masked = masked.Substring(0, m.Index) + new string('\u0001', m.Length) + masked.Substring(m.Index + m.Length);
                }
            }

            // Numeric comparisons: "amount > 5000", "above 10,000".
            foreach (Match m in Regex.Matches(lower, @"(>=|<=|<>|!=|>|<|=|greater than or equal to|at least|more than|greater than|above|over|exceeding|less than or equal to|at most|less than|below|under|not equal to)\s*(-?[\d,]*\.?\d+)\s*(k|lakh|lakhs|l|cr|crore|m|mn)?(?![a-z0-9])"))
            {
                double num = ParseNumber(m.Groups[2].Value, m.Groups[3].Value);
                var col = NearestMentionBefore(mentions, m.Index, c => c.Role == ColumnRole.Measure || c.DataType == ColumnDataType.Number) ?? RoleHelper.PrimaryMeasure(p);
                if (col == null) continue;
                req.Conditions.Add(new Condition { Column = col, Operator = ToOperator(m.Groups[1].Value), Value = num });
            }

            // Dates: "in 2025", "in March 2025", "for Jan", "between 01-04-2025 and 30-06-2025".
            var dateCol = mentions.Select(x => x.col).FirstOrDefault(c => c.Role == ColumnRole.Date) ?? p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Date);
            if (dateCol != null) ParseDates(lower, dateCol, req);

            // "contains xyz"
            var contains = Regex.Match(text, @"contain(?:s|ing)?\s+""?([^""]+?)""?(?:\s+(?:and|where|for|in)\b|$)", RegexOptions.IgnoreCase);
            if (contains.Success)
            {
                var col = NearestMentionBefore(mentions, contains.Index, c => c.DataType == ColumnDataType.Text || c.DataType == ColumnDataType.Mixed);
                if (col != null) req.Conditions.Add(new Condition { Column = col, Operator = ConditionOperator.Contains, Value = contains.Groups[1].Value.Trim() });
            }

            var conditionCols = new HashSet<ColumnProfile>(req.Conditions.Select(c => c.Column));
            var mentionedMeasures = mentions.Select(m => m.col).Where(c => c.Role == ColumnRole.Measure && !conditionCols.Contains(c)).ToList();
            var mentionedCats = mentions.Select(m => m.col).Where(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.Identifier) && !conditionCols.Contains(c)).ToList();

            // Intent.
            var top = Regex.Match(lower, @"\b(top|bottom|highest|lowest|largest|smallest|best|worst)\s+(\d+)\b");
            bool groupWords = Regex.IsMatch(lower, @"\b(wise|by each|per|by|for each|each|breakdown|group(?:ed)? by|summary)\b");
            if (Regex.IsMatch(lower, @"\bduplicat")) req.Intent = FormulaIntent.Duplicates;
            else if (top.Success)
            {
                req.Intent = Regex.IsMatch(top.Groups[1].Value, "bottom|lowest|smallest|worst") ? FormulaIntent.Bottom : FormulaIntent.Top;
                req.N = int.Parse(top.Groups[2].Value, CultureInfo.InvariantCulture);
            }
            else if (Regex.IsMatch(lower, @"\b(count of unique|count unique|unique count|distinct count|count distinct|number of unique|number of distinct|how many unique|how many distinct)\b")) req.Intent = FormulaIntent.CountDistinct;
            else if (Regex.IsMatch(lower, @"\b(unique|distinct)\b")) req.Intent = FormulaIntent.UniqueList;
            else if (Regex.IsMatch(lower, @"\b(look ?up|find the|get the|return the|fetch|what is the)\b") && Regex.IsMatch(lower, @"\bfor\b") && Regex.IsMatch(text, @"\b[A-Za-z]{1,3}\d{1,7}\b|\bthis\b|\bcell\b"))
                req.Intent = FormulaIntent.Lookup;
            else if (Regex.IsMatch(lower, @"\b(average|avg|mean)\b")) req.Intent = FormulaIntent.Average;
            else if (Regex.IsMatch(lower, @"\b(max|maximum|highest|largest|biggest)\b")) req.Intent = FormulaIntent.Max;
            else if (Regex.IsMatch(lower, @"\b(min|minimum|lowest|smallest)\b")) req.Intent = FormulaIntent.Min;
            else if (Regex.IsMatch(lower, @"\b(count|how many|number of)\b")) req.Intent = FormulaIntent.Count;
            else if (Regex.IsMatch(lower, @"\b(sort|order by|rank)\b")) req.Intent = FormulaIntent.Sort;
            else if (Regex.IsMatch(lower, @"\b(filter|show rows|list rows|rows where|show all|list all|records where|transactions where|show me)\b") && req.Conditions.Count > 0) req.Intent = FormulaIntent.Filter;
            else if (Regex.IsMatch(lower, @"\b(sum|total|revenue|amount|value)\b") || mentionedMeasures.Count > 0) req.Intent = FormulaIntent.Sum;
            else if (req.Conditions.Count > 0) req.Intent = FormulaIntent.Filter;
            else
            {
                result.Warnings.Add("Could not tell which calculation you want. Start with words like total, count, average, maximum, unique, top 10, filter, find duplicates or look up.");
                return null;
            }

            // Measure.
            req.Measure = mentionedMeasures.FirstOrDefault();
            if (req.Measure == null && (req.Intent == FormulaIntent.Sum || req.Intent == FormulaIntent.Average || req.Intent == FormulaIntent.Max ||
                                         req.Intent == FormulaIntent.Min || req.Intent == FormulaIntent.Top || req.Intent == FormulaIntent.Bottom || req.Intent == FormulaIntent.Sort))
            {
                req.Measure = RoleHelper.PrimaryMeasure(p);
                if (req.Measure == null)
                {
                    result.Warnings.Add("The dataset has no numeric column to calculate with.");
                    return null;
                }
                result.Warnings.Add($"No numeric column was named, so {req.Measure.Name} was used.");
            }

            // Group-by: "center wise revenue", "revenue by center", "top 5 centers by revenue".
            if (mentionedCats.Count > 0 && (groupWords || req.Intent == FormulaIntent.Top || req.Intent == FormulaIntent.Bottom) &&
                req.Intent != FormulaIntent.UniqueList && req.Intent != FormulaIntent.CountDistinct && req.Intent != FormulaIntent.Duplicates && req.Intent != FormulaIntent.Lookup)
            {
                req.GroupBy = mentionedCats.First(c => c.Role == ColumnRole.Category || mentionedCats.All(x => x.Role != ColumnRole.Category));
                if (req.Intent == FormulaIntent.Sum || req.Intent == FormulaIntent.Count || req.Intent == FormulaIntent.Average ||
                    req.Intent == FormulaIntent.Max || req.Intent == FormulaIntent.Min)
                    req.GroupBy = req.GroupBy.Role == ColumnRole.Category ? req.GroupBy : null;
            }

            // Column used by unique / count distinct / duplicates.
            if (req.Intent == FormulaIntent.UniqueList || req.Intent == FormulaIntent.CountDistinct || req.Intent == FormulaIntent.Duplicates)
            {
                req.GroupBy = mentions.Select(m => m.col).FirstOrDefault(c => !conditionCols.Contains(c))
                              ?? (req.Intent == FormulaIntent.Duplicates ? p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier) : RoleHelper.RankedCategories(p).FirstOrDefault());
                if (req.GroupBy == null) { result.Warnings.Add("Name the column to use, for example \"unique Center\"."); return null; }
            }

            if (req.Intent == FormulaIntent.Lookup)
            {
                var cell = Regex.Match(text, @"\b(\$?[A-Za-z]{1,3}\$?\d{1,7})\b");
                req.LookupValue = cell.Success ? cell.Groups[1].Value.ToUpperInvariant() : null;
                var ordered = mentions.Select(m => m.col).ToList();
                req.Measure = ordered.FirstOrDefault();
                req.LookupKey = ordered.Skip(1).FirstOrDefault() ?? p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier && c != req.Measure);
                if (req.Measure == null || req.LookupKey == null || req.LookupValue == null)
                {
                    result.Warnings.Add("For a lookup, name the column to return, the key column and the cell holding the key, e.g. \"find Amount for Master ID in H2\".");
                    return null;
                }
            }
            return req;
        }

        private static bool DetectNegation(string lower, string value)
        {
            int i = lower.IndexOf(value.ToLowerInvariant(), StringComparison.Ordinal);
            if (i < 0) return false;
            var before = lower.Substring(Math.Max(0, i - 14), Math.Min(14, i));
            return Regex.IsMatch(before, @"\b(not|except|excluding|other than|isn't|<>|!=)\s*(equal to\s*)?$");
        }

        private static string KnownSpelling(ColumnProfile c, string val) =>
            c.KnownValues.FirstOrDefault(v => string.Equals(v, val, StringComparison.OrdinalIgnoreCase)) ?? val;

        private static ColumnProfile FindColumnForValue(DatasetProfile p, string val) =>
            p.Columns.FirstOrDefault(c => c.KnownValues.Any(v => string.Equals(v, val.Trim(), StringComparison.OrdinalIgnoreCase)));

        private static ColumnProfile NearestMentionBefore(List<(ColumnProfile col, int pos)> mentions, int pos, Func<ColumnProfile, bool> filter)
        {
            if (pos < 0) pos = int.MaxValue;
            return mentions.Where(m => m.pos <= pos && filter(m.col)).OrderByDescending(m => m.pos).Select(m => m.col).FirstOrDefault()
                   ?? mentions.Where(m => filter(m.col)).Select(m => m.col).FirstOrDefault();
        }

        private static IEnumerable<string> HeaderForms(string header)
        {
            var norm = TextUtil.Normalize(header);
            if (norm.Length > 0) yield return norm;
            var raw = header.Trim().ToLowerInvariant();
            if (raw != norm && raw.Length > 0) yield return raw;
            var compact = TextUtil.Compact(header);
            if (compact != norm && compact.Length > 2) yield return compact;
        }

        private static double ParseNumber(string digits, string unit)
        {
            double v = double.Parse(digits.Replace(",", string.Empty), CultureInfo.InvariantCulture);
            switch (unit)
            {
                case "k": return v * 1_000;
                case "lakh": case "lakhs": case "l": return v * 100_000;
                case "cr": case "crore": return v * 10_000_000;
                case "m": case "mn": return v * 1_000_000;
                default: return v;
            }
        }

        private static ConditionOperator ToOperator(string op)
        {
            switch (op)
            {
                case ">": case "more than": case "greater than": case "above": case "over": case "exceeding": return ConditionOperator.Greater;
                case ">=": case "greater than or equal to": case "at least": return ConditionOperator.GreaterOrEqual;
                case "<": case "less than": case "below": case "under": return ConditionOperator.Less;
                case "<=": case "less than or equal to": case "at most": return ConditionOperator.LessOrEqual;
                case "<>": case "!=": case "not equal to": return ConditionOperator.NotEqual;
                default: return ConditionOperator.Equal;
            }
        }

        private static void ParseDates(string lower, ColumnProfile dateCol, FormulaRequest req)
        {
            var between = Regex.Match(lower, @"between\s+([0-9a-z\-/ ]+?)\s+and\s+([0-9a-z\-/ ]+?)(?:\s|$)");
            if (between.Success && TryDate(between.Groups[1].Value, out var from) && TryDate(between.Groups[2].Value, out var to))
            {
                req.Conditions.Add(new Condition { Column = dateCol, Operator = ConditionOperator.DateFrom, Value = from });
                req.Conditions.Add(new Condition { Column = dateCol, Operator = ConditionOperator.DateBefore, Value = to.AddDays(1) });
                return;
            }

            var monthYear = Regex.Match(lower, @"\b(" + string.Join("|", MonthNames.Concat(MonthAbbr).Distinct().OrderByDescending(m => m.Length)) + @")\s*[-' ]?\s*(\d{4}|\d{2})?\b");
            int? year = null;
            var yearOnly = Regex.Match(lower, @"\b(?:in|for|during|of|year|fy)\s+(19\d{2}|20\d{2})\b");
            if (monthYear.Success)
            {
                int month = Array.IndexOf(MonthNames, monthYear.Groups[1].Value);
                if (month < 0) month = Array.IndexOf(MonthAbbr, monthYear.Groups[1].Value);
                if (monthYear.Groups[2].Success)
                {
                    int y = int.Parse(monthYear.Groups[2].Value, CultureInfo.InvariantCulture);
                    year = y < 100 ? 2000 + y : y;
                }
                year ??= dateCol.Dates?.Max.Year ?? DateTime.Today.Year;
                var start = new DateTime(year.Value, month + 1, 1);
                req.Conditions.Add(new Condition { Column = dateCol, Operator = ConditionOperator.DateFrom, Value = start });
                req.Conditions.Add(new Condition { Column = dateCol, Operator = ConditionOperator.DateBefore, Value = start.AddMonths(1) });
            }
            else if (yearOnly.Success)
            {
                int y = int.Parse(yearOnly.Groups[1].Value, CultureInfo.InvariantCulture);
                req.Conditions.Add(new Condition { Column = dateCol, Operator = ConditionOperator.DateFrom, Value = new DateTime(y, 1, 1) });
                req.Conditions.Add(new Condition { Column = dateCol, Operator = ConditionOperator.DateBefore, Value = new DateTime(y + 1, 1, 1) });
            }
        }

        private static bool TryDate(string s, out DateTime d) =>
            DateTime.TryParseExact(s.Trim(), new[] { "dd-MM-yyyy", "d-M-yyyy", "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "dd-MMM-yyyy", "d MMM yyyy", "dd MMM yyyy" },
                CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out d);

        private static string Describe(FormulaRequest r)
        {
            var parts = new List<string> { r.Intent switch
            {
                FormulaIntent.Sum => $"Total of {r.Measure?.Name}",
                FormulaIntent.Count => "Count of rows",
                FormulaIntent.Average => $"Average of {r.Measure?.Name}",
                FormulaIntent.Max => $"Largest {r.Measure?.Name}",
                FormulaIntent.Min => $"Smallest {r.Measure?.Name}",
                FormulaIntent.CountDistinct => $"Number of distinct {r.GroupBy?.Name}",
                FormulaIntent.UniqueList => $"Distinct list of {r.GroupBy?.Name}",
                FormulaIntent.Filter => "Rows matching the conditions",
                FormulaIntent.Lookup => $"{r.Measure?.Name} for the {r.LookupKey?.Name} in {r.LookupValue}",
                FormulaIntent.Top => $"Top {r.N} by {r.Measure?.Name}",
                FormulaIntent.Bottom => $"Bottom {r.N} by {r.Measure?.Name}",
                FormulaIntent.Sort => $"Data sorted by {r.Measure?.Name}",
                FormulaIntent.Duplicates => $"Duplicate values in {r.GroupBy?.Name}",
                _ => r.Intent.ToString()
            } };
            if (r.GroupBy != null && r.Intent != FormulaIntent.UniqueList && r.Intent != FormulaIntent.CountDistinct && r.Intent != FormulaIntent.Duplicates)
                parts.Add("per " + r.GroupBy.Name);
            if (r.Conditions.Count > 0) parts.Add("where " + string.Join(" and ", r.Conditions.Select(DescribeCondition)));
            return string.Join(" ", parts);
        }

        private static string DescribeCondition(Condition c)
        {
            string v = c.Value is DateTime d ? d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture) : Convert.ToString(c.Value, CultureInfo.InvariantCulture);
            return c.Operator switch
            {
                ConditionOperator.Equal => $"{c.Column.Name} is \"{v}\"",
                ConditionOperator.NotEqual => $"{c.Column.Name} is not \"{v}\"",
                ConditionOperator.Greater => $"{c.Column.Name} > {v}",
                ConditionOperator.GreaterOrEqual => $"{c.Column.Name} >= {v}",
                ConditionOperator.Less => $"{c.Column.Name} < {v}",
                ConditionOperator.LessOrEqual => $"{c.Column.Name} <= {v}",
                ConditionOperator.Contains => $"{c.Column.Name} contains \"{v}\"",
                ConditionOperator.DateFrom => $"{c.Column.Name} on/after {v}",
                ConditionOperator.DateBefore => $"{c.Column.Name} before {v}",
                _ => c.ToString()
            };
        }

        // ---- Building -----------------------------------------------------------------------------

        private static string DateLiteral(DateTime d) => $"DATE({d.Year},{d.Month},{d.Day})";

        private static string Literal(object v) => v switch
        {
            double d => d.ToString("R", CultureInfo.InvariantCulture),
            DateTime dt => DateLiteral(dt),
            _ => TextUtil.QuoteFormulaString(Convert.ToString(v, CultureInfo.InvariantCulture))
        };

        /// <summary>Criteria argument for *IFS functions.</summary>
        internal static string Criteria(Condition c)
        {
            string op = c.Operator switch
            {
                ConditionOperator.NotEqual => "<>",
                ConditionOperator.Greater => ">",
                ConditionOperator.GreaterOrEqual => ">=",
                ConditionOperator.Less => "<",
                ConditionOperator.LessOrEqual => "<=",
                ConditionOperator.DateFrom => ">=",
                ConditionOperator.DateBefore => "<",
                _ => string.Empty
            };
            if (c.Operator == ConditionOperator.Contains) return TextUtil.QuoteFormulaString("*" + c.Value + "*");
            if (c.Value is DateTime d) return TextUtil.QuoteFormulaString(op) + "&" + DateLiteral(d);
            if (c.Value is double n) return op.Length == 0 ? Literal(n) : TextUtil.QuoteFormulaString(op + n.ToString("R", CultureInfo.InvariantCulture));
            return TextUtil.QuoteFormulaString(op + c.Value);
        }

        /// <summary>Boolean array expression for FILTER/SUMPRODUCT, e.g. ($B$2:$B$100="Pune").</summary>
        internal static string BoolExpr(Condition c, FormulaContext ctx)
        {
            string r = ctx.Range(c.Column);
            return c.Operator switch
            {
                ConditionOperator.Equal => $"({r}={Literal(c.Value)})",
                ConditionOperator.NotEqual => $"({r}<>{Literal(c.Value)})",
                ConditionOperator.Greater => $"({r}>{Literal(c.Value)})",
                ConditionOperator.GreaterOrEqual or ConditionOperator.DateFrom => $"({r}>={Literal(c.Value)})",
                ConditionOperator.Less or ConditionOperator.DateBefore => $"({r}<{Literal(c.Value)})",
                ConditionOperator.LessOrEqual => $"({r}<={Literal(c.Value)})",
                ConditionOperator.Contains => $"ISNUMBER(SEARCH({Literal(c.Value)},{r}))",
                _ => "TRUE"
            };
        }

        private static string CriteriaPairs(FormulaRequest r, FormulaContext ctx) =>
            string.Join(",", r.Conditions.Select(c => ctx.Range(c.Column) + "," + Criteria(c)));

        private static string Include(FormulaRequest r, FormulaContext ctx, string fallbackRange)
        {
            if (r.Conditions.Count == 0) return $"({fallbackRange}<>\"\")";
            return string.Join("*", r.Conditions.Select(c => BoolExpr(c, ctx)));
        }

        private static void Add(GenerationResult res, string title, string formula, string explanation, ExcelVersionLevel level, bool spills = false, string note = null)
        {
            var s = new FormulaSuggestion { Title = title, Formula = "=" + formula, Explanation = explanation, RequiredLevel = level, Spills = spills };
            if (note != null) s.Notes.Add(note);
            res.Suggestions.Add(s);
        }

        public void Build(FormulaRequest r, FormulaContext ctx, GenerationResult res)
        {
            var caps = ctx.Capabilities;
            string m = r.Measure != null ? ctx.Range(r.Measure) : null;

            if (r.GroupBy != null && (r.Intent == FormulaIntent.Sum || r.Intent == FormulaIntent.Count || r.Intent == FormulaIntent.Average ||
                                      r.Intent == FormulaIntent.Top || r.Intent == FormulaIntent.Bottom || r.Intent == FormulaIntent.Max || r.Intent == FormulaIntent.Min))
            {
                BuildGrouped(r, ctx, res);
                return;
            }

            switch (r.Intent)
            {
                case FormulaIntent.Sum:
                    if (r.Conditions.Count == 0) Add(res, "Total", $"SUM({m})", $"Adds every value in {r.Measure.Name}.", ExcelVersionLevel.Excel2007);
                    else
                    {
                        Add(res, "Conditional total (SUMIFS)", $"SUMIFS({m},{CriteriaPairs(r, ctx)})", $"Adds {r.Measure.Name} for rows meeting every condition. Fast on large data and works in all modern Excel versions.", ExcelVersionLevel.Excel2007);
                        Add(res, "Alternative (SUMPRODUCT)", $"SUMPRODUCT({string.Join("*", r.Conditions.Select(c => BoolExpr(c, ctx)))}*{m})", "Same result using array logic; flexible for OR conditions but slower on very large ranges.", ExcelVersionLevel.Excel2007);
                        if (caps.DynamicArrays)
                            Add(res, "Alternative (FILTER)", $"SUM(FILTER({m},{Include(r, ctx, m)},0))", "Filters the matching amounts first, then adds them.", ExcelVersionLevel.Excel2021);
                    }
                    break;

                case FormulaIntent.Count:
                    if (r.Conditions.Count == 0)
                    {
                        var col = ctx.Profile.Columns.Where(c => c.DataType != ColumnDataType.Empty).OrderByDescending(c => c.NonBlankCount).First();
                        Add(res, "Row count", $"COUNTA({ctx.Range(col)})", $"Counts non-blank values in {col.Name}, the most complete column.", ExcelVersionLevel.Excel2007);
                    }
                    else
                    {
                        Add(res, "Conditional count (COUNTIFS)", $"COUNTIFS({CriteriaPairs(r, ctx)})", "Counts rows meeting every condition.", ExcelVersionLevel.Excel2007);
                        Add(res, "Alternative (SUMPRODUCT)", $"SUMPRODUCT(--({string.Join("*", r.Conditions.Select(c => BoolExpr(c, ctx)))}))", "Counts using array logic.", ExcelVersionLevel.Excel2007);
                    }
                    break;

                case FormulaIntent.Average:
                    Add(res, r.Conditions.Count == 0 ? "Average" : "Conditional average (AVERAGEIFS)",
                        r.Conditions.Count == 0 ? $"AVERAGE({m})" : $"AVERAGEIFS({m},{CriteriaPairs(r, ctx)})",
                        $"Average of {r.Measure.Name}" + (r.Conditions.Count == 0 ? "." : " for matching rows. Returns #DIV/0! when nothing matches."), ExcelVersionLevel.Excel2007);
                    break;

                case FormulaIntent.Max:
                case FormulaIntent.Min:
                {
                    bool max = r.Intent == FormulaIntent.Max;
                    string fn = max ? "MAX" : "MIN";
                    if (r.Conditions.Count == 0) Add(res, max ? "Largest value" : "Smallest value", $"{fn}({m})", $"{(max ? "Largest" : "Smallest")} {r.Measure.Name}.", ExcelVersionLevel.Excel2007);
                    else
                    {
                        if (caps.Ifs) Add(res, $"{fn}IFS", $"{fn}IFS({m},{CriteriaPairs(r, ctx)})", $"{(max ? "Largest" : "Smallest")} {r.Measure.Name} among matching rows.", ExcelVersionLevel.Excel2019);
                        Add(res, "Compatible alternative (AGGREGATE)", $"AGGREGATE({(max ? 14 : 15)},6,{m}/({string.Join("*", r.Conditions.Select(c => BoolExpr(c, ctx)))}),1)",
                            "Divides by the conditions so non-matching rows become errors, which AGGREGATE option 6 ignores. Works in Excel 2010 and later without Ctrl+Shift+Enter.", ExcelVersionLevel.Excel2010);
                    }
                    break;
                }

                case FormulaIntent.CountDistinct:
                {
                    string g = ctx.Range(r.GroupBy);
                    if (caps.DynamicArrays)
                        Add(res, "Distinct count", r.Conditions.Count == 0 ? $"COUNTA(UNIQUE(FILTER({g},{g}<>\"\")))" : $"COUNTA(UNIQUE(FILTER({g},{Include(r, ctx, g)}*({g}<>\"\"))))",
                            $"Counts each distinct {r.GroupBy.Name} once, ignoring blanks. Returns #CALC! inside COUNTA if nothing matches.", ExcelVersionLevel.Excel2021);
                    if (r.Conditions.Count == 0)
                        Add(res, caps.DynamicArrays ? "Compatible alternative" : "Distinct count", $"SUMPRODUCT(({g}<>\"\")/COUNTIF({g},{g}&\"\"))",
                            "Classic distinct count. Slow above roughly 50,000 rows.", ExcelVersionLevel.Excel2007);
                    break;
                }

                case FormulaIntent.UniqueList:
                {
                    string g = ctx.Range(r.GroupBy);
                    if (!caps.DynamicArrays)
                    {
                        res.Warnings.Add("Distinct lists need dynamic arrays (Excel 2021 / Microsoft 365). Use a PivotTable on this column instead.");
                        break;
                    }
                    Add(res, "Sorted distinct list", r.Conditions.Count == 0 ? $"SORT(UNIQUE(FILTER({g},{g}<>\"\")))" : $"SORT(UNIQUE(FILTER({g},{Include(r, ctx, g)}*({g}<>\"\"),\"None\")))",
                        $"Spills every distinct {r.GroupBy.Name} once, sorted A to Z.", ExcelVersionLevel.Excel2021, spills: true);
                    break;
                }

                case FormulaIntent.Filter:
                    if (!caps.DynamicArrays)
                    {
                        res.Warnings.Add("FILTER needs Excel 2021 / Microsoft 365. Use Data > Filter (AutoFilter) with the same conditions instead.");
                        Add(res, "Matching row count", $"COUNTIFS({CriteriaPairs(r, ctx)})", "Counts the rows that meet the conditions.", ExcelVersionLevel.Excel2007);
                        break;
                    }
                    Add(res, "Filtered rows", $"FILTER({ctx.DataRange},{Include(r, ctx, ctx.DataRange)},\"No matching rows\")",
                        "Spills every row that meets all conditions. Insert it where there is empty space to the right and below.", ExcelVersionLevel.Excel2021, spills: true,
                        note: "Headers are not included; copy the header row above the result if needed.");
                    break;

                case FormulaIntent.Lookup:
                {
                    string key = ctx.Range(r.LookupKey), ret = ctx.Range(r.Measure);
                    if (caps.XLookup)
                        Add(res, "XLOOKUP", $"XLOOKUP({r.LookupValue},{key},{ret},\"Not found\")", $"Finds {r.LookupValue} in {r.LookupKey.Name} and returns {r.Measure.Name}; shows \"Not found\" when missing.", ExcelVersionLevel.Excel2021);
                    Add(res, caps.XLookup ? "Compatible alternative (INDEX/MATCH)" : "INDEX/MATCH", $"IFERROR(INDEX({ret},MATCH({r.LookupValue},{key},0)),\"Not found\")",
                        "Exact-match lookup that works in every Excel version.", ExcelVersionLevel.Excel2010);
                    break;
                }

                case FormulaIntent.Top:
                case FormulaIntent.Bottom:
                {
                    bool top = r.Intent == FormulaIntent.Top;
                    int n = Math.Max(1, r.N);
                    string data = ctx.DataRange;
                    string rows = r.Conditions.Count == 0 ? data : $"FILTER({data},{Include(r, ctx, data)})";
                    string by = r.Conditions.Count == 0 ? m : $"FILTER({m},{Include(r, ctx, m)})";
                    if (caps.ArrayShaping)
                        Add(res, $"{(top ? "Top" : "Bottom")} {n} rows", $"TAKE(SORTBY({rows},{by},{(top ? -1 : 1)}),{n})", $"Sorts rows by {r.Measure.Name} and keeps the first {n}.", ExcelVersionLevel.Excel2024, spills: true);
                    else if (caps.DynamicArrays)
                        Add(res, $"{(top ? "Top" : "Bottom")} {n} rows", $"INDEX(SORTBY({rows},{by},{(top ? -1 : 1)}),SEQUENCE(MIN({n},ROWS({by}))),SEQUENCE(1,COLUMNS({rows})))",
                            $"Sorts rows by {r.Measure.Name} and returns the first {n}.", ExcelVersionLevel.Excel2021, spills: true);
                    Add(res, $"{(top ? "Largest" : "Smallest")} value (k-th)", $"{(top ? "LARGE" : "SMALL")}({m},1)",
                        $"Returns the {(top ? "largest" : "smallest")} {r.Measure.Name}. Change 1 to 2, 3 ... {n} (or use ROWS($1:1) and fill down) for the next values.", ExcelVersionLevel.Excel2007);
                    break;
                }

                case FormulaIntent.Sort:
                    if (!caps.DynamicArrays) { res.Warnings.Add("SORT needs Excel 2021 / Microsoft 365. Use Data > Sort instead."); break; }
                    Add(res, "Sorted data", $"SORTBY({ctx.DataRange},{m},{(r.Descending ? -1 : 1)})", $"Returns all rows sorted by {r.Measure.Name}, largest first.", ExcelVersionLevel.Excel2021, spills: true);
                    break;

                case FormulaIntent.Duplicates:
                {
                    string g = ctx.Range(r.GroupBy);
                    if (caps.DynamicArrays)
                        Add(res, "List of duplicated values", $"LET(v,FILTER({g},{g}<>\"\"),u,UNIQUE(v),FILTER(u,COUNTIF({g},u)>1,\"No duplicates\"))",
                            $"Spills each {r.GroupBy.Name} that appears more than once.", ExcelVersionLevel.Excel2021, spills: true);
                    Add(res, "Number of rows with a duplicated value", $"SUMPRODUCT(({g}<>\"\")*(COUNTIF({g},{g})>1))",
                        $"Counts rows whose {r.GroupBy.Name} occurs more than once. Slow above roughly 50,000 rows.", ExcelVersionLevel.Excel2007);
                    break;
                }
            }

            if (res.Suggestions.Count == 0 && res.Warnings.Count == 0)
                res.Warnings.Add("No formula could be built for this request with the selected dataset.");
        }

        private static void BuildGrouped(FormulaRequest r, FormulaContext ctx, GenerationResult res)
        {
            var caps = ctx.Capabilities;
            string g = ctx.Range(r.GroupBy);
            string m = r.Measure != null ? ctx.Range(r.Measure) : null;
            string filter = r.Conditions.Count == 0 ? null : Include(r, ctx, g);
            string keys = filter == null ? $"UNIQUE(FILTER({g},{g}<>\"\"))" : $"UNIQUE(FILTER({g},{filter}*({g}<>\"\")))";
            string extra = r.Conditions.Count == 0 ? string.Empty : "," + CriteriaPairs(r, ctx);

            string agg; string fn; string label;
            switch (r.Intent)
            {
                case FormulaIntent.Count: agg = $"COUNTIFS({g},k{extra})"; fn = "COUNTA"; label = "Count"; break;
                case FormulaIntent.Average: agg = $"AVERAGEIFS({m},{g},k{extra})"; fn = "AVERAGE"; label = "Average " + r.Measure.Name; break;
                case FormulaIntent.Max: agg = $"MAXIFS({m},{g},k{extra})"; fn = "MAX"; label = "Max " + r.Measure.Name; break;
                case FormulaIntent.Min: agg = $"MINIFS({m},{g},k{extra})"; fn = "MIN"; label = "Min " + r.Measure.Name; break;
                default: agg = $"SUMIFS({m},{g},k{extra})"; fn = "SUM"; label = "Total " + r.Measure.Name; break;
            }

            bool isTop = r.Intent == FormulaIntent.Top || r.Intent == FormulaIntent.Bottom;
            int order = r.Intent == FormulaIntent.Bottom ? 1 : -1;
            string title = $"{r.GroupBy.Name}-wise {label}";

            if (caps.Level >= ExcelVersionLevel.Microsoft365 && !isTop && r.Intent != FormulaIntent.Count)
            {
                string values = r.Conditions.Count == 0 ? m : $"FILTER({m},{filter})";
                string rowsArg = r.Conditions.Count == 0 ? g : $"FILTER({g},{filter})";
                Add(res, title + " (GROUPBY)", $"GROUPBY({rowsArg},{values},{fn},0,1,-2)", $"Groups by {r.GroupBy.Name}, aggregates with {fn}, adds a grand total and sorts by the value.", ExcelVersionLevel.Microsoft365, spills: true);
            }
            if (caps.ArrayShaping)
            {
                string body = $"LET(k,{keys},v,{agg},s,SORTBY(HSTACK(k,v),v,{order}),{(isTop ? $"TAKE(s,{Math.Max(1, r.N)})" : "s")})";
                Add(res, isTop ? $"{(order < 0 ? "Top" : "Bottom")} {r.N} {r.GroupBy.Name} by {label}" : title, body,
                    $"Lists each {r.GroupBy.Name} with its {label.ToLowerInvariant()}, sorted {(order < 0 ? "largest" : "smallest")} first.", ExcelVersionLevel.Excel2024, spills: true);
            }
            else if (caps.DynamicArrays)
            {
                Add(res, title + " (spilled keys)", keys, $"Step 1: spills each {r.GroupBy.Name}. Then in the next column use the per-row formula below with the spill reference (e.g. =SUMIFS(...,{g},A2#)).", ExcelVersionLevel.Excel2021, spills: true);
            }

            // Per-row formula that works everywhere: assumes the group value is in the cell to the left.
            string perRow = Regex.Replace(agg, @",k(?=[,)])", ",$A2");
            Add(res, $"{label} for one {r.GroupBy.Name} (fill down)", perRow,
                $"Put a {r.GroupBy.Name} value in A2 (or change A2 to the cell holding it) and fill down. Works in every Excel version.", ExcelVersionLevel.Excel2007,
                note: "A PivotTable is usually the best way to build this summary; see the PivotTable assistant.");
        }
    }

    /// <summary>Small helpers so the Formulas module does not depend on the Analysis module.</summary>
    internal static class RoleHelper
    {
        public static ColumnProfile PrimaryMeasure(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Measure && c.Numeric != null && c.Tag != SemanticTag.Price)
                .OrderByDescending(c => MeasurePriority(c.Tag)).ThenByDescending(c => c.NumberCount).FirstOrDefault()
            ?? p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Measure);

        public static List<ColumnProfile> RankedCategories(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2).OrderBy(c => Math.Abs(c.DistinctCount - 12)).ToList();

        private static int MeasurePriority(SemanticTag t) => t switch
        {
            SemanticTag.Revenue => 6, SemanticTag.Amount => 5, SemanticTag.Salary => 4, SemanticTag.Expense => 4, SemanticTag.Quantity => 3, _ => 2
        };
    }
}
