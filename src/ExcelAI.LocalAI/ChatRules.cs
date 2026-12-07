using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;

namespace ExcelAI.LocalAI
{
    /// <summary>
    /// Rules for questions about time (forecast, trend / growth, comparing two periods), "which X has the highest Y"
    /// and short follow-ups to the previous answer ("now only for Pune", "same by month"). Returns null when the
    /// text is not one of these, so the general rules can answer.
    /// </summary>
    internal static class ChatRules
    {
        private const string MonthWords = "january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sept|sep|oct|nov|dec";
        private const string NumberWords = @"\d{1,2}|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|eighteen|twenty four";
        private const string CountNouns = @"\b(count|how many|number of|no of|transactions?|orders?|records?|rows?|entries|bills?|invoices?|visits?|cases?|tickets?|patients?|customers?|bookings?|enquir(?:y|ies)|leads?)\b";
        private const string ForecastWords = @"\b(forecast\w*|predict\w*|projections?|outlook)\b";
        private const string TrendWords = @"\b(trend\w*|growth|grow(?:ing|n|s)?|month on month|month over month|mom|m o m|year on year|year over year|yoy|y o y|quarter on quarter|quarter over quarter|qoq|week on week|monthly|by month|month wise|per month|each month|every month|over time|weekly|by week|week wise|per week|daily|by day|day wise|date wise|per day|quarterly|by quarter|quarter wise|per quarter|yearly|annual(?:ly)?|by year|year wise|per year)\b";

        public static string Normalize(string text) =>
            " " + Regex.Replace(Regex.Replace((text ?? string.Empty).ToLowerInvariant().Trim(), @"(?<=[a-z])-(?=[a-z])", " "), @"\s+", " ") + " ";

        public static AssistantAction Interpret(string text, IntentContext context, FormulaGenerator generator)
        {
            var p = context?.Profile;
            if (p == null) return null;
            string t = Normalize(text);
            if (context.Previous != null)
            {
                var f = FollowUp(text, t, context, generator);
                if (f != null) return f;
            }
            if (Regex.IsMatch(t, @"\b(formula|function|pivot)\b")) return null;
            return Forecast(text, t, context, generator)
                ?? Compare(text, t, context, generator)
                ?? Trend(text, t, context, generator)
                ?? Ranking(text, t, context, generator);
        }

        // ---- Forecast ----------------------------------------------------------------------------------

        private static AssistantAction Forecast(string text, string t, IntentContext ctx, FormulaGenerator gen)
        {
            bool words = Regex.IsMatch(t, ForecastWords);
            bool future = Regex.IsMatch(t, @"\b(next|coming|upcoming|following|future)\b") && Regex.IsMatch(t, @"\b(will|expect\w*|estimate\w*|likely|project\w*|going to)\b");
            if (!words && !future) return null;
            var a = new AssistantAction { Action = "Forecast", Request = text };
            string rest = Horizon(t, ctx.Profile, a);
            rest = Regex.Replace(rest, ForecastWords + @"|\b(what will|will be|expected|estimate\w*|likely|going to|be)\b", " ");
            Fill(a, rest, t, ctx, gen, keepGroup: true);
            return a;
        }

        /// <summary>Reads "next 6 months", "next year", "for 2027", "quarterly" into Horizon / Period and returns the text without them.</summary>
        internal static string Horizon(string t, DatasetProfile p, AssistantAction a)
        {
            string period = PeriodWord(t);
            var m = Regex.Match(t, @"\b(?:next|coming|upcoming|following|future|for (?:the )?next)\s+(?:(" + NumberWords + @")\s+)?(day|week|month|quarter|year)s?\b");
            if (!m.Success) m = Regex.Match(t, @"\b(" + NumberWords + @")\s+(day|week|month|quarter|year)s?\b");
            if (m.Success)
            {
                int n = m.Groups[1].Success && m.Groups[1].Value.Length > 0 ? Num(m.Groups[1].Value) : 1;
                string unit = m.Groups[2].Value;
                if (unit == "year" && period != "year") { period = "month"; n *= 12; }
                else if (unit == "quarter" && period != "quarter" && !m.Groups[1].Success) { period = "month"; n = 3; }
                else period = unit;
                a.Horizon = Math.Max(1, Math.Min(60, n));
                t = t.Remove(m.Index, m.Length).Insert(m.Index, " ");
            }
            else
            {
                var y = Regex.Match(t, @"\b(?:for|in|of|till|until|upto|up to|through|by end of|end of)\s+(20\d\d)\b");
                var last = DateColumn(p)?.Dates?.Max;
                if (y.Success && last.HasValue)
                {
                    int year = int.Parse(y.Groups[1].Value, CultureInfo.InvariantCulture);
                    int months = (year - last.Value.Year) * 12 + (12 - last.Value.Month);
                    if (months > 0)
                    {
                        a.Horizon = Math.Min(60, months);
                        period = "month";
                        t = t.Remove(y.Index, y.Length).Insert(y.Index, " ");
                    }
                }
            }
            a.Period = period;
            return t;
        }

        private static string PeriodWord(string t)
        {
            if (Regex.IsMatch(t, @"\b(daily|by day|day wise|date wise|per day|each day|day on day)\b")) return "day";
            if (Regex.IsMatch(t, @"\b(weekly|by week|week wise|per week|each week|week on week|week over week)\b")) return "week";
            if (Regex.IsMatch(t, @"\b(quarterly|by quarter|quarter wise|per quarter|each quarter|quarter on quarter|quarter over quarter|qoq)\b")) return "quarter";
            if (Regex.IsMatch(t, @"\b(yearly|annual(?:ly)?|by year|year wise|per year|each year|year on year|year over year|yoy|y o y)\b")) return "year";
            if (Regex.IsMatch(t, @"\b(monthly|by month|month wise|per month|each month|every month|month on month|month over month|mom|m o m)\b")) return "month";
            return null;
        }

        private static int Num(string s)
        {
            if (int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n)) return n;
            switch (s)
            {
                case "one": return 1; case "two": return 2; case "three": return 3; case "four": return 4; case "five": return 5; case "six": return 6;
                case "seven": return 7; case "eight": return 8; case "nine": return 9; case "ten": return 10; case "eleven": return 11; case "twelve": return 12;
                case "eighteen": return 18; case "twenty four": return 24;
            }
            return 1;
        }

        // ---- Trend / growth -------------------------------------------------------------------------------

        private static AssistantAction Trend(string text, string t, IntentContext ctx, FormulaGenerator gen)
        {
            if (!Regex.IsMatch(t, TrendWords)) return null;
            if (Regex.IsMatch(t, @"\b(report|mis|dashboard|duplicat\w*)\b")) return null;
            var a = new AssistantAction { Action = "Trend", Request = text, Period = PeriodWord(t) ?? "month" };
            string rest = Regex.Replace(t, TrendWords, " ");
            Fill(a, rest, t, ctx, gen, keepGroup: true);
            return a;
        }

        // ---- Compare two periods ----------------------------------------------------------------------

        private static AssistantAction Compare(string text, string t, IntentContext ctx, FormulaGenerator gen)
        {
            var tokens = PeriodTokens(t, ctx.Profile, out string rest);
            if (tokens.Count < 2) return null;
            bool compareWords = Regex.IsMatch(t, @"\b(compare\w*|vs|versus|against|than|growth|grow\w*|change\w*|difference|differ|increase\w*|decrease\w*|drop\w*|up or down)\b|\bv/s\b|\bvs\.");
            if (!compareWords && Regex.IsMatch(t, @"\b(between|from|to|till|until)\b")) return null;   // a date range, not a comparison
            var a = new AssistantAction { Action = "ComparePeriods", Request = text };
            a.Values.AddRange(tokens.Take(4));
            rest = Regex.Replace(rest, @"\b(compare\w*|vs|versus|against|than|with|and|between|v/s)\b", " ");
            Fill(a, rest, t, ctx, gen, keepGroup: true);
            return a;
        }

        /// <summary>
        /// Periods named in the text, in order, as values <see cref="ActionValidator.TryPeriodRange"/> reads:
        /// "this month" / "last year" (relative to the newest date in the data), "Q1 2026", "FY 2025-26", "March 2026", "Mar" (latest March in the data), "2026-03", "2025".
        /// </summary>
        internal static List<string> PeriodTokens(string t, DatasetProfile p, out string rest)
        {
            var found = new List<(int index, string value)>();
            var masked = t;
            var anchor = DateColumn(p)?.Dates?.Max ?? DateTime.Today;
            void Take(string pattern, Func<Match, string> make)
            {
                foreach (Match m in Regex.Matches(masked, pattern))
                {
                    var v = make(m);
                    if (v == null) continue;
                    found.Add((m.Index, v));
                    masked = masked.Substring(0, m.Index) + new string(' ', m.Length) + masked.Substring(m.Index + m.Length);
                }
            }
            string Ym(DateTime d) => d.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            string Yq(DateTime d) => $"{d.Year}-Q{(d.Month - 1) / 3 + 1}";
            int Fy(DateTime d) => d.Month >= 4 ? d.Year : d.Year - 1;
            int Year(string y) { int n = int.Parse(y, CultureInfo.InvariantCulture); return n < 100 ? 2000 + n : n; }

            Take(@"\b(this|current|last|previous|prev|past|same)\s+(month|quarter|year|fy|financial year)(?:'s)?(?:\s+last year)?\b", m =>
            {
                bool back = m.Groups[1].Value != "this" && m.Groups[1].Value != "current";
                if (m.Groups[1].Value == "same") return null;
                switch (m.Groups[2].Value)
                {
                    case "month": return Ym(anchor.AddMonths(back ? -1 : 0));
                    case "quarter": return Yq(anchor.AddMonths(back ? -3 : 0));
                    case "year": return (anchor.Year - (back ? 1 : 0)).ToString(CultureInfo.InvariantCulture);
                    default: return "FY" + (Fy(anchor) - (back ? 1 : 0)).ToString(CultureInfo.InvariantCulture);
                }
            });
            Take(@"\bq([1-4])\s*(?:fy\s*)?'?(\d{4}|\d{2})\b", m => $"{Year(m.Groups[2].Value)}-Q{m.Groups[1].Value}");
            Take(@"\b(\d{4})\s*-?\s*q([1-4])\b", m => $"{m.Groups[1].Value}-Q{m.Groups[2].Value}");
            Take(@"\b(?:fy|financial year)\s*'?(\d{4}|\d{2})(?:\s*[-/]\s*(\d{2,4}))?\b", m => "FY" + Year(m.Groups[1].Value).ToString(CultureInfo.InvariantCulture));
            Take(@"\b(20\d\d)-(0[1-9]|1[0-2])\b", m => $"{m.Groups[1].Value}-{m.Groups[2].Value}");
            Take(@"\b(" + MonthWords + @")\b[\s,'-]*(\d{4}|'\d{2})?\b", m =>
            {
                string w = m.Groups[1].Value;
                if (w == "may" && !m.Groups[2].Success) return null;   // "may" is usually the verb
                int month = DateTime.ParseExact(w.Substring(0, 3), "MMM", CultureInfo.InvariantCulture).Month;
                int year = m.Groups[2].Success ? Year(m.Groups[2].Value.TrimStart('\'')) : (month <= anchor.Month ? anchor.Year : anchor.Year - 1);
                return $"{year}-{month:00}";
            });
            Take(@"\b(19\d\d|20\d\d)\b", m => m.Groups[1].Value);

            rest = masked;
            var list = new List<string>();
            foreach (var v in found.OrderBy(x => x.index).Select(x => x.value))
                if (!list.Contains(v)) list.Add(v);
            return list;
        }

        // ---- Which X has the highest Y ----------------------------------------------------------------

        private static AssistantAction Ranking(string text, string t, IntentContext ctx, FormulaGenerator gen)
        {
            if (!Regex.IsMatch(t, @"\b(which|what|who|whose)\b")) return null;
            var dir = Regex.Match(t, @"\b(highest|most|maximum|max|top|best|largest|biggest|greatest|leading|lowest|least|minimum|min|worst|smallest|fewest|bottom|weakest)\b");
            if (!dir.Success) return null;
            var p = ctx.Profile;
            var a = new AssistantAction { Action = "Summarize", Request = text, TopN = 5 };
            if (Regex.IsMatch(dir.Value, "^(lowest|least|minimum|min|worst|smallest|fewest|bottom|weakest)$")) a.Order = "asc";
            Fill(a, t, t, ctx, gen, keepGroup: false);
            if (a.GroupBy == null)
            {
                var conditionCols = new HashSet<string>(a.Conditions.Select(c => c.Column), StringComparer.OrdinalIgnoreCase);
                var cat = RuleBasedIntentEngine.MentionedColumns(t, p)
                    .FirstOrDefault(c => (c.Role == ColumnRole.Category || c.Role == ColumnRole.Identifier) && !conditionCols.Contains(c.Name));
                if (cat == null) return null;
                a.GroupBy = cat.Name;
            }
            if (a.Measure == null && a.Aggregation != "count") a.Measure = ActionValidator.PrimaryMeasure(p)?.Name;
            if (a.Measure == null) a.Aggregation = "count";
            return a;
        }

        // ---- Follow-ups ---------------------------------------------------------------------------------

        private static readonly ActionType[] FollowUpTypes =
            { ActionType.Calculate, ActionType.Summarize, ActionType.Trend, ActionType.ComparePeriods, ActionType.Forecast, ActionType.FilterRows, ActionType.CreatePivot };

        private static AssistantAction FollowUp(string text, string t, IntentContext ctx, FormulaGenerator gen)
        {
            var prev = ctx.Previous;
            var p = ctx.Profile;
            if (!ActionValidator.TryParseAction(prev.Action, out var type) || !FollowUpTypes.Contains(type)) return null;
            int words = t.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length;
            bool cue = Regex.IsMatch(t, @"^\s*(now|and|also|then|same|what about|how about|only|just|but|instead|ok|okay|so|split|break)\b")
                    || Regex.IsMatch(t, @"\b(the same|same thing|same but|same for|same by|instead|as well|only\s*\??\s*$)")
                    || Regex.IsMatch(t, @"\b(forecast|predict|chart|pivot)\s+(it|this|that|them|these)\b");
            if (!cue && words > 3) return null;
            if (Regex.IsMatch(t, @"\b(duplicat\w*|formula|dashboard|report|clean)\b")) return null;

            var a = prev.Clone();
            a.Request = text;
            bool changed = false, onlyConditions = true;

            var parsed = Understand(t, ctx, gen);
            if (Regex.IsMatch(t, @"\b(all (of )?(them|the data|rows|data)|without (any )?filters?|remove (the )?filters?|clear (the )?filters?|no filters?|overall|everything)\b"))
            {
                a.Conditions.Clear(); changed = true;
            }

            // Forecast / comparison / period changes.
            if (Regex.IsMatch(t, ForecastWords) || Regex.IsMatch(t, @"\bnext\s+(" + NumberWords + @")?\s*(day|week|month|quarter|year)s?\b"))
            {
                a.Action = "Forecast"; Horizon(t, p, a); changed = true; onlyConditions = false;
            }
            else
            {
                var tokens = PeriodTokens(t, p, out _);
                if (tokens.Count >= 2)
                {
                    a.Action = "ComparePeriods"; a.Values.Clear(); a.Values.AddRange(tokens.Take(4)); changed = true; onlyConditions = false;
                    parsed?.Conditions.RemoveAll(c => c.Column != null && string.Equals(c.Column, DateColumn(p)?.Name, StringComparison.OrdinalIgnoreCase));
                }
                else
                {
                    var period = PeriodWord(t);
                    if (period != null || Regex.IsMatch(t, @"\b(trend|growth|over time)\b"))
                    {
                        if (type != ActionType.Forecast) a.Action = "Trend";
                        a.Period = period ?? a.Period ?? "month";
                        changed = true; onlyConditions = false;
                    }
                }
            }

            if (parsed != null)
            {
                // New conditions replace the old ones on the same column.
                foreach (var c in parsed.Conditions)
                {
                    a.Conditions.RemoveAll(x => string.Equals(x.Column, c.Column, StringComparison.OrdinalIgnoreCase) && (x.Op == c.Op || x.Op == "=" || IsDateOp(x.Op) && IsDateOp(c.Op)));
                    changed = true;
                }
                // Keep the replacement conditions together (a date window is two conditions on one column).
                a.Conditions.AddRange(parsed.Conditions);

                if (parsed.GroupBy != null && !string.Equals(parsed.GroupBy, a.GroupBy, StringComparison.OrdinalIgnoreCase))
                {
                    a.GroupBy = parsed.GroupBy; changed = true; onlyConditions = false;
                    if (a.Action == "Calculate" || a.Action == "FilterRows") a.Action = "Summarize";
                }
                if (parsed.Measure != null && !string.Equals(parsed.Measure, a.Measure, StringComparison.OrdinalIgnoreCase))
                {
                    a.Measure = parsed.Measure; changed = true; onlyConditions = false;
                    if (a.Aggregation == "count") a.Aggregation = "sum";
                    if (a.Action == "FilterRows") a.Action = "Calculate";
                }
            }
            var agg = Regex.Match(t, @"\b(average|avg|mean|count|how many|number of|sum|total|maximum|max|minimum|min)\b");
            if (agg.Success && !Regex.IsMatch(t, @"\b(per|monthly|weekly|daily|yearly|quarterly) average\b|\baverage per\b"))
            {
                string value = agg.Value switch { "average" or "avg" or "mean" => "average", "count" or "how many" or "number of" => "count", "maximum" or "max" => "max", "minimum" or "min" => "min", _ => "sum" };
                if (value != (a.Aggregation ?? "sum")) { a.Aggregation = value; changed = true; onlyConditions = false; }
                if (value == "count") a.Measure = null;
                if (a.Action == "FilterRows") a.Action = "Calculate";
            }
            var top = Regex.Match(t, @"\b(top|bottom|highest|lowest|best|worst)\s+(\d{1,3})\b");
            if (top.Success && a.GroupBy != null)
            {
                a.TopN = int.Parse(top.Groups[2].Value, CultureInfo.InvariantCulture);
                a.Order = Regex.IsMatch(top.Groups[1].Value, "bottom|lowest|worst") ? "asc" : null;
                if (a.Action != "Summarize" && a.Action != "CreatePivot") a.Action = "Summarize";
                changed = true;   // "top 3" on its own is still a follow-up
            }
            if (Regex.IsMatch(t, @"\b(pivot|pivottable)\b") && a.GroupBy != null) { a.Action = "CreatePivot"; changed = true; onlyConditions = false; }
            if (Regex.IsMatch(t, @"\b(show|list) (the |those |these )?rows\b")) { a.Action = "FilterRows"; changed = true; onlyConditions = false; }

            if (!changed) return null;
            if (!cue && !onlyConditions) return null;   // a short new question, not a follow-up
            return a;
        }

        private static bool IsDateOp(string op) => op == ">=" || op == "<" || op == ">" || op == "<=";

        // ---- Shared ------------------------------------------------------------------------------------

        private sealed class Parsed
        {
            public string Measure, GroupBy;
            public List<ActionCondition> Conditions = new List<ActionCondition>();
        }

        /// <summary>Columns, group-by and conditions named in the text, using the formula generator's reading.</summary>
        private static Parsed Understand(string t, IntentContext ctx, FormulaGenerator gen)
        {
            var p = ctx.Profile;
            var res = new GenerationResult();
            FormulaRequest req;
            try { req = gen.Understand("count " + t.Trim(), FormulaContext.From(p, ctx.Capabilities, p.Region?.SheetName), res); }
            catch (Exception) { return null; }
            if (req == null) return null;
            bool guessed = res.Warnings.Any(w => w.StartsWith("No numeric column was named", StringComparison.Ordinal));
            var parsed = new Parsed { Measure = !guessed && req.Measure?.DataType == ColumnDataType.Number ? req.Measure.Name : null, GroupBy = req.GroupBy?.Name };
            parsed.Conditions.AddRange(req.Conditions.Select(RuleBasedIntentEngine.ToActionCondition));
            return parsed;
        }

        private static void Fill(AssistantAction a, string rest, string full, IntentContext ctx, FormulaGenerator gen, bool keepGroup)
        {
            var parsed = Understand(rest, ctx, gen);
            if (parsed != null)
            {
                a.Measure = parsed.Measure;
                if (keepGroup || a.GroupBy == null) a.GroupBy = parsed.GroupBy;
                a.Conditions.AddRange(parsed.Conditions);
            }
            bool perPeriodAverage = Regex.IsMatch(full, @"\b(per|a|each|every) (day|week|month|quarter|year)\b|\b(monthly|weekly|daily|yearly|quarterly) average\b|\baverage (monthly|weekly|daily|yearly|quarterly)\b");
            if (Regex.IsMatch(full, @"\b(average|avg|mean)\b") && !(perPeriodAverage && a.Action != "Summarize")) a.Aggregation = "average";
            else if (a.Measure == null && Regex.IsMatch(full, CountNouns)) a.Aggregation = "count";
            else if (Regex.IsMatch(full, @"\b(count|how many|number of)\b")) { a.Aggregation = "count"; a.Measure = null; }
            else a.Aggregation = "sum";
        }

        internal static ColumnProfile DateColumn(DatasetProfile p) =>
            p?.Columns.Where(c => c.Role == ColumnRole.Date && c.Dates != null).OrderByDescending(c => c.NonBlankCount).FirstOrDefault();
    }
}
