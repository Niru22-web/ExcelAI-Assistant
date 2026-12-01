using System;
using System.Linq;
using ExcelAI.Core.Models;

namespace ExcelAI.Analysis
{
    /// <summary>Assigns an analytical role and business tag to each profiled column, with a reason.</summary>
    public static class RoleClassifier
    {
        public static void Classify(ColumnProfile c, int rowCount)
        {
            var tag = SemanticDictionary.TagForHeader(c.Name);
            c.Tag = tag;
            int nonBlank = c.NonBlankCount - c.ErrorCount;

            switch (c.DataType)
            {
                case ColumnDataType.Empty:
                    Set(c, ColumnRole.Unknown, "Column is empty.");
                    return;

                case ColumnDataType.Boolean:
                    Set(c, ColumnRole.Flag, "Contains TRUE/FALSE values.");
                    return;

                case ColumnDataType.Date:
                    c.Tag = SemanticTag.Date;
                    Set(c, ColumnRole.Date, "Values are formatted as dates.");
                    return;

                case ColumnDataType.Number:
                    ClassifyNumber(c, tag, nonBlank);
                    return;

                default:
                    ClassifyText(c, tag, nonBlank);
                    return;
            }
        }

        private static void ClassifyNumber(ColumnProfile c, SemanticTag tag, int nonBlank)
        {
            var s = c.Numeric;
            if (tag == SemanticTag.Identifier)
            {
                Set(c, ColumnRole.Identifier, "Header indicates an identifier (ID/code/number).");
                return;
            }
            if (tag == SemanticTag.Period || (s != null && s.AllIntegers && s.Min >= 1900 && s.Max <= 2100 && c.DistinctCount <= 50 && !SemanticDictionary.IsMeasureTag(tag)))
            {
                c.Tag = SemanticTag.Period;
                Set(c, ColumnRole.Category, "Whole numbers that represent a period (year/month).");
                return;
            }
            if (SemanticDictionary.IsMeasureTag(tag))
            {
                Set(c, ColumnRole.Measure, $"Numeric values and the header suggests {tag.ToString().ToLowerInvariant()}.");
                return;
            }
            if (s != null && s.AllIntegers && nonBlank > 20 && c.DistinctCount == nonBlank && !c.DistinctCapped &&
                Math.Abs(s.Max - s.Min + 1 - nonBlank) < 0.5)
            {
                c.Tag = SemanticTag.Identifier;
                Set(c, ColumnRole.Identifier, "Unique sequential whole numbers, typical of a serial number.");
                return;
            }
            if (SemanticDictionary.IsCategoryTag(tag) || (s != null && s.AllIntegers && c.DistinctCount <= 12 && nonBlank > 50 && tag == SemanticTag.None))
            {
                if (tag == SemanticTag.None) c.Tag = SemanticTag.Category;
                Set(c, ColumnRole.Category, "Numeric codes with few distinct values, better used for grouping than summing.");
                return;
            }
            if (c.Tag == SemanticTag.None) c.Tag = SemanticTag.Amount;
            Set(c, ColumnRole.Measure, "Numeric values suitable for totals and averages.");
        }

        private static void ClassifyText(ColumnProfile c, SemanticTag tag, int nonBlank)
        {
            double ratio = c.DistinctRatio;
            if (tag == SemanticTag.Identifier)
            {
                Set(c, ColumnRole.Identifier, "Header indicates an identifier (ID/code/number).");
                return;
            }
            if (tag == SemanticTag.Description)
            {
                Set(c, ColumnRole.FreeText, "Header indicates descriptive or contact text.");
                return;
            }
            if (c.DatesStoredAsText > 0 && c.DatesStoredAsText >= 0.9 * c.TextCount)
            {
                c.Tag = SemanticTag.Date;
                Set(c, ColumnRole.Category, "Dates stored as text. Convert them to real dates to group by month.");
                return;
            }
            if (c.NumbersStoredAsText > 0 && c.NumbersStoredAsText >= 0.9 * c.TextCount && SemanticDictionary.IsMeasureTag(tag))
            {
                Set(c, ColumnRole.FreeText, "Numbers stored as text. Convert them to numbers before totalling.");
                return;
            }

            bool categoryHeader = SemanticDictionary.IsCategoryTag(tag);
            if (nonBlank > 20 && ratio >= 0.9 && !categoryHeader)
            {
                bool codeLike = c.TopValues.Count > 0 && c.TopValues.All(v => v.Value.Length <= 24 && v.Value.Any(char.IsDigit));
                if (codeLike)
                {
                    c.Tag = SemanticTag.Identifier;
                    Set(c, ColumnRole.Identifier, "Nearly every value is unique and code-like.");
                }
                else Set(c, ColumnRole.FreeText, "Nearly every value is unique; not useful for grouping.");
                return;
            }

            if (c.DistinctCount <= 1000 && (ratio <= 0.5 || nonBlank <= 20) || categoryHeader && c.DistinctCount <= 5000 && ratio <= 0.8)
            {
                if (c.Tag == SemanticTag.None) c.Tag = SemanticTag.Category;
                Set(c, ColumnRole.Category, $"{c.DistinctCount:N0} distinct values repeated across rows; suitable for grouping.");
                return;
            }
            Set(c, ColumnRole.FreeText, "Many distinct text values.");
        }

        private static void Set(ColumnProfile c, ColumnRole role, string reason)
        {
            c.Role = role;
            c.RoleReason = reason;
        }

        /// <summary>The most business-relevant numeric column: revenue/amount first, then by fill rate.</summary>
        public static ColumnProfile PrimaryMeasure(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Measure && c.Numeric != null && c.Tag != SemanticTag.Price)
                .OrderByDescending(c => SemanticDictionary.MeasurePriority(c.Tag))
                .ThenByDescending(c => c.NumberCount)
                .ThenBy(c => c.Index)
                .FirstOrDefault()
            ?? p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Measure && c.Numeric != null);

        /// <summary>Category columns ordered by usefulness as PivotTable row fields.</summary>
        public static System.Collections.Generic.List<ColumnProfile> RankedCategories(DatasetProfile p) =>
            p.Columns.Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2)
                .OrderByDescending(c => CategoryScore(c, p.RowCount))
                .ToList();

        public static double CategoryScore(ColumnProfile c, int rows)
        {
            double score = SemanticDictionary.CategoryPriority(c.Tag) * 10;
            // Sweet spot for a readable PivotTable is roughly 3 to 40 groups.
            if (c.DistinctCount >= 3 && c.DistinctCount <= 40) score += 20;
            else if (c.DistinctCount <= 200) score += 10;
            else score -= 10;
            score += 10 * c.FillRate(rows);
            return score;
        }
    }
}
