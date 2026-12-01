using System.Collections.Generic;
using System.Linq;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;

namespace ExcelAI.Formulas
{
    /// <summary>Recommends ready-to-insert formulas built from the dataset's own columns and values.</summary>
    public sealed class FormulaRecommendationRule : IRecommendationRule
    {
        private readonly FormulaGenerator _generator = new FormulaGenerator();

        public string Id => "formulas.dataset";
        public string DisplayName => "Dataset formulas";
        public string Description => "Conditional totals, distinct lists and duplicate checks using the selected data's columns.";

        public IEnumerable<Recommendation> Evaluate(DatasetProfile profile, RecommendationContext context)
        {
            var ctx = FormulaContext.From(profile, context.Capabilities, context.TargetSheet);
            var measure = RoleHelper.PrimaryMeasure(profile);
            var category = profile.Columns
                .Where(c => c.Role == ColumnRole.Category && c.DistinctCount >= 2 && c.DistinctCount <= 200 && c.TopValues.Count > 0)
                .OrderByDescending(c => c.NonBlankCount).FirstOrDefault();

            if (measure != null && category != null)
            {
                var top = category.TopValues[0].Value;
                var req = new FormulaRequest { Intent = FormulaIntent.Sum, Measure = measure };
                req.Conditions.Add(new Condition { Column = category, Operator = ConditionOperator.Equal, Value = top });
                var rec = First(req, ctx, $"Total {measure.Name} for one {category.Name}",
                    $"SUMIFS totals {measure.Name} for a single {category.Name} (\"{top}\" is the most frequent value). Replace the text with a cell reference to reuse it.", 62);
                if (rec != null) yield return rec;
            }

            if (category != null && context.Capabilities.DynamicArrays)
            {
                var rec = First(new FormulaRequest { Intent = FormulaIntent.UniqueList, GroupBy = category }, ctx,
                    $"Distinct list of {category.Name}", $"Spills the {category.DistinctCount:N0} distinct {category.Name} values, sorted. Useful as row labels for a summary table.", 48);
                if (rec != null) yield return rec;
            }

            foreach (var id in profile.Columns.Where(c => c.Role == ColumnRole.Identifier && c.DuplicateValueCount > 0).Take(2))
            {
                var rec = First(new FormulaRequest { Intent = FormulaIntent.Duplicates, GroupBy = id }, ctx,
                    $"Find duplicate {id.Name} values", $"{id.Name} looks like an identifier but {id.DuplicateValueCount:N0} value(s) repeat. This formula lists them.", 70);
                if (rec != null) yield return rec;
            }

            if (measure != null && category != null && context.Capabilities.ArrayShaping)
            {
                var rec = First(new FormulaRequest { Intent = FormulaIntent.Top, N = 10, Measure = measure, GroupBy = category }, ctx,
                    $"Top 10 {category.Name} by {measure.Name}", $"Ranks each {category.Name} by total {measure.Name} in a single dynamic formula.", 55);
                if (rec != null) yield return rec;
            }
        }

        private Recommendation First(FormulaRequest req, FormulaContext ctx, string title, string why, double score)
        {
            var result = new GenerationResult();
            _generator.Build(req, ctx, result);
            var s = result.Suggestions.FirstOrDefault();
            if (s == null) return null;
            s.Title = title;
            return new Recommendation { Kind = RecommendationKind.Formula, Title = title, Explanation = why, Score = score, Formula = s };
        }
    }
}
