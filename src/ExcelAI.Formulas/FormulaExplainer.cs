using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Core.Models;

namespace ExcelAI.Formulas
{
    public sealed class ArgumentExplanation
    {
        public string Name { get; set; }
        public string Value { get; set; }
        public string Meaning { get; set; }
        public string Display => $"{Name} = {Value}" + (string.IsNullOrEmpty(Meaning) ? string.Empty : "  (" + Meaning + ")");
    }

    public sealed class ExplanationStep
    {
        public int Number { get; set; }
        public string FunctionName { get; set; }
        public string Expression { get; set; }
        public string Description { get; set; }
        public List<ArgumentExplanation> Arguments { get; set; } = new List<ArgumentExplanation>();
        public string Header => $"Step {Number}: {FunctionName}";
    }

    public sealed class FormulaExplanation
    {
        public string Formula { get; set; }
        public string Summary { get; set; }
        public List<ExplanationStep> Steps { get; set; } = new List<ExplanationStep>();
        public List<string> References { get; set; } = new List<string>();
        public List<FunctionInfo> FunctionsUsed { get; set; } = new List<FunctionInfo>();
        public ExcelVersionLevel RequiredLevel { get; set; }
    }

    /// <summary>Explains a formula step by step, innermost calculations first.</summary>
    public sealed class FormulaExplainer
    {
        private readonly FunctionLibrary _library;

        public FormulaExplainer(FunctionLibrary library) => _library = library ?? throw new ArgumentNullException(nameof(library));

        public FormulaExplanation Explain(string formula)
        {
            var root = FormulaParser.Parse(formula);
            return Explain(root, formula);
        }

        public FormulaExplanation Explain(FormulaNode root, string formula)
        {
            var result = new FormulaExplanation { Formula = "=" + root.Render() };
            var stepOf = new Dictionary<FormulaNode, int>();
            BuildSteps(root, result, stepOf);

            result.References = root.SelfAndDescendants()
                .Where(n => n is ReferenceNode || (n is BinaryNode b && b.Operator == ":"))
                .Where(n => !(n is ReferenceNode) || !IsPartOfRange(root, n))
                .Select(n => n.Render())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            var functions = root.SelfAndDescendants().OfType<FunctionNode>().Select(f => _library.Find(f.Name)).Where(f => f != null)
                .GroupBy(f => f.Name).Select(g => g.First()).ToList();
            result.FunctionsUsed = functions;
            result.RequiredLevel = functions.Count == 0 ? ExcelVersionLevel.Excel2007 : functions.Max(f => f.MinLevel);
            result.Summary = Summarize(root, stepOf);
            return result;
        }

        private static bool IsPartOfRange(FormulaNode root, FormulaNode reference) =>
            root.SelfAndDescendants().OfType<BinaryNode>().Any(b => b.Operator == ":" && (b.Left == reference || b.Right == reference));

        private void BuildSteps(FormulaNode node, FormulaExplanation result, Dictionary<FormulaNode, int> stepOf)
        {
            foreach (var child in node.Children) BuildSteps(child, result, stepOf);
            if (!(node is FunctionNode fn)) return;

            var info = _library.Find(fn.Name);
            int number = result.Steps.Count + 1;
            stepOf[fn] = number;
            var step = new ExplanationStep
            {
                Number = number,
                FunctionName = fn.Name,
                Expression = Shorten(fn.Render()),
                Description = Sentence(fn, info, stepOf) ?? info?.Description ?? $"{fn.Name} is not in the built-in function library (it may be a named LAMBDA or an add-in function)."
            };
            for (int i = 0; i < fn.Arguments.Count; i++)
            {
                var arg = fn.Arguments[i];
                if (arg is MissingNode) continue;
                step.Arguments.Add(new ArgumentExplanation
                {
                    Name = info?.ArgumentName(i) ?? "argument " + (i + 1),
                    Value = Shorten(arg.Render()),
                    Meaning = Describe(arg, stepOf)
                });
            }
            result.Steps.Add(step);
        }

        private static string Shorten(string s) => s.Length <= 120 ? s : s.Substring(0, 117) + "...";

        /// <summary>Plain description of what an argument is.</summary>
        internal static string Describe(FormulaNode n, Dictionary<FormulaNode, int> stepOf)
        {
            switch (n)
            {
                case FunctionNode f when stepOf.TryGetValue(f, out int s): return $"result of step {s}";
                case StringNode str: return str.Value.Length == 0 ? "empty text" : (str.Value.IndexOfAny(new[] { '*', '?' }) >= 0 ? "text pattern with wildcards" : null);
                case NumberNode _: return null;
                case BoolNode b: return b.Value ? "yes / exact" : "no / exact match when used as a lookup flag";
                case ReferenceNode r: return r.Text.Contains("[") ? "table column reference" : "cell";
                case BinaryNode b when b.Operator == ":": return "range";
                case BinaryNode b when IsComparison(b.Operator): return $"TRUE/FALSE test: {b.Left.Render()} {OperatorWords(b.Operator)} {b.Right.Render()}";
                case BinaryNode b when b.Operator == "*": return LooksLikeConditions(b) ? "rows where all conditions are TRUE (AND)" : "multiplication";
                case BinaryNode b when b.Operator == "+": return LooksLikeConditions(b) ? "rows where any condition is TRUE (OR)" : "addition";
                case BinaryNode b when b.Operator == "&": return "joined text";
                case ParenNode p: return Describe(p.Inner, stepOf);
                case ArrayNode _: return "array constant";
                case NameNode nm: return "named value or LET/LAMBDA variable " + nm.Name;
                default: return null;
            }
        }

        private static bool IsComparison(string op) => op == "=" || op == "<>" || op == "<" || op == ">" || op == "<=" || op == ">=";

        private static bool LooksLikeConditions(BinaryNode b)
        {
            bool Cond(FormulaNode x) => x is ParenNode p && (p.Inner is BinaryNode ib && IsComparison(ib.Operator) || p.Inner is FunctionNode)
                                        || x is BinaryNode bb && (bb.Operator == "*" || bb.Operator == "+") && LooksLikeConditions(bb);
            return Cond(b.Left) && Cond(b.Right);
        }

        private static string OperatorWords(string op) => op switch
        {
            "=" => "equals",
            "<>" => "is not equal to",
            "<" => "is less than",
            ">" => "is greater than",
            "<=" => "is at most",
            ">=" => "is at least",
            _ => op
        };

        private static string A(FunctionNode f, int i) => i < f.Arguments.Count && !(f.Arguments[i] is MissingNode) ? f.Arguments[i].Render() : null;

        /// <summary>Natural sentence for well-known functions; null falls back to the library description.</summary>
        private static string Sentence(FunctionNode f, FunctionInfo info, Dictionary<FormulaNode, int> stepOf)
        {
            string Pairs(int start)
            {
                var parts = new List<string>();
                for (int i = start; i + 1 < f.Arguments.Count; i += 2)
                    parts.Add($"{A(f, i)} matches {A(f, i + 1)}");
                return string.Join(" and ", parts);
            }

            switch (f.Name)
            {
                case "SUMIFS": return $"Adds the values in {A(f, 0)} for rows where {Pairs(1)}.";
                case "COUNTIFS": return $"Counts rows where {Pairs(0)}.";
                case "AVERAGEIFS": return $"Averages {A(f, 0)} for rows where {Pairs(1)}.";
                case "MAXIFS": return $"Returns the largest value in {A(f, 0)} among rows where {Pairs(1)}.";
                case "MINIFS": return $"Returns the smallest value in {A(f, 0)} among rows where {Pairs(1)}.";
                case "SUMIF": return f.Arguments.Count >= 3 ? $"Adds {A(f, 2)} where {A(f, 0)} matches {A(f, 1)}." : $"Adds the cells in {A(f, 0)} that match {A(f, 1)}.";
                case "COUNTIF": return $"Counts cells in {A(f, 0)} that match {A(f, 1)}.";
                case "XLOOKUP":
                    return $"Looks for {A(f, 0)} in {A(f, 1)} and returns the matching value from {A(f, 2)}" +
                           (A(f, 3) != null ? $"; if nothing is found it returns {A(f, 3)}." : "; returns #N/A if nothing is found.");
                case "VLOOKUP":
                {
                    bool exact = A(f, 3) is string r && (r == "FALSE" || r == "0");
                    return $"Looks for {A(f, 0)} in the first column of {A(f, 1)} and returns column {A(f, 2)} of that table, " +
                           (exact ? "using an exact match." : "using an APPROXIMATE match (the first column must be sorted ascending; use FALSE for exact).");
                }
                case "MATCH":
                    return $"Finds the position of {A(f, 0)} within {A(f, 1)}" +
                           (A(f, 2) == "0" ? " (exact match)." : " (approximate match; the list must be sorted unless match_type is 0).");
                case "XMATCH": return $"Finds the position of {A(f, 0)} within {A(f, 1)} (exact match unless match_mode says otherwise).";
                case "INDEX": return $"Returns the item at row {A(f, 1)}" + (A(f, 2) != null ? $", column {A(f, 2)}" : string.Empty) + $" of {A(f, 0)}.";
                case "FILTER": return $"Returns the rows of {A(f, 0)} where {Describe(f.Arguments.Count > 1 ? f.Arguments[1] : new MissingNode(), stepOf) ?? A(f, 1)}" +
                                      (A(f, 2) != null ? $"; shows {A(f, 2)} when no rows match." : "; returns #CALC! when no rows match.");
                case "UNIQUE": return $"Lists each distinct value of {A(f, 0)} once.";
                case "SORT": return $"Sorts {A(f, 0)}" + (A(f, 1) != null ? $" by column {A(f, 1)}" : string.Empty) + (A(f, 2) == "-1" ? " in descending order." : " in ascending order.");
                case "SORTBY": return $"Sorts {A(f, 0)} by the values in {A(f, 1)}" + (A(f, 2) == "-1" ? " (largest first)." : " (smallest first).");
                case "TAKE": return $"Keeps the first {A(f, 1)} row(s) of {A(f, 0)}" + (A(f, 1)?.StartsWith("-") == true ? " (negative counts take from the end)." : ".");
                case "DROP": return $"Removes {A(f, 1)} row(s) from {A(f, 0)}.";
                case "HSTACK": return "Places the given arrays side by side into one array.";
                case "VSTACK": return "Stacks the given arrays on top of each other into one array.";
                case "IF": return $"If {A(f, 0)} is TRUE returns {A(f, 1) ?? "TRUE"}, otherwise returns {A(f, 2) ?? "FALSE"}.";
                case "IFERROR": return $"Calculates {A(f, 0)}; if that produces any error, returns {A(f, 1)} instead.";
                case "IFNA": return $"Calculates {A(f, 0)}; if that is #N/A, returns {A(f, 1)} instead.";
                case "SUMPRODUCT": return f.Arguments.Count == 1
                    ? $"Evaluates {A(f, 0)} for every row and adds up the results (a conditional sum/count without helper columns)."
                    : "Multiplies the arrays item by item and adds up the products.";
                case "LET":
                {
                    var names = new List<string>();
                    for (int i = 0; i + 1 < f.Arguments.Count; i += 2) names.Add(A(f, i));
                    return $"Names intermediate results ({string.Join(", ", names)}) so each is calculated once, then returns {A(f, f.Arguments.Count - 1)}.";
                }
                case "LAMBDA": return "Defines a custom calculation with parameters " + string.Join(", ", f.Arguments.Take(f.Arguments.Count - 1).Select(a => a.Render())) + ".";
                case "SCAN": return $"Starts at {A(f, 0)} and walks through {A(f, 1)}, returning every running result (for example a running total).";
                case "SUM": return "Adds " + string.Join(", ", f.Arguments.Select(a => a.Render())) + ".";
                default: return null;
            }
        }

        private static string Summarize(FormulaNode root, Dictionary<FormulaNode, int> stepOf)
        {
            switch (root)
            {
                case FunctionNode f when stepOf.TryGetValue(f, out int s):
                    return stepOf.Count == 1 ? $"The formula is a single {f.Name} calculation." : $"The final result comes from {f.Name} (step {s}), which uses the results of the earlier steps.";
                case BinaryNode b:
                    return $"The formula combines two parts with '{b.Operator}': {Shorten(b.Left.Render())} and {Shorten(b.Right.Render())}.";
                case ReferenceNode r: return $"The formula returns the value of {r.Text}.";
                case ParenNode p: return Summarize(p.Inner, stepOf);
                default: return "The formula returns a constant value.";
            }
        }
    }
}
