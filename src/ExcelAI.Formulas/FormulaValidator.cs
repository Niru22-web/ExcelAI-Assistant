using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;

namespace ExcelAI.Formulas
{
    public enum IssueSeverity { Error, Warning, Suggestion }

    public sealed class FormulaIssue
    {
        public IssueSeverity Severity { get; set; }
        public string Title { get; set; }
        public string Detail { get; set; }
        /// <summary>A rewritten formula the user can insert instead, when one can be produced safely.</summary>
        public string SuggestedFormula { get; set; }
        public bool HasSuggestion => !string.IsNullOrEmpty(SuggestedFormula);
    }

    public sealed class FormulaCheckResult
    {
        public string Formula { get; set; }
        public bool IsValid => Issues.All(i => i.Severity != IssueSeverity.Error);
        public List<FormulaIssue> Issues { get; } = new List<FormulaIssue>();
        public FormulaExplanation Explanation { get; set; }
        public int? ErrorPosition { get; set; }
    }

    /// <summary>
    /// Static checks: syntax, argument counts, version compatibility, volatility, performance and
    /// rewrite opportunities (VLOOKUP to XLOOKUP, nested IF to IFS, repeated expressions to LET...).
    /// </summary>
    public sealed class FormulaValidator
    {
        private static readonly HashSet<string> FullColumnFriendly = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "SUM", "SUMIF", "SUMIFS", "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "AVERAGE", "AVERAGEIF", "AVERAGEIFS",
            "MAX", "MIN", "MAXIFS", "MINIFS", "VLOOKUP", "HLOOKUP", "XLOOKUP", "MATCH", "XMATCH", "INDEX", "LOOKUP", "COUNTBLANK", "SUBTOTAL", "AGGREGATE", "TRIMRANGE"
        };

        private static readonly Regex CellPart = new Regex(@"^(?<sheet>(?:'[^']+'|[^!']+)!)?(?<c>\$?[A-Za-z]{1,3})(?<r>\$?\d*)$", RegexOptions.Compiled);
        private static readonly Regex WholeColumn = new Regex(@"^(?:(?:'[^']+'|[^!']+)!)?\$?[A-Za-z]{1,3}$", RegexOptions.Compiled);

        private readonly FunctionLibrary _library;
        private readonly FormulaExplainer _explainer;

        public FormulaValidator(FunctionLibrary library)
        {
            _library = library ?? throw new ArgumentNullException(nameof(library));
            _explainer = new FormulaExplainer(library);
        }

        public FormulaCheckResult Check(string formula, ExcelCapabilities target)
        {
            var result = new FormulaCheckResult { Formula = formula };
            if (string.IsNullOrWhiteSpace(formula))
            {
                result.Issues.Add(new FormulaIssue { Severity = IssueSeverity.Error, Title = "No formula", Detail = "Enter a formula that starts with =." });
                return result;
            }

            FormulaNode root;
            try
            {
                root = FormulaParser.Parse(formula);
                result.Explanation = _explainer.Explain(root, formula);
            }
            catch (FormulaSyntaxException ex)
            {
                result.ErrorPosition = ex.Position;
                result.Issues.Add(new FormulaIssue { Severity = IssueSeverity.Error, Title = "Syntax error", Detail = ex.Message + $" (near character {ex.Position + 1})." });
                return result;
            }

            var letNames = CollectLocalNames(root);
            CheckFunctions(root, target, letNames, result);
            CheckWholeColumns(root, null, result);
            SuggestLookupRewrites(root, target, result);
            SuggestIfs(root, target, result);
            SuggestLet(root, target, result);
            SuggestMisc(root, target, result);
            return result;
        }

        private static HashSet<string> CollectLocalNames(FormulaNode root)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var f in root.SelfAndDescendants().OfType<FunctionNode>())
            {
                if (f.Name == "LET") for (int i = 0; i + 1 < f.Arguments.Count; i += 2) if (f.Arguments[i] is NameNode n) names.Add(n.Name);
                if (f.Name == "LAMBDA") foreach (var a in f.Arguments.Take(f.Arguments.Count - 1)) if (a is NameNode n) names.Add(n.Name);
            }
            return names;
        }

        private void CheckFunctions(FormulaNode root, ExcelCapabilities target, HashSet<string> localNames, FormulaCheckResult result)
        {
            var seenVolatile = new HashSet<string>();
            var seenCompat = new HashSet<string>();
            foreach (var f in root.SelfAndDescendants().OfType<FunctionNode>())
            {
                var info = _library.Find(f.Name);
                if (info == null)
                {
                    if (localNames.Contains(f.Name)) continue;
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Warning,
                        Title = $"Unknown function {f.Name}",
                        Detail = $"{f.Name} is not a built-in function this assistant knows. If it is not a named LAMBDA or add-in function, Excel will show #NAME?. Check the spelling."
                    });
                    continue;
                }

                int n = f.Arguments.Count;
                if (n < info.MinArgs)
                    result.Issues.Add(new FormulaIssue { Severity = IssueSeverity.Error, Title = $"{f.Name} needs more arguments", Detail = $"{f.Name} requires at least {info.MinArgs} argument(s) but has {n}. Syntax: {info.Syntax}" });
                else if (n > info.MaxArgs)
                    result.Issues.Add(new FormulaIssue { Severity = IssueSeverity.Error, Title = $"{f.Name} has too many arguments", Detail = $"{f.Name} accepts at most {info.MaxArgs} argument(s) but has {n}. Syntax: {info.Syntax}" });
                else if ((f.Name.EndsWith("IFS") && f.Name != "IFS" && ((f.Name == "COUNTIFS" ? n : n - 1) % 2 != 0)))
                    result.Issues.Add(new FormulaIssue { Severity = IssueSeverity.Error, Title = $"{f.Name} criteria are unpaired", Detail = "Each criteria_range must be followed by its criteria." });

                if (target != null && info.MinLevel > target.Level && seenCompat.Add(f.Name))
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Error,
                        Title = $"{f.Name} is not available in {target.Level.DisplayName()}",
                        Detail = $"{f.Name} requires {info.MinLevel.DisplayName()} or later. Users on older Excel will see #NAME?."
                    });

                if (info.Volatile && seenVolatile.Add(f.Name))
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Warning,
                        Title = $"{f.Name} is volatile",
                        Detail = $"{f.Name} recalculates whenever anything in the workbook changes, which slows large workbooks." +
                                 (f.Name == "OFFSET" ? " Prefer INDEX(range,start):INDEX(range,end) or an Excel Table for dynamic ranges." :
                                  f.Name == "INDIRECT" ? " Prefer direct references, CHOOSE or XLOOKUP over sheet names where possible." : string.Empty)
                    });

                if (f.Name == "VLOOKUP" && (n < 4 || IsTrue(f.Arguments[3])))
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Warning,
                        Title = "VLOOKUP uses approximate match",
                        Detail = "Without FALSE as the last argument VLOOKUP returns the nearest smaller match from sorted data, which silently returns wrong values for IDs and names. Use FALSE for an exact match."
                    });
                if (f.Name == "MATCH" && (n < 3 || !(f.Arguments[2] is NumberNode m && m.Text == "0")))
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Warning,
                        Title = "MATCH uses approximate match",
                        Detail = "MATCH defaults to match_type 1, which requires ascending data. Use 0 as the third argument for an exact match."
                    });
            }
        }

        private static bool IsTrue(FormulaNode n) => n is BoolNode b && b.Value || n is NumberNode num && num.Text != "0" || n is MissingNode;

        private void CheckWholeColumns(FormulaNode node, FunctionNode parent, FormulaCheckResult result, bool directArgument = false)
        {
            if (node is BinaryNode b && b.Operator == ":" && IsWholeColumn(b))
            {
                // Whole columns are fine as direct arguments of functions that only scan the used range.
                if (!(directArgument && parent != null && FullColumnFriendly.Contains(parent.Name)))
                {
                    if (!result.Issues.Any(i => i.Title.StartsWith("Whole-column reference")))
                        result.Issues.Add(new FormulaIssue
                        {
                            Severity = IssueSeverity.Warning,
                            Title = "Whole-column reference in an array calculation",
                            Detail = $"{b.Render()} makes {(parent != null ? parent.Name : "this expression")} evaluate over 1,048,576 rows. Limit the range to the data (for example A2:A5000) or use an Excel Table reference."
                        });
                }
                return;
            }
            var fn = node as FunctionNode;
            foreach (var c in node.Children)
                CheckWholeColumns(c, fn ?? parent, result, directArgument: fn != null);
        }

        private static bool IsWholeColumn(BinaryNode b) =>
            WholeColumn.IsMatch(b.Left.Render()) && WholeColumn.IsMatch(b.Right.Render());

        // ---- Rewrites ------------------------------------------------------------------------

        private static bool TrySplitRange(FormulaNode n, out string sheet, out string c1, out string r1, out string c2, out string r2)
        {
            sheet = c1 = r1 = c2 = r2 = null;
            if (!(n is BinaryNode b) || b.Operator != ":") return false;
            var m1 = CellPart.Match(b.Left.Render());
            var m2 = CellPart.Match(b.Right.Render());
            if (!m1.Success || !m2.Success) return false;
            sheet = m1.Groups["sheet"].Value;
            c1 = m1.Groups["c"].Value; r1 = m1.Groups["r"].Value;
            c2 = m2.Groups["c"].Value; r2 = m2.Groups["r"].Value;
            return true;
        }

        private static string OffsetColumn(string col, int offset)
        {
            bool abs = col.StartsWith("$");
            int number = Core.Utilities.ExcelAddress.ColumnNumber(col.TrimStart('$')) + offset;
            return (abs ? "$" : string.Empty) + Core.Utilities.ExcelAddress.ColumnLetter(number);
        }

        /// <summary>Builds XLOOKUP / INDEX-MATCH equivalents of VLOOKUP(value, A2:D100, n, FALSE).</summary>
        internal static bool TryConvertVlookup(FunctionNode v, ExcelCapabilities target, string ifNotFound, out string formula)
        {
            formula = null;
            if (v.Name != "VLOOKUP" || v.Arguments.Count < 3) return false;
            if (!(v.Arguments[2] is NumberNode colNode)) return false;
            if (!TrySplitRange(v.Arguments[1], out var sheet, out var c1, out var r1, out var c2, out var r2)) return false;
            int col = (int)colNode.Value;
            int width = Core.Utilities.ExcelAddress.ColumnNumber(c2.TrimStart('$')) - Core.Utilities.ExcelAddress.ColumnNumber(c1.TrimStart('$')) + 1;
            if (col < 1 || col > width) return false;
            bool exact = v.Arguments.Count >= 4 && !IsTrue(v.Arguments[3]);
            string lookup = sheet + c1 + r1 + ":" + c1 + r2;
            string retCol = OffsetColumn(c1, col - 1);
            string ret = sheet + retCol + r1 + ":" + retCol + r2;
            string value = v.Arguments[0].Render();

            if (target == null || target.XLookup)
            {
                var args = new List<string> { value, lookup, ret };
                if (ifNotFound != null || !exact) args.Add(ifNotFound ?? string.Empty);
                if (!exact) args.Add("-1");
                formula = "XLOOKUP(" + string.Join(",", args) + ")";
            }
            else
            {
                formula = $"INDEX({ret},MATCH({value},{lookup},{(exact ? "0" : "1")}))";
                if (ifNotFound != null) formula = $"IFERROR({formula},{ifNotFound})";
            }
            return true;
        }

        private static void SuggestLookupRewrites(FormulaNode root, ExcelCapabilities target, FormulaCheckResult result)
        {
            string full = root.Render();
            // IFERROR(VLOOKUP(...), x) -> XLOOKUP(..., x)
            foreach (var ie in root.SelfAndDescendants().OfType<FunctionNode>().Where(f => (f.Name == "IFERROR" || f.Name == "IFNA") && f.Arguments.Count == 2))
            {
                if (ie.Arguments[0] is FunctionNode inner && inner.Name == "VLOOKUP" &&
                    TryConvertVlookup(inner, target, ie.Arguments[1].Render(), out var rewritten))
                {
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Suggestion,
                        Title = target == null || target.XLookup ? "Replace IFERROR(VLOOKUP) with XLOOKUP" : "Replace VLOOKUP with INDEX/MATCH",
                        Detail = "XLOOKUP has a built-in 'if not found' value, does not break when columns are inserted and only hides missing matches (IFERROR also hides genuine errors).",
                        SuggestedFormula = "=" + full.Replace(ie.Render(), rewritten)
                    });
                    return;
                }
            }
            foreach (var v in root.SelfAndDescendants().OfType<FunctionNode>().Where(f => f.Name == "VLOOKUP"))
            {
                if (TryConvertVlookup(v, target, null, out var rewritten))
                {
                    result.Issues.Add(new FormulaIssue
                    {
                        Severity = IssueSeverity.Suggestion,
                        Title = target == null || target.XLookup ? "Use XLOOKUP instead of VLOOKUP" : "Use INDEX/MATCH instead of VLOOKUP",
                        Detail = "The rewrite references only the two columns it needs, so it keeps working when columns are inserted and recalculates faster.",
                        SuggestedFormula = "=" + full.Replace(v.Render(), rewritten)
                    });
                    return;
                }
            }
        }

        private static void SuggestIfs(FormulaNode root, ExcelCapabilities target, FormulaCheckResult result)
        {
            foreach (var f in root.SelfAndDescendants().OfType<FunctionNode>().Where(x => x.Name == "IF"))
            {
                var chain = new List<FunctionNode>();
                FormulaNode cur = f;
                while (cur is FunctionNode ff && ff.Name == "IF" && ff.Arguments.Count >= 2)
                {
                    chain.Add(ff);
                    cur = ff.Arguments.Count == 3 ? ff.Arguments[2] : null;
                }
                if (chain.Count < 3) continue;

                bool canIfs = target == null || target.Ifs;
                string suggestion = null;
                if (canIfs)
                {
                    var parts = new List<string>();
                    foreach (var c in chain) { parts.Add(c.Arguments[0].Render()); parts.Add(c.Arguments[1] is MissingNode ? "0" : c.Arguments[1].Render()); }
                    parts.Add("TRUE");
                    parts.Add(cur == null ? "FALSE" : cur is MissingNode ? "0" : cur.Render());
                    suggestion = "=" + root.Render().Replace(f.Render(), "IFS(" + string.Join(",", parts) + ")");
                }
                result.Issues.Add(new FormulaIssue
                {
                    Severity = IssueSeverity.Suggestion,
                    Title = $"{chain.Count} nested IF functions",
                    Detail = canIfs
                        ? "IFS lists each condition and result in order, which is easier to read and maintain. For many fixed values consider a lookup table with XLOOKUP."
                        : "Deeply nested IFs are hard to maintain. Consider a small lookup table with INDEX/MATCH or VLOOKUP.",
                    SuggestedFormula = suggestion
                });
                return;
            }
        }

        private static void SuggestLet(FormulaNode root, ExcelCapabilities target, FormulaCheckResult result)
        {
            if (target != null && !target.Let) return;
            if (root is FunctionNode top && top.Name == "LET") return;
            var repeated = root.Descendants().OfType<FunctionNode>()
                .Select(f => f.Render())
                .Where(t => t.Length >= 12)
                .GroupBy(t => t)
                .Where(g => g.Count() >= 2)
                .Select(g => g.Key)
                .OrderByDescending(t => t.Length)
                .FirstOrDefault();
            if (repeated == null) return;
            var body = root.Render().Replace(repeated, "part_1");
            result.Issues.Add(new FormulaIssue
            {
                Severity = IssueSeverity.Suggestion,
                Title = "Repeated calculation can be named with LET",
                Detail = $"{(repeated.Length > 60 ? repeated.Substring(0, 57) + "..." : repeated)} is calculated more than once. LET calculates it once and makes the formula easier to read.",
                SuggestedFormula = $"=LET(part_1,{repeated},{body})"
            });
        }

        private static void SuggestMisc(FormulaNode root, ExcelCapabilities target, FormulaCheckResult result)
        {
            var fns = root.SelfAndDescendants().OfType<FunctionNode>().ToList();
            if (fns.Any(f => f.Name == "CONCATENATE"))
                result.Issues.Add(new FormulaIssue
                {
                    Severity = IssueSeverity.Suggestion,
                    Title = "CONCATENATE is a legacy function",
                    Detail = target == null || target.Ifs ? "Use the & operator, CONCAT, or TEXTJOIN (which can add delimiters and skip blanks)." : "Use the & operator to join text."
                });
            if (fns.Any(f => f.Name == "HLOOKUP") && (target == null || target.XLookup))
                result.Issues.Add(new FormulaIssue { Severity = IssueSeverity.Suggestion, Title = "Use XLOOKUP instead of HLOOKUP", Detail = "XLOOKUP works horizontally too and defaults to exact match." });
            if (fns.Any(f => f.Name == "SUMPRODUCT" && f.Arguments.Count == 1 && f.Arguments[0] is BinaryNode b && b.Operator == "*"))
                result.Issues.Add(new FormulaIssue
                {
                    Severity = IssueSeverity.Suggestion,
                    Title = "Conditional SUMPRODUCT may be replaceable by SUMIFS",
                    Detail = "When every condition is a simple equality or comparison on a column, SUMIFS/COUNTIFS calculate much faster on large ranges."
                });
            if (fns.Any(f => f.Name == "SUM" && f.Arguments.Count == 1 && f.Arguments[0] is FunctionNode i && i.Name == "IF"))
                result.Issues.Add(new FormulaIssue
                {
                    Severity = IssueSeverity.Suggestion,
                    Title = "SUM(IF(...)) array formula",
                    Detail = "SUMIFS gives the same result without an array calculation and works in every Excel version since 2007."
                });
        }

        /// <summary>What an error value in a cell usually means and how to fix it.</summary>
        public static string ExplainErrorValue(string error)
        {
            switch ((error ?? string.Empty).ToUpperInvariant())
            {
                case "#N/A": return "#N/A: a lookup (XLOOKUP, VLOOKUP, MATCH) did not find the value. Check for extra spaces, numbers stored as text, or a missing key. Wrap with IFNA or use XLOOKUP's if_not_found argument to show a friendly value.";
                case "#VALUE!": return "#VALUE!: a calculation received the wrong type, typically text where a number or date was expected. Look for numbers stored as text or stray spaces.";
                case "#REF!": return "#REF!: the formula refers to cells that were deleted or a range outside the sheet. Re-point the reference.";
                case "#DIV/0!": return "#DIV/0!: division by zero or by an empty cell. Use IF(divisor=0,0,value/divisor) or IFERROR.";
                case "#NAME?": return "#NAME?: Excel does not recognise a function or name. Check spelling, quotes around text, or whether the function exists in this Excel version.";
                case "#NUM!": return "#NUM!: a numeric problem, such as an impossible calculation or a result too large. Check the inputs.";
                case "#NULL!": return "#NULL!: a space was used between two ranges that do not intersect. Use a comma or colon instead.";
                case "#SPILL!": return "#SPILL!: a dynamic array result has no room to spill. Clear the cells below/right of the formula.";
                case "#CALC!": return "#CALC!: a calculation such as FILTER returned an empty array. Supply the if_empty argument.";
                default: return null;
            }
        }
    }
}
