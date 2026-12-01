using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelAI.Formulas
{
    public enum TokenType { Number, String, Bool, Error, Reference, Name, Function, Operator, OpenParen, CloseParen, Comma, Semicolon, OpenBrace, CloseBrace, Spill, End }

    public sealed class Token
    {
        public Token(TokenType type, string text, int position) { Type = type; Text = text; Position = position; }
        public TokenType Type { get; }
        public string Text { get; }
        public int Position { get; }
        public override string ToString() => $"{Type}:{Text}";
    }

    public sealed class FormulaSyntaxException : Exception
    {
        public FormulaSyntaxException(string message, int position) : base(message) { Position = position; }
        /// <summary>0-based character position in the formula (excluding the leading '=').</summary>
        public int Position { get; }
    }

    /// <summary>Tokenizer for A1-style Excel formulas, including structured references, sheet names, arrays and spill refs.</summary>
    public static class FormulaTokenizer
    {
        private static readonly string[] ErrorLiterals = { "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!" };
        private static readonly Regex CellRef = new Regex(@"^(?:(?:'[^']+(?:''[^']*)*'|[^!]+)!)?\$?[A-Za-z]{1,3}\$?\d{1,7}$", RegexOptions.Compiled);
        private static readonly Regex ColumnOrRowRef = new Regex(@"^(?:(?:'[^']+'|[^!]+)!)?(\$?[A-Za-z]{1,3}|\$?\d{1,7})$", RegexOptions.Compiled);

        public static List<Token> Tokenize(string formula)
        {
            if (formula == null) throw new ArgumentNullException(nameof(formula));
            string s = formula.Trim();
            if (s.StartsWith("=")) s = s.Substring(1);
            var tokens = new List<Token>();
            int i = 0;
            while (i < s.Length)
            {
                char ch = s[i];
                if (char.IsWhiteSpace(ch)) { i++; continue; }
                int start = i;

                if (ch == '"')
                {
                    var sb = new StringBuilder();
                    i++;
                    while (true)
                    {
                        if (i >= s.Length) throw new FormulaSyntaxException("Text is missing its closing quote (\").", start);
                        if (s[i] == '"')
                        {
                            if (i + 1 < s.Length && s[i + 1] == '"') { sb.Append('"'); i += 2; continue; }
                            i++;
                            break;
                        }
                        sb.Append(s[i++]);
                    }
                    tokens.Add(new Token(TokenType.String, sb.ToString(), start));
                    continue;
                }

                if (ch == '#')
                {
                    var err = ErrorLiterals.FirstOrDefault(e => string.Compare(s, i, e, 0, e.Length, StringComparison.OrdinalIgnoreCase) == 0);
                    if (err != null) { tokens.Add(new Token(TokenType.Error, err, start)); i += err.Length; continue; }
                    if (tokens.Count > 0 && (tokens[tokens.Count - 1].Type == TokenType.Reference || tokens[tokens.Count - 1].Type == TokenType.Name || tokens[tokens.Count - 1].Type == TokenType.CloseParen))
                    {
                        tokens.Add(new Token(TokenType.Spill, "#", start)); i++; continue;
                    }
                    throw new FormulaSyntaxException("Unrecognised error value or '#' character.", start);
                }

                if (char.IsDigit(ch) || (ch == '.' && i + 1 < s.Length && char.IsDigit(s[i + 1])))
                {
                    // Could be a number or a row range like 1:1 (handled by the ':' operator in the parser).
                    while (i < s.Length && (char.IsDigit(s[i]) || s[i] == '.')) i++;
                    if (i < s.Length && (s[i] == 'E' || s[i] == 'e') && i + 1 < s.Length &&
                        (char.IsDigit(s[i + 1]) || ((s[i + 1] == '+' || s[i + 1] == '-') && i + 2 < s.Length && char.IsDigit(s[i + 2]))))
                    {
                        i += 2;
                        while (i < s.Length && char.IsDigit(s[i])) i++;
                    }
                    // A number immediately followed by letters/'!' is part of an identifier (e.g. sheet 2019Data!A1).
                    if (i < s.Length && (char.IsLetter(s[i]) || s[i] == '_' || s[i] == '!'))
                    {
                        i = start;
                        tokens.Add(ReadIdentifier(s, ref i));
                        continue;
                    }
                    tokens.Add(new Token(TokenType.Number, s.Substring(start, i - start), start));
                    continue;
                }

                if (ch == '\'')
                {
                    // Quoted sheet name: 'Sales Data'!A1
                    i++;
                    while (true)
                    {
                        if (i >= s.Length) throw new FormulaSyntaxException("Sheet name is missing its closing quote (').", start);
                        if (s[i] == '\'')
                        {
                            if (i + 1 < s.Length && s[i + 1] == '\'') { i += 2; continue; }
                            i++;
                            break;
                        }
                        i++;
                    }
                    if (i >= s.Length || s[i] != '!') throw new FormulaSyntaxException("A quoted sheet name must be followed by '!'.", start);
                    i++;
                    int refStart = i;
                    var rest = ReadIdentifier(s, ref i);
                    tokens.Add(new Token(TokenType.Reference, s.Substring(start, refStart - start) + rest.Text, start));
                    continue;
                }

                if (ch == '@' && (i + 1 >= s.Length || s[i + 1] != '['))
                {
                    // Implicit intersection operator, e.g. =@A2:A10 or =@INDEX(...)
                    tokens.Add(new Token(TokenType.Operator, "@", start)); i++; continue;
                }

                if (char.IsLetter(ch) || ch == '_' || ch == '$' || ch == '\\' || ch == '[')
                {
                    tokens.Add(ReadIdentifier(s, ref i));
                    continue;
                }

                switch (ch)
                {
                    case '(': tokens.Add(new Token(TokenType.OpenParen, "(", start)); i++; continue;
                    case ')': tokens.Add(new Token(TokenType.CloseParen, ")", start)); i++; continue;
                    case ',': tokens.Add(new Token(TokenType.Comma, ",", start)); i++; continue;
                    case ';': tokens.Add(new Token(TokenType.Semicolon, ";", start)); i++; continue;
                    case '{': tokens.Add(new Token(TokenType.OpenBrace, "{", start)); i++; continue;
                    case '}': tokens.Add(new Token(TokenType.CloseBrace, "}", start)); i++; continue;
                    case '+': case '-': case '*': case '/': case '^': case '&': case '%': case ':': case '=':
                        tokens.Add(new Token(TokenType.Operator, ch.ToString(), start)); i++; continue;
                    case '<':
                        if (i + 1 < s.Length && (s[i + 1] == '=' || s[i + 1] == '>')) { tokens.Add(new Token(TokenType.Operator, s.Substring(i, 2), start)); i += 2; }
                        else { tokens.Add(new Token(TokenType.Operator, "<", start)); i++; }
                        continue;
                    case '>':
                        if (i + 1 < s.Length && s[i + 1] == '=') { tokens.Add(new Token(TokenType.Operator, ">=", start)); i += 2; }
                        else { tokens.Add(new Token(TokenType.Operator, ">", start)); i++; }
                        continue;
                }
                throw new FormulaSyntaxException($"Unexpected character '{ch}'.", start);
            }
            tokens.Add(new Token(TokenType.End, string.Empty, s.Length));
            return tokens;
        }

        private static Token ReadIdentifier(string s, ref int i)
        {
            int start = i;
            int depth = 0;
            while (i < s.Length)
            {
                char c = s[i];
                if (c == '[') { depth++; i++; continue; }
                if (c == ']') { if (depth == 0) break; depth--; i++; continue; }
                if (depth > 0)
                {
                    if (c == '\'' && i + 1 < s.Length) { i += 2; continue; } // escaped char in structured reference
                    i++;
                    continue;
                }
                if (char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '$' || c == '\\' || c == '!' || c == '@' || c == '?') { i++; continue; }
                break;
            }
            if (depth > 0) throw new FormulaSyntaxException("A structured reference is missing its closing ']'.", start);
            string text = s.Substring(start, i - start);
            if (text.Length == 0) throw new FormulaSyntaxException("Expected a name or reference.", start);

            int peek = i;
            while (peek < s.Length && s[peek] == ' ') peek++;
            if (peek < s.Length && s[peek] == '(' && !text.Contains("!") && !text.Contains("["))
            {
                i = peek;
                return new Token(TokenType.Function, text, start);
            }
            if (string.Equals(text, "TRUE", StringComparison.OrdinalIgnoreCase) || string.Equals(text, "FALSE", StringComparison.OrdinalIgnoreCase))
                return new Token(TokenType.Bool, text.ToUpperInvariant(), start);
            if (CellRef.IsMatch(text) || text.Contains("[") || text.Contains("!")) return new Token(TokenType.Reference, text, start);
            return new Token(TokenType.Name, text, start);
        }

        internal static bool IsColumnOrRow(string text) => ColumnOrRowRef.IsMatch(text);
    }

    // ---- AST -------------------------------------------------------------------------------

    public abstract class FormulaNode
    {
        public abstract string Render();
        public virtual IEnumerable<FormulaNode> Children => Enumerable.Empty<FormulaNode>();
        public IEnumerable<FormulaNode> Descendants()
        {
            foreach (var c in Children)
            {
                yield return c;
                foreach (var d in c.Descendants()) yield return d;
            }
        }
        public IEnumerable<FormulaNode> SelfAndDescendants() => new[] { this }.Concat(Descendants());
        public override string ToString() => Render();
    }

    public sealed class NumberNode : FormulaNode
    {
        public NumberNode(string text) { Text = text; }
        public string Text { get; }
        public double Value => double.Parse(Text, CultureInfo.InvariantCulture);
        public override string Render() => Text;
    }

    public sealed class StringNode : FormulaNode
    {
        public StringNode(string value) { Value = value; }
        public string Value { get; }
        public override string Render() => "\"" + Value.Replace("\"", "\"\"") + "\"";
    }

    public sealed class BoolNode : FormulaNode
    {
        public BoolNode(bool value) { Value = value; }
        public bool Value { get; }
        public override string Render() => Value ? "TRUE" : "FALSE";
    }

    public sealed class ErrorNode : FormulaNode
    {
        public ErrorNode(string text) { Text = text; }
        public string Text { get; }
        public override string Render() => Text;
    }

    public sealed class ReferenceNode : FormulaNode
    {
        public ReferenceNode(string text) { Text = text; }
        public string Text { get; }
        public override string Render() => Text;
    }

    public sealed class NameNode : FormulaNode
    {
        public NameNode(string name) { Name = name; }
        public string Name { get; }
        public override string Render() => Name;
    }

    public sealed class MissingNode : FormulaNode
    {
        public override string Render() => string.Empty;
    }

    public sealed class FunctionNode : FormulaNode
    {
        public FunctionNode(string name, List<FormulaNode> args) { RawName = name; Arguments = args; }
        public string RawName { get; }
        /// <summary>Upper-case name without _xlfn./_xlws. prefixes.</summary>
        public string Name => FunctionNames.Canonical(RawName);
        public List<FormulaNode> Arguments { get; }
        public override IEnumerable<FormulaNode> Children => Arguments;
        public override string Render() => Name + "(" + string.Join(",", Arguments.Select(a => a.Render())) + ")";
    }

    /// <summary>Invocation of an expression result, e.g. LAMBDA(x,x+1)(5).</summary>
    public sealed class CallNode : FormulaNode
    {
        public CallNode(FormulaNode target, List<FormulaNode> args) { Target = target; Arguments = args; }
        public FormulaNode Target { get; }
        public List<FormulaNode> Arguments { get; }
        public override IEnumerable<FormulaNode> Children => new[] { Target }.Concat(Arguments);
        public override string Render() => Target.Render() + "(" + string.Join(",", Arguments.Select(a => a.Render())) + ")";
    }

    public sealed class BinaryNode : FormulaNode
    {
        public BinaryNode(string op, FormulaNode left, FormulaNode right) { Operator = op; Left = left; Right = right; }
        public string Operator { get; }
        public FormulaNode Left { get; }
        public FormulaNode Right { get; }
        public override IEnumerable<FormulaNode> Children => new[] { Left, Right };
        public override string Render() => Operator == ":" ? Left.Render() + ":" + Right.Render() : Left.Render() + Operator + Right.Render();
    }

    public sealed class UnaryNode : FormulaNode
    {
        public UnaryNode(string op, FormulaNode operand) { Operator = op; Operand = operand; }
        public string Operator { get; }
        public FormulaNode Operand { get; }
        public override IEnumerable<FormulaNode> Children => new[] { Operand };
        public override string Render() => Operator + Operand.Render();
    }

    public sealed class PostfixNode : FormulaNode
    {
        public PostfixNode(string op, FormulaNode operand) { Operator = op; Operand = operand; }
        public string Operator { get; }
        public FormulaNode Operand { get; }
        public override IEnumerable<FormulaNode> Children => new[] { Operand };
        public override string Render() => Operand.Render() + Operator;
    }

    public sealed class ParenNode : FormulaNode
    {
        public ParenNode(FormulaNode inner) { Inner = inner; }
        public FormulaNode Inner { get; }
        public override IEnumerable<FormulaNode> Children => new[] { Inner };
        public override string Render() => "(" + Inner.Render() + ")";
    }

    public sealed class ArrayNode : FormulaNode
    {
        public ArrayNode(List<List<FormulaNode>> rows) { Rows = rows; }
        public List<List<FormulaNode>> Rows { get; }
        public override IEnumerable<FormulaNode> Children => Rows.SelectMany(r => r);
        public override string Render() => "{" + string.Join(";", Rows.Select(r => string.Join(",", r.Select(x => x.Render())))) + "}";
    }

    public static class FunctionNames
    {
        public static string Canonical(string raw)
        {
            var n = raw.ToUpperInvariant();
            if (n.StartsWith("_XLFN.")) n = n.Substring(6);
            if (n.StartsWith("_XLWS.")) n = n.Substring(6);
            if (n.StartsWith("_XLETA.")) n = n.Substring(7);
            return n;
        }
    }

    /// <summary>Recursive-descent parser implementing Excel operator precedence.</summary>
    public sealed class FormulaParser
    {
        private readonly List<Token> _tokens;
        private int _pos;

        private FormulaParser(List<Token> tokens) { _tokens = tokens; }

        public static FormulaNode Parse(string formula)
        {
            var parser = new FormulaParser(FormulaTokenizer.Tokenize(formula));
            if (parser.Peek.Type == TokenType.End) throw new FormulaSyntaxException("The formula is empty.", 0);
            var node = parser.ParseComparison();
            if (parser.Peek.Type != TokenType.End)
            {
                var t = parser.Peek;
                string hint = t.Type == TokenType.CloseParen ? "There is a closing parenthesis without a matching opening one." : $"Unexpected '{t.Text}'.";
                throw new FormulaSyntaxException(hint, t.Position);
            }
            return node;
        }

        private Token Peek => _tokens[_pos];
        private Token Next() => _tokens[_pos++];
        private bool IsOp(params string[] ops) => Peek.Type == TokenType.Operator && ops.Contains(Peek.Text);

        private FormulaNode ParseComparison()
        {
            var left = ParseConcat();
            while (IsOp("=", "<>", "<", ">", "<=", ">="))
            {
                var op = Next().Text;
                left = new BinaryNode(op, left, ParseConcat());
            }
            return left;
        }

        private FormulaNode ParseConcat()
        {
            var left = ParseAdditive();
            while (IsOp("&")) { Next(); left = new BinaryNode("&", left, ParseAdditive()); }
            return left;
        }

        private FormulaNode ParseAdditive()
        {
            var left = ParseMultiplicative();
            while (IsOp("+", "-")) { var op = Next().Text; left = new BinaryNode(op, left, ParseMultiplicative()); }
            return left;
        }

        private FormulaNode ParseMultiplicative()
        {
            var left = ParsePower();
            while (IsOp("*", "/")) { var op = Next().Text; left = new BinaryNode(op, left, ParsePower()); }
            return left;
        }

        private FormulaNode ParsePower()
        {
            var left = ParseUnary();
            while (IsOp("^")) { Next(); left = new BinaryNode("^", left, ParseUnary()); }
            return left;
        }

        private FormulaNode ParseUnary()
        {
            if (IsOp("-", "+", "@")) { var op = Next().Text; return new UnaryNode(op, ParseUnary()); }
            return ParsePostfix();
        }

        private FormulaNode ParsePostfix()
        {
            var node = ParseRange();
            while (true)
            {
                if (IsOp("%")) { Next(); node = new PostfixNode("%", node); continue; }
                if (Peek.Type == TokenType.Spill) { Next(); node = new PostfixNode("#", node); continue; }
                return node;
            }
        }

        private FormulaNode ParseRange()
        {
            var left = ParsePrimary();
            while (IsOp(":")) { Next(); left = new BinaryNode(":", left, ParsePrimary()); }
            return left;
        }

        private FormulaNode ParsePrimary()
        {
            var t = Next();
            switch (t.Type)
            {
                case TokenType.Number: return new NumberNode(t.Text);
                case TokenType.String: return new StringNode(t.Text);
                case TokenType.Bool: return new BoolNode(t.Text == "TRUE");
                case TokenType.Error: return new ErrorNode(t.Text);
                case TokenType.Reference: return new ReferenceNode(t.Text);
                case TokenType.Name: return new NameNode(t.Text);
                case TokenType.Function:
                {
                    Expect(TokenType.OpenParen, "(");
                    var args = ParseArguments(t);
                    FormulaNode fn = new FunctionNode(t.Text, args);
                    while (Peek.Type == TokenType.OpenParen) { Next(); fn = new CallNode(fn, ParseArguments(t)); }
                    return fn;
                }
                case TokenType.OpenParen:
                {
                    var inner = ParseComparison();
                    if (Peek.Type == TokenType.Comma)
                        throw new FormulaSyntaxException("Comma-separated union references are not supported here.", Peek.Position);
                    Expect(TokenType.CloseParen, ")");
                    FormulaNode node = new ParenNode(inner);
                    while (Peek.Type == TokenType.OpenParen) { Next(); node = new CallNode(node, ParseArguments(t)); }
                    return node;
                }
                case TokenType.OpenBrace: return ParseArray(t);
                case TokenType.End: throw new FormulaSyntaxException("The formula ends unexpectedly. A value or closing parenthesis may be missing.", t.Position);
                default: throw new FormulaSyntaxException($"Unexpected '{t.Text}'.", t.Position);
            }
        }

        private List<FormulaNode> ParseArguments(Token fn)
        {
            var args = new List<FormulaNode>();
            if (Peek.Type == TokenType.CloseParen) { Next(); return args; }
            while (true)
            {
                if (Peek.Type == TokenType.Comma || Peek.Type == TokenType.CloseParen) args.Add(new MissingNode());
                else args.Add(ParseComparison());

                if (Peek.Type == TokenType.Comma) { Next(); continue; }
                if (Peek.Type == TokenType.CloseParen) { Next(); return args; }
                if (Peek.Type == TokenType.End)
                    throw new FormulaSyntaxException($"{FunctionNames.Canonical(fn.Text)}( is missing a closing parenthesis.", fn.Position);
                throw new FormulaSyntaxException($"Unexpected '{Peek.Text}' in the arguments of {FunctionNames.Canonical(fn.Text)}. A comma or operator may be missing.", Peek.Position);
            }
        }

        private FormulaNode ParseArray(Token open)
        {
            var rows = new List<List<FormulaNode>> { new List<FormulaNode>() };
            while (true)
            {
                var item = ParseUnary();
                rows[rows.Count - 1].Add(item);
                var t = Next();
                if (t.Type == TokenType.Comma) continue;
                if (t.Type == TokenType.Semicolon) { rows.Add(new List<FormulaNode>()); continue; }
                if (t.Type == TokenType.CloseBrace) break;
                throw new FormulaSyntaxException("Array constant is missing its closing '}'.", open.Position);
            }
            return new ArrayNode(rows);
        }

        private void Expect(TokenType type, string text)
        {
            if (Peek.Type != type) throw new FormulaSyntaxException($"Expected '{text}'.", Peek.Position);
            Next();
        }
    }
}
