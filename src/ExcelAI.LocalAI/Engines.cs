using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;

namespace ExcelAI.LocalAI
{
    public enum AiMode { Rules, Ollama, LlamaCpp }

    /// <summary>Local AI configuration, persisted in the settings store. Only loopback endpoints are accepted.</summary>
    public sealed class AiSettings
    {
        public AiMode Mode { get; set; } = AiMode.Rules;
        public string Endpoint { get; set; } = "http://localhost:11434";
        public string Model { get; set; } = "llama3.2:3b";
        public int TimeoutSeconds { get; set; } = 90;
        public double Temperature { get; set; } = 0.1;
        public int ContextSize { get; set; } = 4096;
        /// <summary>Layers to offload to the GPU (Ollama num_gpu); -1 lets the server decide, 0 forces CPU.</summary>
        public int GpuLayers { get; set; } = -1;
        /// <summary>CPU threads; 0 lets the server decide.</summary>
        public int Threads { get; set; }
        /// <summary>How long the server keeps the model loaded between requests (avoids reloading).</summary>
        public int KeepAliveMinutes { get; set; } = 30;

        public static string DefaultEndpoint(AiMode m) => m == AiMode.LlamaCpp ? "http://localhost:8080" : "http://localhost:11434";

        public static AiSettings Load(ISettingsStore s)
        {
            var a = new AiSettings();
            if (s == null) return a;
            if (Enum.TryParse(s.Get("ai.mode"), out AiMode mode)) a.Mode = mode;
            a.Endpoint = s.Get("ai.endpoint", DefaultEndpoint(a.Mode));
            a.Model = s.Get("ai.model", a.Model);
            a.TimeoutSeconds = Int(s.Get("ai.timeout"), a.TimeoutSeconds, 5, 600);
            a.Temperature = double.TryParse(s.Get("ai.temperature"), NumberStyles.Float, CultureInfo.InvariantCulture, out var t) ? Math.Max(0, Math.Min(1.5, t)) : a.Temperature;
            a.ContextSize = Int(s.Get("ai.context"), a.ContextSize, 512, 131072);
            a.GpuLayers = Int(s.Get("ai.gpuLayers"), a.GpuLayers, -1, 999);
            a.Threads = Int(s.Get("ai.threads"), a.Threads, 0, 256);
            a.KeepAliveMinutes = Int(s.Get("ai.keepAlive"), a.KeepAliveMinutes, 0, 1440);
            return a;
        }

        public void Save(ISettingsStore s)
        {
            s.Set("ai.mode", Mode.ToString());
            s.Set("ai.endpoint", Endpoint);
            s.Set("ai.model", Model);
            s.Set("ai.timeout", TimeoutSeconds.ToString(CultureInfo.InvariantCulture));
            s.Set("ai.temperature", Temperature.ToString(CultureInfo.InvariantCulture));
            s.Set("ai.context", ContextSize.ToString(CultureInfo.InvariantCulture));
            s.Set("ai.gpuLayers", GpuLayers.ToString(CultureInfo.InvariantCulture));
            s.Set("ai.threads", Threads.ToString(CultureInfo.InvariantCulture));
            s.Set("ai.keepAlive", KeepAliveMinutes.ToString(CultureInfo.InvariantCulture));
        }

        private static int Int(string raw, int fallback, int min, int max) =>
            int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) ? Math.Max(min, Math.Min(max, v)) : fallback;

        /// <summary>Workbook data must never leave the computer: only http(s) on localhost / 127.0.0.0/8 / ::1 is allowed.</summary>
        public static bool IsLocalEndpoint(string endpoint, out string reason)
        {
            reason = null;
            if (!Uri.TryCreate(endpoint, UriKind.Absolute, out var uri) || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
            { reason = "Enter an address such as http://localhost:11434."; return false; }
            if (uri.IsLoopback) return true;
            reason = $"\"{uri.Host}\" is not this computer. Only local AI servers (localhost) are allowed so workbook data never leaves the machine.";
            return false;
        }
    }

    public sealed class IntentContext
    {
        public DatasetProfile Profile { get; set; }
        public ExcelCapabilities Capabilities { get; set; } = ExcelCapabilities.ForLevel(ExcelVersionLevel.Excel2016);
        /// <summary>Recent turns (user text, assistant summary) for follow-up questions.</summary>
        public List<KeyValuePair<string, string>> History { get; } = new List<KeyValuePair<string, string>>();
        /// <summary>The last request that was answered, for follow-ups such as "now only for Pune" or "same by month".</summary>
        public AssistantAction Previous { get; set; }
    }

    public interface IIntentEngine
    {
        string Name { get; }
        Task<AssistantAction> InterpretAsync(string text, IntentContext context, CancellationToken ct);
    }

    // ---- Rule-based engine -------------------------------------------------------------------------------

    /// <summary>Offline keyword and pattern engine; always available and used as the fallback.</summary>
    public sealed class RuleBasedIntentEngine : IIntentEngine
    {
        private readonly FormulaGenerator _generator = new FormulaGenerator();
        public string Name => "built-in rules";

        public Task<AssistantAction> InterpretAsync(string text, IntentContext context, CancellationToken ct) => Task.FromResult(Interpret(text, context));

        /// <summary>
        /// The formula inside a chat message such as "=SUM(A:A) explain this formula": text from the first "=",
        /// with trailing plain words (explain, this, formula, please...) removed when the whole text does not parse.
        /// Only whole words of letters are removed, so a formula with a real error is never shortened into a different one.
        /// </summary>
        public static string ExtractFormula(string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            int eq = text.IndexOf('=');
            if (eq < 0) return null;
            string full = text.Substring(eq).Trim();
            string candidate = full;
            while (true)
            {
                try { FormulaParser.Parse(candidate); return candidate; }
                catch (Exception) { }
                var m = Regex.Match(candidate, @"\s+[A-Za-z]+[?.!,:;]*\s*$");
                if (!m.Success || m.Index == 0) return full;
                candidate = candidate.Substring(0, m.Index).TrimEnd();
            }
        }

        public AssistantAction Interpret(string text, IntentContext context)
        {
            var t = " " + (text ?? string.Empty).ToLowerInvariant().Trim() + " ";
            var p = context?.Profile;
            AssistantAction A(ActionType type) => new AssistantAction { Action = type.ToString(), Request = text };

            if (Regex.IsMatch(t, @"\bexplain\b|\bwhat does\b.*\bformula\b|\bhow does\b.*\bformula\b") || (text ?? string.Empty).TrimStart().StartsWith("="))
            {
                var a = A(ActionType.ExplainFormula);
                a.Formula = ExtractFormula(text);
                return a;
            }
            if (Regex.IsMatch(t, @"\b(analy[sz]e|profile|overview|insights?)\b") && !Regex.IsMatch(t, @"\b(report|dashboard|pivot)\b")) return A(ActionType.Analyze);
            if (p == null)
                return Regex.IsMatch(t, @"\b(help|what can you|hello|hi)\b") ? A(ActionType.Help) : new AssistantAction { Action = "Analyze", Request = text };

            var mentions = MentionedColumns(t, p);
            if (Regex.IsMatch(t, @"\bdashboard\b")) return A(ActionType.CreateDashboard);
            if (Regex.IsMatch(t, @"\b(report|mis)\b"))
                return new AssistantAction { Action = "CreateReport", Report = text, Column = mentions.FirstOrDefault(c => c.Role == ColumnRole.Category)?.Name, Measure = mentions.FirstOrDefault(c => c.Role == ColumnRole.Measure)?.Name };
            if (Regex.IsMatch(t, @"\b(clean|trim|tidy|standardi[sz]e|fix (the )?data)\b")) return A(ActionType.CleanData);

            // Forecast, trend / growth, comparing periods, "which X has the highest Y" and follow-ups.
            var timeAction = ChatRules.Interpret(text, context, _generator);
            if (timeAction != null) return timeAction;

            // "transactions where Void and Refund both exist"
            var both = BothValues(t, p);
            if (both != null) return both;

            if (Regex.IsMatch(t, @"\bduplicat"))
                return new AssistantAction { Action = "FindDuplicates", Column = (mentions.FirstOrDefault(c => c.Role == ColumnRole.Identifier) ?? mentions.FirstOrDefault())?.Name };
            if (Regex.IsMatch(t, @"\b(formula|function|write|generate)\b")) return A(ActionType.GenerateFormula);

            var res = new GenerationResult();
            var req = _generator.Understand(text, FormulaContext.From(p, context.Capabilities, p.Region.SheetName), res);
            bool pivot = Regex.IsMatch(t, @"\bpivot");
            if (req == null)
            {
                if (pivot && mentions.Any(c => c.Role == ColumnRole.Category))
                    return new AssistantAction { Action = "CreatePivot", GroupBy = mentions.First(c => c.Role == ColumnRole.Category).Name, Measure = mentions.FirstOrDefault(c => c.Role == ColumnRole.Measure)?.Name };
                return new AssistantAction { Action = "Help", Message = res.Warnings.FirstOrDefault() };
            }

            var action = new AssistantAction { Request = text, Measure = req.Measure?.Name, GroupBy = req.GroupBy?.Name, TopN = req.N > 0 ? req.N : (int?)null };
            action.Conditions.AddRange(req.Conditions.Select(ToActionCondition));
            action.Aggregation = req.Intent switch
            {
                FormulaIntent.Count => "count", FormulaIntent.Average => "average", FormulaIntent.Max => "max", FormulaIntent.Min => "min", _ => "sum"
            };
            switch (req.Intent)
            {
                case FormulaIntent.Filter: action.Action = "FilterRows"; break;
                case FormulaIntent.Duplicates: action.Action = "FindDuplicates"; action.Column = req.GroupBy?.Name; break;
                case FormulaIntent.UniqueList:
                case FormulaIntent.CountDistinct:
                    action.Action = "Summarize"; action.Aggregation = "count"; action.Measure = null; break;
                case FormulaIntent.Lookup:
                case FormulaIntent.Sort:
                    action.Action = "GenerateFormula"; break;
                case FormulaIntent.Top:
                case FormulaIntent.Bottom:
                    action.Action = req.GroupBy != null ? "Summarize" : "GenerateFormula";
                    if (req.Intent == FormulaIntent.Bottom) action.Order = "asc";
                    break;
                default:
                    action.Action = req.GroupBy != null ? (pivot ? "CreatePivot" : "Summarize") : "Calculate"; break;
            }
            if (pivot && action.Action == "Summarize") action.Action = "CreatePivot";
            return action;
        }

        internal static ActionCondition ToActionCondition(Condition c)
        {
            string v = c.Value is DateTime d ? d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                     : c.Value is double n ? n.ToString("R", CultureInfo.InvariantCulture) : Convert.ToString(c.Value, CultureInfo.InvariantCulture);
            string op = c.Operator switch
            {
                ConditionOperator.NotEqual => "!=", ConditionOperator.Greater => ">", ConditionOperator.GreaterOrEqual => ">=",
                ConditionOperator.DateFrom => ">=", ConditionOperator.Less => "<", ConditionOperator.DateBefore => "<",
                ConditionOperator.LessOrEqual => "<=", ConditionOperator.Contains => "contains", _ => "="
            };
            return new ActionCondition { Column = c.Column.Name, Op = op, Value = v };
        }

        internal static List<ColumnProfile> MentionedColumns(string t, DatasetProfile p) =>
            p.Columns.Where(c => !string.IsNullOrWhiteSpace(c.Name))
                .Select(c => new { c, i = Regex.Match(t, @"(?<![a-z0-9])" + Regex.Escape(TextUtil.Normalize(c.Name)) + @"s?(?![a-z0-9])") })
                .Where(x => x.i.Success).OrderBy(x => x.i.Index).Select(x => x.c).ToList();

        private static AssistantAction BothValues(string t, DatasetProfile p)
        {
            if (!Regex.IsMatch(t, @"\bboth\b|\bas well as\b|\band also\b")) return null;
            foreach (var c in p.Columns.Where(c => c.KnownValues.Count > 1))
            {
                var found = c.KnownValues.Where(v => v.Length > 1 && Regex.IsMatch(t, @"(?<![a-z0-9])" + Regex.Escape(v.ToLowerInvariant()) + @"(?![a-z0-9])")).ToList();
                if (found.Count < 2) continue;
                var id = MentionedColumns(t, p).FirstOrDefault(x => x.Role == ColumnRole.Identifier) ?? p.Columns.FirstOrDefault(x => x.Role == ColumnRole.Identifier);
                var a = new AssistantAction { Action = "FindIdsWithValues", Column = id?.Name, Columns = c.Name };
                a.Values.AddRange(found);
                return a;
            }
            return null;
        }
    }

    // ---- Local LLM engines ---------------------------------------------------------------------------------

    /// <summary>
    /// Shared prompt and response handling for local models. The model is asked for one JSON object that matches a
    /// fixed schema; it is told the column names and roles (and a few category values, which stay on this computer).
    /// It is never asked to calculate anything and its output is only data for <see cref="ActionValidator"/>.
    /// </summary>
    public abstract class LocalModelEngine : IIntentEngine
    {
        protected static readonly HttpClient Http = new HttpClient { Timeout = System.Threading.Timeout.InfiniteTimeSpan };
        protected readonly AiSettings Settings;

        protected LocalModelEngine(AiSettings settings)
        {
            Settings = settings;
            if (!AiSettings.IsLocalEndpoint(settings.Endpoint, out var reason)) throw new UserFacingException(reason);
        }

        public abstract string Name { get; }
        public abstract Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken ct);
        protected abstract Task<string> CompleteAsync(List<Dictionary<string, object>> messages, CancellationToken ct);

        public async Task<AssistantAction> InterpretAsync(string text, IntentContext context, CancellationToken ct)
        {
            var messages = new List<Dictionary<string, object>> { Msg("system", SystemPrompt(context)) };
            foreach (var h in context.History.Skip(Math.Max(0, context.History.Count - 4)))
            {
                messages.Add(Msg("user", h.Key));
                messages.Add(Msg("assistant", h.Value));
            }
            messages.Add(Msg("user", text));
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(TimeSpan.FromSeconds(Settings.TimeoutSeconds));
            string content;
            try { content = await CompleteAsync(messages, timeout.Token).ConfigureAwait(false); }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested)
            { throw new TimeoutException($"The local model did not answer within {Settings.TimeoutSeconds} seconds."); }
            return ParseAction(content);
        }

        protected static Dictionary<string, object> Msg(string role, string content) => new Dictionary<string, object> { ["role"] = role, ["content"] = content };

        protected string Base => Settings.Endpoint.TrimEnd('/');

        protected static readonly JavaScriptSerializer Json = new JavaScriptSerializer { MaxJsonLength = 16 * 1024 * 1024 };

        /// <summary>JSON schema of the single object the model must return.</summary>
        public static Dictionary<string, object> Schema()
        {
            Dictionary<string, object> Str() => new Dictionary<string, object> { ["type"] = new[] { "string", "null" } };
            return new Dictionary<string, object>
            {
                ["type"] = "object",
                ["properties"] = new Dictionary<string, object>
                {
                    ["action"] = new Dictionary<string, object> { ["type"] = "string", ["enum"] = Enum.GetNames(typeof(ActionType)) },
                    ["column"] = Str(), ["measure"] = Str(), ["aggregation"] = Str(), ["group_by"] = Str(), ["second_column"] = Str(),
                    ["date"] = Str(), ["report"] = Str(), ["formula"] = Str(), ["request"] = Str(), ["message"] = Str(),
                    ["top_n"] = new Dictionary<string, object> { ["type"] = new[] { "integer", "null" } },
                    ["period"] = Str(), ["order"] = Str(),
                    ["horizon"] = new Dictionary<string, object> { ["type"] = new[] { "integer", "null" } },
                    ["values"] = new Dictionary<string, object> { ["type"] = "array", ["items"] = new Dictionary<string, object> { ["type"] = "string" } },
                    ["conditions"] = new Dictionary<string, object>
                    {
                        ["type"] = "array",
                        ["items"] = new Dictionary<string, object>
                        {
                            ["type"] = "object",
                            ["properties"] = new Dictionary<string, object>
                            {
                                ["column"] = new Dictionary<string, object> { ["type"] = "string" },
                                ["op"] = new Dictionary<string, object> { ["type"] = "string", ["enum"] = new[] { "=", "!=", ">", ">=", "<", "<=", "contains" } },
                                ["value"] = new Dictionary<string, object> { ["type"] = "string" }
                            },
                            ["required"] = new[] { "column", "op", "value" }
                        }
                    }
                },
                ["required"] = new[] { "action" }
            };
        }

        public static string SystemPrompt(IntentContext context)
        {
            var sb = new StringBuilder();
            sb.AppendLine("You turn requests about an Excel dataset into ONE JSON object that matches the given schema. Output JSON only.");
            sb.AppendLine("Never calculate numbers yourself and never invent column names; the application computes results.");
            sb.AppendLine("Actions:");
            sb.AppendLine("- Calculate: one number (aggregation sum|count|average|min|max of measure, with optional conditions).");
            sb.AppendLine("- Summarize: a value per group (group_by, measure, aggregation, conditions, top_n, order). Use for 'X-wise Y' or 'Y by X'. 'Which X has the highest Y' = Summarize with top_n 5; lowest / bottom = order asc.");
            sb.AppendLine("- Trend: measure per period over time (date, measure, aggregation, period = day|week|month|quarter|year, optional group_by). Use for growth, month-on-month, monthly, year-on-year.");
            sb.AppendLine("- ComparePeriods: measure in two or more periods (values = periods such as 2025, 2025-03, 2025-Q1, FY2025; optional group_by). Use for 'this month vs last month', '2024 vs 2025'.");
            sb.AppendLine("- Forecast: future values (date, measure, horizon = number of periods ahead, period = auto|day|week|month|quarter|year, optional group_by). 'next year' = horizon 12 with period month.");
            sb.AppendLine("- FilterRows: rows matching conditions.");
            sb.AppendLine("- FindDuplicates: repeated values in column.");
            sb.AppendLine("- FindIdsWithValues: ids (column) that have ALL of values in second_column, e.g. both Void and Refund.");
            sb.AppendLine("- GenerateFormula: request = the user's wording. ExplainFormula: formula (or null for the active cell).");
            sb.AppendLine("- CreatePivot: group_by, optional second_column (columns), measure, aggregation, date.");
            sb.AppendLine("- CreateReport: report = monthly MIS | financial MIS | performance | pending | productivity | reconciliation | summary | variance | top bottom | revenue expense.");
            sb.AppendLine("- CreateDashboard, CleanData, Analyze, Help (message = short answer when nothing else fits).");
            sb.AppendLine("Conditions: op is one of = != > >= < <= contains; dates as yyyy-MM-dd, a month as yyyy-MM, a year as yyyy.");
            var p = context.Profile;
            if (p == null) sb.AppendLine("No dataset has been analyzed yet: use Analyze for data questions, otherwise Help.");
            else
            {
                sb.AppendLine($"Dataset: {p.RowCount} rows. Columns (name | type | role | example values):");
                var dc = ChatRules.DateColumn(p);
                if (dc != null) sb.AppendLine($"The newest date in {dc.Name} is {dc.Dates.Max:yyyy-MM-dd}; 'this month' / 'last year' are relative to it.");
                foreach (var c in p.Columns.Where(c => !string.IsNullOrWhiteSpace(c.Name)))
                {
                    string examples = c.Role == ColumnRole.Category || c.Role == ColumnRole.Flag ? string.Join(", ", c.TopValues.Take(8).Select(v => v.Value))
                                    : c.Dates != null ? $"{c.Dates.Min:yyyy-MM-dd} to {c.Dates.Max:yyyy-MM-dd}" : string.Empty;
                    sb.AppendLine($"- {c.Name} | {c.DataType} | {c.Role} | {examples}");
                }
            }
            sb.AppendLine("JSON schema:");
            sb.AppendLine(Json.Serialize(Schema()));
            return sb.ToString();
        }

        /// <summary>Tolerant parser: accepts the JSON object alone or wrapped in text/markdown fences.</summary>
        public static AssistantAction ParseAction(string content)
        {
            if (string.IsNullOrWhiteSpace(content)) throw new FormatException("The local model returned an empty answer.");
            int start = content.IndexOf('{'), end = content.LastIndexOf('}');
            if (start < 0 || end <= start) throw new FormatException("The local model did not return JSON.");
            Dictionary<string, object> d;
            try { d = Json.Deserialize<Dictionary<string, object>>(content.Substring(start, end - start + 1)); }
            catch (Exception ex) { throw new FormatException("The local model returned invalid JSON: " + ex.Message); }
            string S(params string[] keys)
            {
                foreach (var k in keys)
                    foreach (var kv in d)
                        if (string.Equals(kv.Key, k, StringComparison.OrdinalIgnoreCase) && kv.Value != null)
                            return Convert.ToString(kv.Value, CultureInfo.InvariantCulture);
                return null;
            }
            object O(string key) => d.FirstOrDefault(kv => string.Equals(kv.Key, key, StringComparison.OrdinalIgnoreCase)).Value;
            var a = new AssistantAction
            {
                Action = S("action"), Column = S("column"), Measure = S("measure"), Aggregation = S("aggregation"),
                GroupBy = S("group_by", "groupBy"), Columns = S("second_column", "secondColumn", "columns"), Date = S("date"),
                Report = S("report"), Formula = S("formula"), Request = S("request"), Message = S("message")
            };
            if (int.TryParse(S("top_n", "topN"), out int n)) a.TopN = n;
            if (int.TryParse(S("horizon"), out int h)) a.Horizon = h;
            a.Period = S("period");
            a.Order = S("order");
            if (O("values") is System.Collections.ArrayList vals) a.Values.AddRange(vals.Cast<object>().Where(v => v != null).Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)));
            if (O("conditions") is System.Collections.ArrayList conds)
                foreach (var c in conds.OfType<Dictionary<string, object>>())
                    a.Conditions.Add(new ActionCondition
                    {
                        Column = c.TryGetValue("column", out var col) ? Convert.ToString(col, CultureInfo.InvariantCulture) : null,
                        Op = c.TryGetValue("op", out var op) ? Convert.ToString(op, CultureInfo.InvariantCulture) : "=",
                        Value = c.TryGetValue("value", out var v) ? Convert.ToString(v, CultureInfo.InvariantCulture) : null
                    });
            return a;
        }

        protected async Task<Dictionary<string, object>> PostAsync(string path, object body, CancellationToken ct)
        {
            using var content = new StringContent(Json.Serialize(body), Encoding.UTF8, "application/json");
            using var response = await Http.PostAsync(Base + path, content, ct).ConfigureAwait(false);
            string text = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
                throw new HttpRequestException($"The local AI server answered {(int)response.StatusCode}: {TextUtil.Truncate(text, 300)}");
            return Json.Deserialize<Dictionary<string, object>>(text);
        }

        protected async Task<Dictionary<string, object>> GetAsync(string path, CancellationToken ct)
        {
            using var response = await Http.GetAsync(Base + path, ct).ConfigureAwait(false);
            string text = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!response.IsSuccessStatusCode) throw new HttpRequestException($"The local AI server answered {(int)response.StatusCode}.");
            return Json.Deserialize<Dictionary<string, object>>(text);
        }
    }

    /// <summary>Ollama (https://ollama.com) on this computer: /api/chat with a JSON schema "format" and keep_alive.</summary>
    public sealed class OllamaIntentEngine : LocalModelEngine
    {
        public OllamaIntentEngine(AiSettings settings) : base(settings) { }
        public override string Name => "Ollama " + Settings.Model;

        public override async Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken ct)
        {
            var d = await GetAsync("/api/tags", ct).ConfigureAwait(false);
            return d.TryGetValue("models", out var m) && m is System.Collections.ArrayList list
                ? list.OfType<Dictionary<string, object>>().Select(x => Convert.ToString(x["name"], CultureInfo.InvariantCulture)).ToList()
                : new List<string>();
        }

        protected override async Task<string> CompleteAsync(List<Dictionary<string, object>> messages, CancellationToken ct)
        {
            var options = new Dictionary<string, object> { ["temperature"] = Settings.Temperature, ["num_ctx"] = Settings.ContextSize };
            if (Settings.GpuLayers >= 0) options["num_gpu"] = Settings.GpuLayers;
            if (Settings.Threads > 0) options["num_thread"] = Settings.Threads;
            var body = new Dictionary<string, object>
            {
                ["model"] = Settings.Model,
                ["messages"] = messages,
                ["stream"] = false,
                ["format"] = Schema(),
                ["options"] = options,
                ["keep_alive"] = Settings.KeepAliveMinutes + "m"
            };
            var d = await PostAsync("/api/chat", body, ct).ConfigureAwait(false);
            return d.TryGetValue("message", out var m) && m is Dictionary<string, object> msg ? Convert.ToString(msg["content"], CultureInfo.InvariantCulture) : null;
        }
    }

    /// <summary>llama.cpp's llama-server on this computer (OpenAI-compatible /v1/chat/completions with a JSON schema).</summary>
    public sealed class LlamaCppIntentEngine : LocalModelEngine
    {
        public LlamaCppIntentEngine(AiSettings settings) : base(settings) { }
        public override string Name => "llama.cpp " + (string.IsNullOrEmpty(Settings.Model) ? "server" : Settings.Model);

        public override async Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken ct)
        {
            var d = await GetAsync("/v1/models", ct).ConfigureAwait(false);
            return d.TryGetValue("data", out var m) && m is System.Collections.ArrayList list
                ? list.OfType<Dictionary<string, object>>().Select(x => Convert.ToString(x["id"], CultureInfo.InvariantCulture)).ToList()
                : new List<string>();
        }

        protected override async Task<string> CompleteAsync(List<Dictionary<string, object>> messages, CancellationToken ct)
        {
            var body = new Dictionary<string, object>
            {
                ["model"] = Settings.Model ?? string.Empty,
                ["messages"] = messages,
                ["temperature"] = Settings.Temperature,
                ["stream"] = false,
                ["response_format"] = new Dictionary<string, object> { ["type"] = "json_object", ["schema"] = Schema() }
            };
            var d = await PostAsync("/v1/chat/completions", body, ct).ConfigureAwait(false);
            if (d.TryGetValue("choices", out var c) && c is System.Collections.ArrayList choices && choices.Count > 0 &&
                choices[0] is Dictionary<string, object> first && first.TryGetValue("message", out var m) && m is Dictionary<string, object> msg)
                return Convert.ToString(msg["content"], CultureInfo.InvariantCulture);
            return null;
        }
    }

    // ---- Orchestration ----------------------------------------------------------------------------------------

    public sealed class IntentOutcome
    {
        public ValidatedAction Action { get; set; }
        public List<string> Errors { get; } = new List<string>();
        public string Source { get; set; }
        /// <summary>The instruction before validation; kept so the next question can be a follow-up to it.</summary>
        public AssistantAction Raw { get; set; }
        /// <summary>Set when the local model could not be used and the rules answered instead.</summary>
        public string FallbackReason { get; set; }
    }

    /// <summary>
    /// Runs the configured engine and validates its output. In local-AI mode, any failure (server not running,
    /// timeout, invalid JSON, invalid action) falls back to the built-in rules, so the assistant always works offline.
    /// </summary>
    public sealed class IntentService
    {
        private readonly RuleBasedIntentEngine _rules = new RuleBasedIntentEngine();
        private readonly ILogger _log;

        public IntentService(ILogger log = null) => _log = log ?? NullLogger.Instance;

        public static LocalModelEngine CreateModelEngine(AiSettings s) => s.Mode switch
        {
            AiMode.Ollama => new OllamaIntentEngine(s),
            AiMode.LlamaCpp => new LlamaCppIntentEngine(s),
            _ => null
        };

        public async Task<IntentOutcome> ResolveAsync(string text, IntentContext context, AiSettings settings, CancellationToken ct)
        {
            var outcome = new IntentOutcome();
            if (settings != null && settings.Mode != AiMode.Rules)
            {
                try
                {
                    var engine = CreateModelEngine(settings);
                    var action = await engine.InterpretAsync(text, context, ct).ConfigureAwait(false);
                    var (valid, errors) = ActionValidator.Validate(action, context.Profile);
                    if (valid != null)
                    {
                        outcome.Action = valid;
                        outcome.Raw = action;
                        outcome.Source = engine.Name;
                        return outcome;
                    }
                    outcome.FallbackReason = "The local model's instruction was rejected (" + string.Join(" ", errors) + ")";
                    _log.Info("Model output rejected: " + string.Join(" | ", errors));
                }
                catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
                catch (Exception ex)
                {
                    outcome.FallbackReason = ex is HttpRequestException || ex.InnerException is System.Net.WebException
                        ? $"The local AI server at {settings.Endpoint} is not reachable"
                        : ex.Message;
                    _log.Warn("Local model failed; using rules.", ex);
                }
            }

            var ruleAction = _rules.Interpret(text, context);
            var (ok, ruleErrors) = ActionValidator.Validate(ruleAction, context.Profile);
            outcome.Source = _rules.Name;
            if (ok != null) { outcome.Action = ok; outcome.Raw = ruleAction; }
            else outcome.Errors.AddRange(ruleErrors);
            return outcome;
        }
    }
}
