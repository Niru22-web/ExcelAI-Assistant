using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Analysis;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;
using ExcelAI.LocalAI;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class ChatButton
    {
        public ChatButton(string label, ICommand command) { Label = label; Command = command; }
        public string Label { get; }
        public ICommand Command { get; }
    }

    public sealed class ChatMessage
    {
        public bool IsUser { get; set; }
        public bool IsError { get; set; }
        public string Text { get; set; }
        public string Caption { get; set; }
        public string Code { get; set; }
        public System.Data.DataView Table { get; set; }
        public List<ChatButton> Buttons { get; } = new List<ChatButton>();
        /// <summary>Questions to ask next; clicking one sends it.</summary>
        public List<string> Suggestions { get; } = new List<string>();
        public bool HasTable => Table != null;
        public bool HasButtons => Buttons.Count > 0;
        public bool HasSuggestions => Suggestions.Count > 0;
    }

    /// <summary>
    /// Natural-language chat. Requests are turned into a validated action (local model or rules); results are computed
    /// by C# services; anything that changes the workbook is offered as a button that opens the usual preview.
    /// </summary>
    public sealed class ChatViewModel : ObservableObject
    {
        private const int MaxTableRows = 15;
        private readonly ShellViewModel _shell;
        private readonly IntentService _intents;
        private readonly List<KeyValuePair<string, string>> _history = new List<KeyValuePair<string, string>>();
        private AssistantAction _previous;
        private string _input;

        public ChatViewModel(ShellViewModel shell)
        {
            _shell = shell;
            _intents = new IntentService(shell.Services.Log);
            SendCommand = new AsyncCommand(() => SendAsync(Input), () => !shell.IsBusy && !string.IsNullOrWhiteSpace(Input));
            ExampleCommand = new AsyncCommand(p => SendAsync(p as string), _ => !shell.IsBusy);
            ClearCommand = new RelayCommand(() => { Messages.Clear(); _history.Clear(); _previous = null; Welcome(); });
            shell.AnalysisChanged += (s, e) => { _previous = null; OnPropertyChanged(nameof(Examples)); };
            Welcome();
        }

        public ShellViewModel Shell => _shell;
        public ObservableCollection<ChatMessage> Messages { get; } = new ObservableCollection<ChatMessage>();
        public ICommand SendCommand { get; }
        public ICommand ExampleCommand { get; }
        public ICommand ClearCommand { get; }
        public string Input { get => _input; set => Set(ref _input, value); }

        public string ModeText
        {
            get
            {
                var s = AiSettings.Load(_shell.Services.Settings);
                return s.Mode == AiMode.Rules
                    ? "Built-in rules (no AI model). Set up a local model in Settings for freer wording."
                    : $"{(s.Mode == AiMode.Ollama ? "Ollama" : "llama.cpp")} {s.Model} on {s.Endpoint}, with the built-in rules as fallback. Nothing leaves this computer.";
            }
        }

        public IEnumerable<string> Examples
        {
            get
            {
                var p = _shell.Profile;
                if (p == null) return new[] { "Analyze my data", "Explain the formula in the active cell" };
                var list = new List<string>();
                var m = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Measure && c.Tag != SemanticTag.Price);
                var cat = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Category && c.TopValues.Count > 0 && c.Tag != SemanticTag.Status);
                var status = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Category && c.KnownValues.Count >= 2 && c.Tag == SemanticTag.Status);
                var id = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier);
                var date = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Date && c.Dates != null);
                string mn = m?.Name.ToLowerInvariant() ?? "rows";
                if (cat != null && m != null) list.Add($"Show me {cat.Name.ToLowerInvariant()}-wise {mn}");
                if (date != null) list.Add($"Monthly trend of {mn}");
                if (date != null && m != null) list.Add($"Forecast {mn} for the next 6 months");
                if (cat != null && m != null) list.Add($"Which {cat.Name.ToLowerInvariant()} has the highest {mn}?");
                if (date != null && date.Dates.DistinctMonths >= 2) list.Add($"Compare {mn} this month vs last month");
                if (id != null) list.Add($"Find duplicate {id.Name}");
                if (m != null && cat != null) list.Add($"Total {mn} for {cat.TopValues[0].Value}");
                if (status != null && status.KnownValues.Count >= 2) list.Add($"Find {id?.Name ?? "rows"} where {status.KnownValues[0]} and {status.KnownValues[1]} both exist");
                list.Add("Create a monthly summary report");
                list.Add("Create a dashboard using this dataset");
                return list.Take(8);
            }
        }

        public void RefreshMode() => OnPropertyChanged(nameof(ModeText));

        private void Welcome() => Messages.Insert(0, new ChatMessage
        {
            Text = "Ask about the selected data in plain language: totals, X-wise summaries, monthly trends and growth, this month vs last month, which X has the highest Y, " +
                   "forecasts for the next months, duplicates, rows that match conditions, formulas, PivotTables, reports or dashboards. " +
                   "Follow up in a few words, e.g. \"now only for Pune\" or \"same by month\".\n" +
                   "Numbers are always calculated by the assistant from your data, never guessed, and nothing in the workbook changes until you press a button."
        });

        private async Task SendAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return;
            text = text.Trim();
            Input = string.Empty;
            Messages.Insert(0, new ChatMessage { IsUser = true, Text = text });

            if (_shell.Profile == null && !LooksLikeFormulaQuestion(text)) await _shell.EnsureAnalysisAsync();

            var settings = AiSettings.Load(_shell.Services.Settings);
            var context = new IntentContext { Profile = _shell.Profile, Capabilities = _shell.Services.Capabilities, Previous = _previous };
            context.History.AddRange(_history);
            IntentOutcome outcome = null;
            await _shell.RunAsync(settings.Mode == AiMode.Rules ? "Working..." : "Asking the local model...", async (ct, progress) =>
            {
                outcome = await _intents.ResolveAsync(text, context, settings, ct);
            });
            if (outcome == null) { Messages.Insert(0, new ChatMessage { IsError = true, Text = _shell.BannerText ?? "The request could not be processed." }); return; }
            if (outcome.Action == null)
            {
                Messages.Insert(0, new ChatMessage { IsError = true, Text = string.Join(" ", outcome.Errors), Caption = Caption(outcome) });
                return;
            }
            ChatMessage reply;
            try { reply = await ExecuteAsync(outcome.Action); }
            catch (UserFacingException ex) { reply = new ChatMessage { IsError = true, Text = ex.Message }; }
            catch (Exception ex)
            {
                _shell.Services.Log.Error("Chat action failed.", ex);
                reply = new ChatMessage { IsError = true, Text = "That could not be completed: " + ex.Message };
            }
            reply.Caption = Caption(outcome) + (string.IsNullOrEmpty(reply.Caption) ? string.Empty : "  |  " + reply.Caption);
            if (!reply.IsError)
            {
                _previous = outcome.Raw;
                try { Suggest(outcome.Action, reply); } catch (Exception ex) { _shell.Services.Log.Warn("Chat suggestions failed.", ex); }
            }
            Messages.Insert(0, reply);
            _history.Add(new KeyValuePair<string, string>(text, "{\"action\":\"" + outcome.Action.Type + "\",\"summary\":\"" + outcome.Action.Describe().Replace("\"", "'") + "\"}"));
            if (_history.Count > 8) _history.RemoveAt(0);
            _shell.Services.Record("chat", TextUtil.Truncate(text, 80), outcome.Action.Describe(), !reply.IsError, _shell.Context);
        }

        private static bool LooksLikeFormulaQuestion(string t) => t.IndexOf("formula", StringComparison.OrdinalIgnoreCase) >= 0 || t.Contains("=");

        private static string Caption(IntentOutcome o) =>
            "Understood by " + o.Source + (o.FallbackReason != null ? " (" + TextUtil.Truncate(o.FallbackReason, 160) + ")" : string.Empty);

        // ---- Executing validated actions ---------------------------------------------------------------

        private async Task<ChatMessage> ExecuteAsync(ValidatedAction a)
        {
            var s = _shell.Services;
            var p = _shell.Profile;
            var snapshot = _shell.Snapshot;
            var reply = new ChatMessage();
            string described = a.Describe();
            switch (a.Type)
            {
                case ActionType.Help:
                    reply.Text = (a.Message ?? string.Empty) + (string.IsNullOrEmpty(a.Message) ? string.Empty : "\n\n") +
                                 "I can: total, count or average values with conditions; give X-wise summaries and say which X is highest or lowest; show monthly / quarterly trends and growth; " +
                                 "compare two periods (2025 vs 2026, this month vs last month, Q1 vs Q2); forecast the next months; list matching rows; find duplicates or IDs that have several statuses; " +
                                 "write and explain formulas; and open previews of PivotTables, reports, dashboards and cleaning. After an answer you can follow up in a few words: \"only for Pune\", \"same by month\", \"top 5\", \"forecast it\".";
                    return reply;

                case ActionType.Analyze:
                    await _shell.Data.AnalyzeAsync(force: false, navigate: false);
                    p = _shell.Profile;
                    if (p == null) { reply.IsError = true; reply.Text = _shell.BannerText ?? "Select a cell inside your data and try again."; return reply; }
                    reply.Text = $"{p.Region}: {p.RowCount:N0} rows, {p.ColumnCount} columns.\n" + string.Join("\n", p.Insights.OrderByDescending(i => i.Severity).Take(4).Select(i => "- " + i.Title));
                    reply.Buttons.Add(new ChatButton("Open the analysis", new RelayCommand(() => _shell.Navigate(Page.Data))));
                    return reply;

                case ActionType.Calculate:
                {
                    var (value, rows) = new QueryEngine(snapshot).Calculate(a.Measure, a.Aggregation, a.Conditions);
                    string formatted = a.Aggregation == Aggregation.Count ? value.ToString("N0", CultureInfo.CurrentCulture) : TextUtil.FormatNumber(value);
                    reply.Text = $"{described}: {formatted}  ({rows:N0} matching row(s))";
                    if (a.Conditions.Count > 0 && (a.Aggregation == Aggregation.Sum || a.Aggregation == Aggregation.Count))
                    {
                        var (all, allRows) = new QueryEngine(snapshot).Calculate(a.Measure, a.Aggregation, new List<Condition>());
                        if (all != 0 && allRows > rows) reply.Text += $"\nThat is {value / all:P1} of the total for all rows ({Number(all, a)}).";
                    }
                    var formula = FormulaFor(a);
                    if (formula != null)
                    {
                        reply.Code = formula.Formula;
                        reply.Buttons.Add(new ChatButton("Insert formula", new AsyncCommand(() => _shell.Formulas.InsertAsync(formula.Formula, formula.Spills, described))));
                    }
                    return reply;
                }

                case ActionType.Summarize:
                {
                    var groups = new QueryEngine(snapshot).Summarize(a.GroupBy, a.Measure, a.Aggregation, a.Conditions);
                    if (a.Ascending) groups.Reverse();
                    var shown = groups.Take(Math.Min(a.TopN > 0 && a.TopN < MaxTableRows ? a.TopN : MaxTableRows, MaxTableRows)).ToList();
                    bool additive = a.Aggregation == Aggregation.Sum || a.Aggregation == Aggregation.Count;
                    double total = groups.Sum(g => g.Value);
                    string what = a.Measure != null && a.Aggregation != Aggregation.Count ? (a.Aggregation == Aggregation.Sum ? a.Measure.Name : $"{a.Aggregation.ToString().ToLowerInvariant()} {a.Measure.Name}") : "rows";
                    var sbs = new StringBuilder($"{described}: {groups.Count:N0} group(s)" + (groups.Count > shown.Count ? $", {(a.Ascending ? "lowest" : "largest")} {shown.Count} shown." : "."));
                    if (shown.Count > 0)
                    {
                        var head = shown[0];
                        sbs.Append($"\n{head.Label} has the {(a.Ascending ? "lowest" : "highest")} {what}: {Number(head.Value, a)}");
                        if (additive && total != 0) sbs.Append($" ({head.Value / total:P1} of the total {Number(total, a)})");
                        sbs.Append('.');
                        if (shown.Count > 1 && !a.Ascending && groups.Count > 2)
                        {
                            var low = groups[groups.Count - 1];
                            sbs.Append($" Lowest: {low.Label} ({Number(low.Value, a)}).");
                        }
                        if (additive && total != 0 && groups.Count > 3 && !a.Ascending)
                        {
                            double top3 = groups.Take(3).Sum(g => g.Value);
                            sbs.Append($" The top 3 make up {top3 / total:P0}.");
                        }
                    }
                    reply.Text = sbs.ToString();
                    reply.Table = additive && total != 0
                        ? Table(new[] { a.GroupBy.Name, a.Measure != null ? $"{a.Aggregation} {a.Measure.Name}" : "Count", "Share", "Rows" },
                            shown.Select(g => new object[] { g.Label, Number(g.Value, a), (g.Value / total).ToString("P1", CultureInfo.CurrentCulture), g.Rows.ToString("N0", CultureInfo.CurrentCulture) }))
                        : Table(new[] { a.GroupBy.Name, a.Measure != null ? $"{a.Aggregation} {a.Measure.Name}" : "Count", "Rows" },
                            shown.Select(g => new object[] { g.Label, Number(g.Value, a), g.Rows.ToString("N0", CultureInfo.CurrentCulture) }));
                    reply.Buttons.Add(new ChatButton("Preview as PivotTable", new RelayCommand(() => OpenPivot(a))));
                    return reply;
                }

                case ActionType.Trend:
                    return Trend(a, snapshot, reply);

                case ActionType.ComparePeriods:
                    return ComparePeriods(a, snapshot, reply);

                case ActionType.Forecast:
                    return await ForecastAsync(a, snapshot, reply);

                case ActionType.CreatePivot:
                    OpenPivot(a);
                    reply.Text = $"Opened a PivotTable preview: {described}. Check the layout on the PivotTables page and press Create.";
                    return reply;

                case ActionType.FilterRows:
                {
                    var rows = new QueryEngine(snapshot).Filter(a.Conditions);
                    reply.Text = $"{described}: {rows.Count:N0} row(s).";
                    var cols = p.Columns.Take(6).ToList();
                    reply.Table = Table(new[] { "Row" }.Concat(cols.Select(c => c.Name)).ToArray(),
                        rows.Take(MaxTableRows).Select(r => new object[] { snapshot.WorksheetRow(r).ToString(CultureInfo.CurrentCulture) }
                            .Concat(cols.Select(c => (object)Show(snapshot.Columns[c.Index][r], c))).ToArray()));
                    if (rows.Count > 0) reply.Buttons.Add(new ChatButton("Select these rows", new RelayCommand(() => SelectRows(rows.Select(snapshot.WorksheetRow)))));
                    var f = FormulaFor(a);
                    if (f != null && f.Spills)
                    {
                        reply.Code = f.Formula;
                        reply.Buttons.Add(new ChatButton("Insert FILTER formula", new AsyncCommand(() => _shell.Formulas.InsertAsync(f.Formula, true, described))));
                    }
                    return reply;
                }

                case ActionType.FindDuplicates:
                {
                    var dups = new QueryEngine(snapshot).Duplicates(a.Column);
                    reply.Text = dups.Count == 0 ? $"No repeated {a.Column.Name} values." : $"{dups.Count:N0} {a.Column.Name} value(s) appear more than once ({dups.Sum(d => d.Rows):N0} rows).";
                    if (dups.Count > 0)
                    {
                        reply.Table = Table(new[] { a.Column.Name, "Times", "First row" },
                            dups.Take(MaxTableRows).Select(d => new object[] { d.Label, d.Rows.ToString("N0", CultureInfo.CurrentCulture), d.Value.ToString("0", CultureInfo.CurrentCulture) }));
                        var set = new HashSet<string>(dups.Select(d => d.Label), StringComparer.OrdinalIgnoreCase);
                        var rows = Enumerable.Range(0, snapshot.RowCount).Where(r => set.Contains(Show(snapshot.Columns[a.Column.Index][r], a.Column))).Select(snapshot.WorksheetRow).ToList();
                        reply.Buttons.Add(new ChatButton("Select duplicate rows", new RelayCommand(() => SelectRows(rows))));
                        reply.Buttons.Add(new ChatButton("Remove duplicates...", new RelayCommand(() => _shell.Navigate(Page.Clean))));
                    }
                    return reply;
                }

                case ActionType.FindIdsWithValues:
                {
                    var matches = new QueryEngine(snapshot).IdsWithAllValues(a.Column, a.Columns2, a.Values);
                    reply.Text = matches.Count == 0 ? $"No {a.Column.Name} has all of {string.Join(", ", a.Values)}." : $"{matches.Count:N0} {a.Column.Name} value(s) have {string.Join(" and ", a.Values)}.";
                    if (matches.Count > 0)
                    {
                        reply.Table = Table(new[] { a.Column.Name, a.Columns2.Name + " values", "Rows" },
                            matches.Take(MaxTableRows).Select(m => new object[] { m.Id, m.Values, string.Join(", ", m.WorksheetRows.Take(6)) }));
                        reply.Buttons.Add(new ChatButton("Select these rows", new RelayCommand(() => SelectRows(matches.SelectMany(m => m.WorksheetRows)))));
                    }
                    return reply;
                }

                case ActionType.GenerateFormula:
                {
                    var ctx = FormulaContext.From(p, s.Capabilities, s.Host.GetContext().SheetName);
                    var result = s.Generator.Generate(a.Request, ctx);
                    var best = result.Suggestions.FirstOrDefault(x => s.Validator.Check(x.Formula, s.Capabilities).IsValid);
                    if (best == null) { reply.IsError = true; reply.Text = string.Join(" ", result.Warnings.DefaultIfEmpty("No formula could be built for that.")); return reply; }
                    reply.Text = (result.Interpretation != null ? "Understood: " + result.Interpretation + "\n" : string.Empty) + best.Explanation;
                    reply.Code = best.Formula;
                    reply.Buttons.Add(new ChatButton("Insert into active cell", new AsyncCommand(() => _shell.Formulas.InsertAsync(best.Formula, best.Spills, best.Title))));
                    reply.Buttons.Add(new ChatButton("See alternatives", new RelayCommand(() => { _shell.Formulas.Request = a.Request; _shell.Navigate(Page.Formulas); ((ICommand)_shell.Formulas.GenerateCommand).Execute(null); })));
                    return reply;
                }

                case ActionType.ExplainFormula:
                {
                    string formula = a.Formula;
                    if (string.IsNullOrWhiteSpace(formula))
                    {
                        var cell = s.Host.GetActiveCell();
                        if (!cell.HasFormula) { reply.IsError = true; reply.Text = $"{cell.SheetName}!{cell.Address} does not contain a formula. Select a formula cell or paste the formula."; return reply; }
                        formula = cell.Formula;
                    }
                    var check = s.Validator.Check(formula, s.Capabilities);
                    reply.Code = formula;
                    if (check.Explanation == null) { reply.IsError = true; reply.Text = check.Issues.FirstOrDefault()?.Detail ?? "The formula could not be read."; return reply; }
                    var sb = new StringBuilder(check.Explanation.Summary);
                    foreach (var step in check.Explanation.Steps.Take(6)) sb.Append("\n").Append(step.Number).Append(". ").Append(step.Description);
                    if (check.Issues.Count > 0) sb.Append("\n\n").Append(string.Join("\n", check.Issues.Take(4).Select(i => $"{i.Severity}: {i.Title}")));
                    reply.Text = sb.ToString();
                    reply.Buttons.Add(new ChatButton("Open in Formula Assistant", new RelayCommand(() => { _shell.Navigate(Page.Formulas); _shell.Formulas.ExplainText(formula); })));
                    return reply;
                }

                case ActionType.CreateReport:
                {
                    var rec = _shell.Recommendations.Where(r => r.Report != null).FirstOrDefault(r => a.Report == null || r.Report.Kind == a.Report);
                    if (rec == null) { reply.IsError = true; reply.Text = $"A {a.Report} report cannot be built from this data's columns. The Reports page lists the ones that can."; reply.Buttons.Add(new ChatButton("Open Reports", new RelayCommand(() => _shell.Navigate(Page.Reports)))); return reply; }
                    var req = rec.Report.Clone();
                    if (a.GroupBy != null && req.Category != null) req.Category = a.GroupBy.Name;
                    if (a.Measure != null && req.Measures.Count > 0 && a.Measure.DataType == ColumnDataType.Number) req.Measures[0] = a.Measure.Name;
                    _shell.Navigate(Page.Reports);
                    await _shell.Reports.OpenAsync(new Recommendation { Kind = RecommendationKind.Report, Title = rec.Title, Explanation = rec.Explanation, Report = req, Score = rec.Score });
                    reply.Text = $"Opened a preview of the {rec.Title}. Adjust it on the Reports page and press Create.";
                    return reply;
                }

                case ActionType.CreateDashboard:
                {
                    var rec = _shell.Recommendations.FirstOrDefault(r => r.Dashboard != null);
                    if (rec == null) { reply.IsError = true; reply.Text = "This data has no grouping or date columns to chart."; return reply; }
                    _shell.Navigate(Page.Dashboard);
                    _shell.Dashboard.Open(rec);
                    reply.Text = "Opened the dashboard designer with a suggested layout. Adjust it and press Create.";
                    return reply;
                }

                case ActionType.CleanData:
                    _shell.Navigate(Page.Clean);
                    reply.Text = "Opened Data Cleaning with the problems found in this data. Preview the changes before applying them.";
                    return reply;
            }
            reply.Text = "Done.";
            return reply;
        }

        // ---- Time questions --------------------------------------------------------------------------

        private static string What(ValidatedAction a) =>
            a.Measure == null || a.Aggregation == Aggregation.Count ? "Rows" : a.Aggregation == Aggregation.Sum ? a.Measure.Name : $"{a.Aggregation} {a.Measure.Name}";

        private static string Pct(double from, double to) =>
            from == 0 ? (to == 0 ? "0%" : "new") : ((to - from) / Math.Abs(from)).ToString("+0.0%;-0.0%;0.0%", CultureInfo.CurrentCulture);

        private static string Signed(double v, ValidatedAction a) => (v > 0 ? "+" : string.Empty) + Number(v, a);

        /// <summary>A note when the newest period has not finished yet (data up to the 9th of the month, say).</summary>
        private static string Incomplete(ValidatedAction a, DateTime periodStart, ForecastPeriod period)
        {
            var max = a.Date?.Dates?.Max;
            if (max == null || period == ForecastPeriod.Day) return null;
            var end = PeriodMath.Next(periodStart, period).AddDays(-1);
            return max.Value.Date < end.Date && max.Value >= periodStart
                ? $"Note: the data runs only to {max.Value:dd-MMM-yyyy}, so {ForecastResult.Label(periodStart, period)} is not complete yet."
                : null;
        }

        private ChatMessage Trend(ValidatedAction a, DatasetSnapshot snapshot, ChatMessage reply)
        {
            var q = new QueryEngine(snapshot);
            var per = a.Period == ForecastPeriod.Auto ? ForecastPeriod.Month : a.Period;
            string unit = ForecastResult.Plural(per, 1);
            if (a.GroupBy != null) return TrendByGroup(a, snapshot, reply, per);
            var rows = q.PeriodTotals(a.Date, a.Measure, a.Aggregation, a.Conditions, per);
            if (rows.Count == 0) { reply.IsError = true; reply.Text = $"No rows with a date in {a.Date.Name} match: {a.Describe()}."; return reply; }
            var sb = new StringBuilder($"{a.Describe()}: {rows.Count} {ForecastResult.Plural(per, rows.Count)}, {ForecastResult.Label(rows[0].Start, per)} to {ForecastResult.Label(rows[rows.Count - 1].Start, per)}.");
            bool additive = a.Aggregation == Aggregation.Sum || a.Aggregation == Aggregation.Count;
            if (additive) sb.Append($"\n- Total {Number(rows.Sum(r => r.Value), a)}, on average {Number(rows.Average(r => r.Value), a)} per {unit}.");
            var hi = rows.OrderByDescending(r => r.Value).First();
            var lo = rows.OrderBy(r => r.Value).First();
            sb.Append($"\n- Highest {ForecastResult.Label(hi.Start, per)} ({Number(hi.Value, a)}), lowest {ForecastResult.Label(lo.Start, per)} ({Number(lo.Value, a)}).");
            if (rows.Count >= 2)
            {
                var last = rows[rows.Count - 1]; var prev = rows[rows.Count - 2];
                sb.Append($"\n- {ForecastResult.Label(last.Start, per)} vs {ForecastResult.Label(prev.Start, per)}: {Signed(last.Value - prev.Value, a)} ({Pct(prev.Value, last.Value)}).");
                int back = per == ForecastPeriod.Month ? 12 : per == ForecastPeriod.Quarter ? 4 : per == ForecastPeriod.Week ? 52 : 0;
                if (back > 0 && rows.Count > back)
                {
                    var ly = rows[rows.Count - 1 - back];
                    sb.Append($"\n- Same {unit} last year ({ForecastResult.Label(ly.Start, per)}): {Pct(ly.Value, last.Value)}.");
                }
                if (rows.Count >= 4)
                {
                    int half = rows.Count / 2;
                    double first = rows.Take(half).Average(r => r.Value), second = rows.Skip(rows.Count - half).Average(r => r.Value);
                    string dir = second > first * 1.03 ? "rising" : second < first * 0.97 ? "falling" : "about flat";
                    sb.Append($"\n- Overall the trend is {dir}: the latest {half} {ForecastResult.Plural(per, half)} average {Pct(first, second)} against the first {half}.");
                }
            }
            var note = Incomplete(a, rows[rows.Count - 1].Start, per);
            if (note != null) sb.Append("\n" + note);
            reply.Text = sb.ToString();
            var shown = rows.Skip(Math.Max(0, rows.Count - 24)).ToList();
            reply.Table = Table(new[] { "Period", What(a), "Change", "Change %", "Rows" },
                shown.Select(r =>
                {
                    int i = rows.IndexOf(r);
                    var p = i > 0 ? rows[i - 1] : null;
                    return new object[] { ForecastResult.Label(r.Start, per), Number(r.Value, a), p == null ? string.Empty : Signed(r.Value - p.Value, a), p == null ? string.Empty : Pct(p.Value, r.Value), r.Rows.ToString("N0", CultureInfo.CurrentCulture) };
                }).Reverse());
            if (rows.Count > shown.Count) reply.Caption = $"Latest {shown.Count} of {rows.Count} {ForecastResult.Plural(per, 2)} shown, newest first";
            reply.Buttons.Add(new ChatButton("Preview as PivotTable", new RelayCommand(() => OpenTrendPivot(a, per))));
            return reply;
        }

        private ChatMessage TrendByGroup(ValidatedAction a, DatasetSnapshot snapshot, ChatMessage reply, ForecastPeriod per)
        {
            var q = new QueryEngine(snapshot);
            var dates = snapshot.Columns[a.Date.Index];
            var groupCol = snapshot.Columns[a.GroupBy.Index];
            var rows = q.Filter(a.Conditions)
                .Select(r => (r, d: Forecaster.ToDate(dates[r]))).Where(x => x.d.HasValue)
                .Select(x => (x.r, p: PeriodMath.Start(x.d.Value, per), g: Show(groupCol[x.r], a.GroupBy))).ToList();
            if (rows.Count == 0) { reply.IsError = true; reply.Text = $"No rows with a date in {a.Date.Name} match: {a.Describe()}."; return reply; }
            var periods = rows.Select(x => x.p).Distinct().OrderBy(x => x).ToList();
            var last = periods[periods.Count - 1];
            DateTime? prev = periods.Count > 1 ? periods[periods.Count - 2] : (DateTime?)null;
            var table = rows.GroupBy(x => string.IsNullOrEmpty(x.g) ? "(blank)" : x.g, StringComparer.OrdinalIgnoreCase).Select(g =>
            {
                double V(DateTime p) { var list = g.Where(x => x.p == p).Select(x => x.r).ToList(); return list.Count == 0 ? 0 : q.Aggregate(a.Measure, a.Aggregation, list); }
                return new { Name = g.First().g ?? "(blank)", Last = V(last), Prev = prev.HasValue ? V(prev.Value) : 0, All = q.Aggregate(a.Measure, a.Aggregation, g.Select(x => x.r).ToList()) };
            }).OrderByDescending(x => x.Last).ToList();
            string L(DateTime d) => ForecastResult.Label(d, per);
            var sb = new StringBuilder($"{a.Describe()} by {a.GroupBy.Name}: {table.Count} {a.GroupBy.Name} value(s), {periods.Count} {ForecastResult.Plural(per, periods.Count)} ({L(periods[0])} to {L(last)}).");
            if (prev.HasValue)
            {
                var growth = table.Where(x => x.Prev != 0).OrderByDescending(x => (x.Last - x.Prev) / Math.Abs(x.Prev)).ToList();
                if (growth.Count > 0)
                {
                    sb.Append($"\n- Best growth {L(prev.Value)} to {L(last)}: {growth[0].Name} ({Pct(growth[0].Prev, growth[0].Last)}).");
                    if (growth.Count > 1) sb.Append($" Weakest: {growth[growth.Count - 1].Name} ({Pct(growth[growth.Count - 1].Prev, growth[growth.Count - 1].Last)}).");
                }
                double tl = table.Sum(x => x.Last), tp = table.Sum(x => x.Prev);
                if (a.Aggregation == Aggregation.Sum || a.Aggregation == Aggregation.Count) sb.Append($"\n- All together: {Number(tp, a)} to {Number(tl, a)} ({Pct(tp, tl)}).");
            }
            var note = Incomplete(a, last, per);
            if (note != null) sb.Append("\n" + note);
            reply.Text = sb.ToString();
            var headers = prev.HasValue
                ? new[] { a.GroupBy.Name, L(prev.Value), L(last), "Change %", "All periods" }
                : new[] { a.GroupBy.Name, L(last), "All periods" };
            reply.Table = Table(headers, table.Take(MaxTableRows).Select(x => prev.HasValue
                ? new object[] { x.Name, Number(x.Prev, a), Number(x.Last, a), Pct(x.Prev, x.Last), Number(x.All, a) }
                : new object[] { x.Name, Number(x.Last, a), Number(x.All, a) }));
            reply.Buttons.Add(new ChatButton("Preview as PivotTable", new RelayCommand(() => OpenTrendPivot(a, per))));
            return reply;
        }

        private ChatMessage ComparePeriods(ValidatedAction a, DatasetSnapshot snapshot, ChatMessage reply)
        {
            var q = new QueryEngine(snapshot);
            var ranges = a.Ranges.OrderBy(r => r.From).ToList();
            List<Condition> Window(PeriodRange r) => a.Conditions.Concat(QueryEngine.Window(a.Date, r)).ToList();
            var values = ranges.Select(r => q.Calculate(a.Measure, a.Aggregation, Window(r))).ToList();
            var sb = new StringBuilder($"{a.Describe()}:");
            for (int i = 0; i < ranges.Count; i++) sb.Append($"\n- {ranges[i].Label}: {Number(values[i].value, a)} ({values[i].rows:N0} row(s))");
            var first = values[0].value; var lastV = values[values.Count - 1].value;
            sb.Append($"\nChange from {ranges[0].Label} to {ranges[ranges.Count - 1].Label}: {Signed(lastV - first, a)} ({Pct(first, lastV)}).");
            var dates = a.Date.Dates;
            var empty = ranges.Where((r, i) => values[i].rows == 0).Select(r => r.Label).ToList();
            if (empty.Count > 0 && dates != null) sb.Append($"\nNo rows in {string.Join(", ", empty)}: the data runs from {dates.Min:dd-MMM-yyyy} to {dates.Max:dd-MMM-yyyy}.");
            else if (dates != null)
            {
                var open = ranges.FirstOrDefault(r => dates.Max >= r.From && dates.Max.Date < r.To.AddDays(-1));
                if (open != null) sb.Append($"\nNote: the data runs only to {dates.Max:dd-MMM-yyyy}, so {open.Label} is not complete; compare like-for-like days if needed.");
            }
            if (a.GroupBy != null)
            {
                var per = ranges.Select(r => q.Summarize(a.GroupBy, a.Measure, a.Aggregation, Window(r)).ToDictionary(g => g.Label, g => g.Value, StringComparer.OrdinalIgnoreCase)).ToList();
                var names = per.SelectMany(d => d.Keys).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                double Get(int i, string n) => per[i].TryGetValue(n, out var v) ? v : 0;
                int lastI = ranges.Count - 1;
                var ordered = names.OrderByDescending(n => Get(lastI, n) - Get(0, n)).ToList();
                if (ordered.Count > 1)
                    sb.Append($"\nBiggest rise: {ordered[0]} ({Signed(Get(lastI, ordered[0]) - Get(0, ordered[0]), a)}); biggest fall: {ordered[ordered.Count - 1]} ({Signed(Get(lastI, ordered[ordered.Count - 1]) - Get(0, ordered[ordered.Count - 1]), a)}).");
                var headers = new[] { a.GroupBy.Name }.Concat(ranges.Select(r => r.Label)).Concat(new[] { "Change", "Change %" }).ToArray();
                reply.Table = Table(headers, names.OrderByDescending(n => Get(lastI, n)).Take(MaxTableRows).Select(n =>
                    new object[] { n }.Concat(ranges.Select((r, i) => (object)Number(Get(i, n), a)))
                        .Concat(new object[] { Signed(Get(lastI, n) - Get(0, n), a), Pct(Get(0, n), Get(lastI, n)) }).ToArray()));
            }
            else
                reply.Table = Table(new[] { "Period", What(a), "Rows", "Change vs " + ranges[0].Label },
                    ranges.Select((r, i) => new object[] { r.Label, Number(values[i].value, a), values[i].rows.ToString("N0", CultureInfo.CurrentCulture), i == 0 ? string.Empty : $"{Signed(values[i].value - first, a)} ({Pct(first, values[i].value)})" }));
            reply.Text = sb.ToString();
            return reply;
        }

        private async Task<ChatMessage> ForecastAsync(ValidatedAction a, DatasetSnapshot snapshot, ChatMessage reply)
        {
            var q = new QueryEngine(snapshot);
            var rows = q.Filter(a.Conditions);
            if (rows.Count == 0) { reply.IsError = true; reply.Text = "No rows match: " + a.Describe() + "."; return reply; }
            bool count = a.Measure == null || a.Aggregation == Aggregation.Count;
            var dcol = snapshot.Columns[a.Date.Index];
            var dates = rows.Select(r => dcol[r]).ToList();
            var values = count ? rows.Select(_ => (object)1.0).ToList() : rows.Select(r => snapshot.Columns[a.Measure.Index][r]).ToList();
            var groups = a.GroupBy != null ? rows.Select(r => snapshot.Columns[a.GroupBy.Index][r]).ToList() : null;
            string filter = a.Conditions.Count == 0 ? string.Empty : " (" + string.Join(", ", a.Conditions.Select(ValidatedAction.DescribeCondition)) + ")";
            var spec = new ForecastSpec
            {
                SourceName = (_shell.Profile?.Region?.SheetName ?? "data") + filter,
                DateColumn = a.Date.Name, ValueColumn = count ? "Rows" : a.Measure.Name, GroupColumn = a.GroupBy?.Name,
                Sum = a.Aggregation != Aggregation.Average, Period = a.Period, Horizon = a.Horizon
            };
            ForecastResult result;
            try { result = await Task.Run(() => Forecaster.Run(dates, values, groups, spec)); }
            catch (ArgumentException ex) { reply.IsError = true; reply.Text = "No forecast: " + ex.Message; return reply; }
            var main = result.Main;
            var per = result.Period;
            var sb = new StringBuilder($"{a.Describe()}.\n{ForecastViewModel.Describe(result, main)}");
            int n = main.Actual.Count;
            if (n > 0) sb.Append($"\nLast actual: {ForecastResult.Label(main.Periods[n - 1], per)} = {TextUtil.FormatNumber(main.Actual[n - 1])}. The range shows where about 80% of outcomes should fall.");
            foreach (var w in result.Warnings.Take(2)) sb.Append("\nNote: " + w);
            reply.Text = sb.ToString();
            var groupSeries = result.Series.Where(s => !s.IsTotal && s.Error == null).ToList();
            if (groupSeries.Count > 0)
            {
                reply.Table = Table(new[] { a.GroupBy.Name, $"Next {spec.Horizon} {ForecastResult.Plural(per, spec.Horizon)}", $"Last {spec.Horizon}", "Change", "Method" },
                    groupSeries.Take(MaxTableRows).Select(s =>
                    {
                        double recent = s.Actual.Skip(Math.Max(0, s.Actual.Count - spec.Horizon)).Sum();
                        return new object[] { s.Name, TextUtil.FormatNumber(s.ForecastTotal), TextUtil.FormatNumber(recent), spec.Sum ? Pct(recent, s.ForecastTotal) : string.Empty, s.ModelName };
                    }));
            }
            else
                reply.Table = Table(new[] { "Period", "Forecast", "Low", "High" },
                    main.FuturePeriods.Select((d, i) => new object[] { ForecastResult.Label(d, per), TextUtil.FormatNumber(main.Forecast[i]), TextUtil.FormatNumber(main.Low[i]), TextUtil.FormatNumber(main.High[i]) }));
            reply.Caption = "Methods tried: " + string.Join(", ", main.Scores.Where(s => s.Skipped == null).Select(s => $"{s.Name} {s.Accuracy:P0}"));
            reply.Buttons.Add(new ChatButton("Create forecast sheet", new AsyncCommand(() => _shell.RunAsync("Writing the forecast...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteForecast(result);
                _shell.Services.Record("report", $"Forecast of {spec.ValueColumn} ({spec.SourceName})", op.Message, op.Success, _shell.Context);
                _shell.ShowBanner(!op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success, op.Message);
                return Task.CompletedTask;
            }))));
            if (!count && a.Conditions.Count == 0)
                reply.Buttons.Add(new ChatButton("Open in Forecast", new RelayCommand(() =>
                {
                    _shell.Navigate(Page.Forecast);
                    _shell.Forecast.IsAverage = !spec.Sum;
                    _shell.Forecast.Open(_shell.Profile?.Region?.SheetName, a.Date.Name, a.Measure.Name, a.GroupBy?.Name, spec.Horizon, a.Period);
                })));
            return reply;
        }

        private void OpenTrendPivot(ValidatedAction a, ForecastPeriod per)
        {
            var spec = new PivotSpec { Name = $"{What(a)} by {ForecastResult.Plural(per, 1)}", SortByValueDescending = false };
            spec.Rows.Add(a.Date.Name);
            spec.DateField = a.Date.Name;
            spec.DateGrouping = per == ForecastPeriod.Year ? DateGrouping.Years : per == ForecastPeriod.Quarter ? DateGrouping.Quarters : DateGrouping.MonthsAndYears;
            if (a.GroupBy != null) spec.Columns.Add(a.GroupBy.Name);
            var countField = a.Measure ?? _shell.Profile.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier) ?? a.Date;
            spec.Values.Add(new PivotValueField
            {
                Field = countField.Name,
                Aggregation = a.Measure == null ? Aggregation.Count : a.Aggregation,
                NumberFormat = a.Measure == null || a.Aggregation == Aggregation.Count ? "#,##0" : "#,##0.00"
            });
            _shell.Navigate(Page.PivotTables);
            _shell.PivotTables.OpenSpec(spec, "From the chat: " + a.Describe());
        }

        // ---- Suggested next questions -----------------------------------------------------------------

        private void Suggest(ValidatedAction a, ChatMessage reply)
        {
            var p = _shell.Profile;
            if (p == null) return;
            var date = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Date && c.Dates != null);
            var cat = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Category && c.TopValues.Count > 1 && c != a.GroupBy && !a.Conditions.Any(x => x.Column == c));
            string m = a.Measure != null && a.Aggregation != Aggregation.Count ? a.Measure.Name.ToLowerInvariant() : "rows";
            var list = reply.Suggestions;
            void Add(string s) { if (s != null && list.Count < 3 && !list.Contains(s)) list.Add(s); }
            switch (a.Type)
            {
                case ActionType.Calculate:
                    if (cat != null) Add($"Same by {cat.Name.ToLowerInvariant()}");
                    if (date != null) Add("Same by month");
                    if (date != null && a.Measure != null) Add("Forecast it for the next 6 months");
                    break;
                case ActionType.Summarize:
                    if (a.GroupBy != null) Add(a.Ascending ? $"Which {a.GroupBy.Name.ToLowerInvariant()} has the highest {m}?" : $"Which {a.GroupBy.Name.ToLowerInvariant()} has the lowest {m}?");
                    if (date != null) Add("Same by month");
                    if (a.GroupBy?.TopValues.Count > 0) Add($"Now only for {a.GroupBy.TopValues[0].Value}");
                    break;
                case ActionType.Trend:
                    Add("Forecast the next 6 months");
                    if (a.Period == ForecastPeriod.Month) Add("Same by quarter"); else Add("Same by month");
                    if (a.GroupBy == null && cat != null) Add($"Same by {cat.Name.ToLowerInvariant()}");
                    break;
                case ActionType.ComparePeriods:
                    if (a.GroupBy == null && cat != null) Add($"Same by {cat.Name.ToLowerInvariant()}");
                    Add("Show the monthly trend");
                    Add("Forecast the next 6 months");
                    break;
                case ActionType.Forecast:
                    if (a.GroupBy == null && cat != null) Add($"Same by {cat.Name.ToLowerInvariant()}");
                    Add(a.Horizon == 12 ? "Next 6 months" : "Next 12 months");
                    Add("Show the monthly trend");
                    break;
                case ActionType.FilterRows:
                    Add("How many?");
                    if (cat != null) Add($"Same by {cat.Name.ToLowerInvariant()}");
                    break;
            }
        }

        private FormulaSuggestion FormulaFor(ValidatedAction a)
        {
            var p = _shell.Profile;
            var req = new FormulaRequest
            {
                Intent = a.Type == ActionType.FilterRows ? FormulaIntent.Filter : a.Aggregation switch
                {
                    Aggregation.Count => FormulaIntent.Count, Aggregation.Average => FormulaIntent.Average,
                    Aggregation.Min => FormulaIntent.Min, Aggregation.Max => FormulaIntent.Max, _ => FormulaIntent.Sum
                },
                Measure = a.Measure
            };
            req.Conditions.AddRange(a.Conditions);
            if (req.Intent != FormulaIntent.Count && req.Intent != FormulaIntent.Filter && req.Measure == null) return null;
            var res = new GenerationResult();
            var s = _shell.Services;
            s.Generator.Build(req, FormulaContext.From(p, s.Capabilities, s.Host.GetContext().SheetName), res);
            return res.Suggestions.FirstOrDefault(x => x.RequiredLevel <= s.Capabilities.Level && s.Validator.Check(x.Formula, s.Capabilities).IsValid);
        }

        private void OpenPivot(ValidatedAction a)
        {
            var spec = new PivotSpec { Name = a.Measure != null ? $"{a.GroupBy.Name}-wise {a.Measure.Name}" : $"{a.GroupBy.Name}-wise count", SortByValueDescending = true };
            spec.Rows.Add(a.GroupBy.Name);
            if (a.Columns2 != null && a.Columns2 != a.GroupBy) spec.Columns.Add(a.Columns2.Name);
            var countField = a.Measure ?? _shell.Profile.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier) ?? a.GroupBy;
            spec.Values.Add(new PivotValueField
            {
                Field = countField.Name,
                Aggregation = a.Measure == null ? Aggregation.Count : a.Aggregation,
                NumberFormat = a.Measure == null || a.Aggregation == Aggregation.Count ? "#,##0" : "#,##0.00"
            });
            if (a.GroupBy.Role == ColumnRole.Date) { spec.DateField = a.GroupBy.Name; spec.DateGrouping = DateGrouping.Months; spec.SortByValueDescending = false; }
            _shell.Navigate(Page.PivotTables);
            _shell.PivotTables.OpenSpec(spec, "From the chat: " + a.Describe());
        }

        private void SelectRows(IEnumerable<int> worksheetRows)
        {
            var region = _shell.Profile?.Region;
            if (region == null) return;
            var sb = new StringBuilder();
            int count = 0;
            foreach (var row in worksheetRows.Distinct().OrderBy(r => r))
            {
                var part = ExcelAddress.Range(row, region.FirstColumn, row, region.LastColumn, absolute: false);
                if (sb.Length + part.Length + 1 > 250) break;
                if (sb.Length > 0) sb.Append(',');
                sb.Append(part);
                count++;
            }
            try { _shell.Services.Host.GoTo(region.SheetName, sb.ToString()); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, "Could not select the rows: " + ex.Message); }
        }

        private static string Number(double v, ValidatedAction a) =>
            a.Measure == null || a.Aggregation == Aggregation.Count ? v.ToString("N0", CultureInfo.CurrentCulture) : TextUtil.FormatNumber(v);

        private static string Show(object v, ColumnProfile c) => v switch
        {
            null => string.Empty,
            double d when c.Role == ColumnRole.Date && d >= 1 && d < 2958466 => DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.CurrentCulture),
            double d => d.ToString("G15", CultureInfo.CurrentCulture),
            string s => s.Trim(),
            _ => Convert.ToString(v, CultureInfo.CurrentCulture)
        };

        private static System.Data.DataView Table(string[] headers, IEnumerable<object[]> rows)
        {
            var dt = new DataTable();
            for (int i = 0; i < headers.Length; i++) dt.Columns.Add(new DataColumn("c" + i, typeof(string)) { Caption = headers[i] });
            foreach (var r in rows) dt.Rows.Add(r.Select(x => (object)Convert.ToString(x, CultureInfo.CurrentCulture)).ToArray());
            return dt.DefaultView;
        }
    }
}
