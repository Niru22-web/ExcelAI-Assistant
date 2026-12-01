using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Input;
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
        public bool HasTable => Table != null;
        public bool HasButtons => Buttons.Count > 0;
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
        private string _input;

        public ChatViewModel(ShellViewModel shell)
        {
            _shell = shell;
            _intents = new IntentService(shell.Services.Log);
            SendCommand = new AsyncCommand(() => SendAsync(Input), () => !shell.IsBusy && !string.IsNullOrWhiteSpace(Input));
            ExampleCommand = new AsyncCommand(p => SendAsync(p as string), _ => !shell.IsBusy);
            ClearCommand = new RelayCommand(() => { Messages.Clear(); _history.Clear(); Welcome(); });
            shell.AnalysisChanged += (s, e) => OnPropertyChanged(nameof(Examples));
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
                if (cat != null && m != null) list.Add($"Show me {cat.Name.ToLowerInvariant()}-wise {m.Name.ToLowerInvariant()}");
                if (id != null) list.Add($"Find duplicate {id.Name}");
                if (m != null && cat != null) list.Add($"Total {m.Name.ToLowerInvariant()} for {cat.TopValues[0].Value}");
                if (status != null && status.KnownValues.Count >= 2) list.Add($"Find {id?.Name ?? "rows"} where {status.KnownValues[0]} and {status.KnownValues[1]} both exist");
                list.Add("Create a monthly summary report");
                list.Add("Create a dashboard using this dataset");
                list.Add("Explain this formula");
                return list.Take(6);
            }
        }

        public void RefreshMode() => OnPropertyChanged(nameof(ModeText));

        private void Welcome() => Messages.Insert(0, new ChatMessage
        {
            Text = "Ask about the selected data in plain language: totals, X-wise summaries, duplicates, rows that match conditions, formulas, PivotTables, reports or dashboards. " +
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
            var context = new IntentContext { Profile = _shell.Profile, Capabilities = _shell.Services.Capabilities };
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
                                 "I can: total, count or average values with conditions; give X-wise summaries; list matching rows; find duplicates or IDs that have several statuses; " +
                                 "write and explain formulas; and open previews of PivotTables, reports, dashboards and cleaning.";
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
                    var shown = groups.Take(Math.Min(a.TopN > 0 && a.TopN < MaxTableRows ? a.TopN : MaxTableRows, MaxTableRows)).ToList();
                    reply.Text = $"{described}: {groups.Count:N0} group(s)" + (groups.Count > shown.Count ? $", largest {shown.Count} shown." : ".");
                    reply.Table = Table(new[] { a.GroupBy.Name, a.Measure != null ? $"{a.Aggregation} {a.Measure.Name}" : "Count", "Rows" },
                        shown.Select(g => new object[] { g.Label, Number(g.Value, a), g.Rows.ToString("N0", CultureInfo.CurrentCulture) }));
                    reply.Buttons.Add(new ChatButton("Preview as PivotTable", new RelayCommand(() => OpenPivot(a))));
                    return reply;
                }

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
