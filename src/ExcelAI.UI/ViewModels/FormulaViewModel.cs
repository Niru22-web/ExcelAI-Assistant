using System;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class FormulaSuggestionItem
    {
        public FormulaSuggestionItem(FormulaViewModel owner, FormulaSuggestion s, ExcelCapabilities caps)
        {
            Suggestion = s;
            Compatible = s.RequiredLevel <= caps.Level;
            InsertCommand = new AsyncCommand(() => owner.InsertAsync(s.Formula, s.Spills, s.Title), () => !owner.Shell.IsBusy);
            CopyCommand = new RelayCommand(() => owner.Copy(s.Formula));
            ExplainCommand = new RelayCommand(() => owner.ExplainText(s.Formula));
        }

        public FormulaSuggestion Suggestion { get; }
        public string Title => Suggestion.Title;
        public string Formula => Suggestion.Formula;
        public string Explanation => Suggestion.Explanation + (Suggestion.Notes.Count > 0 ? " " + string.Join(" ", Suggestion.Notes) : string.Empty);
        public bool Compatible { get; }
        public string LevelText => (Suggestion.Spills ? "Spills  |  " : string.Empty) + "Needs " + Suggestion.RequiredLevel.DisplayName() + (Compatible ? string.Empty : " (not available here)");
        public ICommand InsertCommand { get; }
        public ICommand CopyCommand { get; }
        public ICommand ExplainCommand { get; }
    }

    public sealed class IssueItem
    {
        public IssueItem(FormulaViewModel owner, FormulaIssue issue)
        {
            Issue = issue;
            UseCommand = new RelayCommand(() => owner.FormulaText = issue.SuggestedFormula, () => issue.HasSuggestion);
            InsertCommand = new AsyncCommand(() => owner.InsertAsync(issue.SuggestedFormula, false, issue.Title), () => issue.HasSuggestion && !owner.Shell.IsBusy);
        }
        public FormulaIssue Issue { get; }
        public string Severity => Issue.Severity switch { IssueSeverity.Error => "Error", IssueSeverity.Warning => "Warning", _ => "Suggestion" };
        public string Title => Issue.Title;
        public string Detail => Issue.Detail;
        public string SuggestedFormula => Issue.SuggestedFormula;
        public bool HasSuggestion => Issue.HasSuggestion;
        public ICommand UseCommand { get; }
        public ICommand InsertCommand { get; }
    }

    public sealed class FormulaViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private string _request;
        private string _interpretation;
        private string _formulaText;
        private string _explainSummary;
        private string _cellNote;
        private string _search;
        private bool _generateTab = true;

        public FormulaViewModel(ShellViewModel shell)
        {
            _shell = shell;
            GenerateCommand = new AsyncCommand(GenerateAsync, () => !shell.IsBusy && !string.IsNullOrWhiteSpace(Request));
            ReadActiveCellCommand = new RelayCommand(ReadActiveCell, () => !shell.IsBusy);
            ExplainCommand = new RelayCommand(() => ExplainText(FormulaText), () => !string.IsNullOrWhiteSpace(FormulaText));
            InsertTextCommand = new AsyncCommand(() => InsertAsync(FormulaText, false, "Formula"), () => !shell.IsBusy && !string.IsNullOrWhiteSpace(FormulaText));
            ShowGenerateCommand = new RelayCommand(() => GenerateTab = true);
            ShowExplainCommand = new RelayCommand(() => GenerateTab = false);
            UseExampleCommand = new RelayCommand(p => Request = p as string);
            foreach (var f in shell.Services.Functions.Search(null).Take(40)) Library.Add(f);
            shell.AnalysisChanged += (s, e) => { OnPropertyChanged(nameof(DatasetText)); OnPropertyChanged(nameof(Examples)); };
        }

        /// <summary>Example requests built from the analyzed dataset's own columns and values.</summary>
        public System.Collections.Generic.IEnumerable<string> Examples
        {
            get
            {
                var p = _shell.Profile;
                if (p == null)
                    return new[] { "total amount where status is Paid", "center-wise revenue", "count of unique customer", "top 10 by amount", "find duplicate invoice no" };
                var list = new System.Collections.Generic.List<string>();
                var m = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Measure && c.Tag != SemanticTag.Price) ?? p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Measure);
                var cat = p.Columns.Where(c => c.Role == ColumnRole.Category && c.TopValues.Count > 0).OrderBy(c => Math.Abs(c.DistinctCount - 10)).FirstOrDefault();
                var id = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Identifier);
                var date = p.Columns.FirstOrDefault(c => c.Role == ColumnRole.Date && c.Dates != null);
                if (m != null && cat != null) list.Add($"total {m.Name} for {cat.TopValues[0].Value}");
                if (m != null && cat != null) list.Add($"{cat.Name}-wise {m.Name}");
                if (cat != null) list.Add($"count of unique {cat.Name}");
                if (m != null) list.Add($"top 10 by {m.Name}");
                if (id != null) list.Add($"find duplicate {id.Name}");
                if (m != null && date != null) list.Add($"total {m.Name} in {date.Dates.Max:MMMM yyyy}");
                return list;
            }
        }

        public ShellViewModel Shell => _shell;
        public ICommand GenerateCommand { get; }
        public ICommand ReadActiveCellCommand { get; }
        public ICommand ExplainCommand { get; }
        public ICommand InsertTextCommand { get; }
        public ICommand ShowGenerateCommand { get; }
        public ICommand ShowExplainCommand { get; }
        public ICommand UseExampleCommand { get; }

        public bool GenerateTab
        {
            get => _generateTab;
            set { if (Set(ref _generateTab, value)) OnPropertyChanged(nameof(ExplainTab)); }
        }
        public bool ExplainTab => !_generateTab;

        public string DatasetText => _shell.Profile == null
            ? "Formulas use the columns of the analyzed data. The current selection is analyzed automatically when you generate."
            : $"Using {_shell.Profile.Region} ({_shell.Profile.ColumnCount} columns: {string.Join(", ", _shell.Profile.Columns.Take(6).Select(c => c.Name))}{(_shell.Profile.ColumnCount > 6 ? ", ..." : string.Empty)})";

        public string Request { get => _request; set => Set(ref _request, value); }
        public string Interpretation { get => _interpretation; private set => Set(ref _interpretation, value); }
        public ObservableCollection<FormulaSuggestionItem> Suggestions { get; } = new ObservableCollection<FormulaSuggestionItem>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();

        public string FormulaText { get => _formulaText; set => Set(ref _formulaText, value); }
        public string ExplainSummary { get => _explainSummary; private set => Set(ref _explainSummary, value); }
        public string CellNote { get => _cellNote; private set => Set(ref _cellNote, value); }
        public ObservableCollection<ExplanationStep> Steps { get; } = new ObservableCollection<ExplanationStep>();
        public ObservableCollection<IssueItem> Issues { get; } = new ObservableCollection<IssueItem>();

        public string Search
        {
            get => _search;
            set
            {
                if (!Set(ref _search, value)) return;
                Library.Clear();
                foreach (var f in _shell.Services.Functions.Search(value).Take(40)) Library.Add(f);
            }
        }
        public ObservableCollection<FunctionInfo> Library { get; } = new ObservableCollection<FunctionInfo>();

        private async Task GenerateAsync()
        {
            if (!await _shell.EnsureAnalysisAsync()) return;
            var caps = _shell.Services.Capabilities;
            var ctx = FormulaContext.From(_shell.Profile, caps, _shell.Services.Host.GetContext().SheetName);
            var result = _shell.Services.Generator.Generate(Request, ctx);

            Suggestions.Clear();
            Warnings.Clear();
            Interpretation = result.Interpretation == null ? null : "Understood: " + result.Interpretation;
            foreach (var w in result.Warnings) Warnings.Add(w);

            // Every generated formula is re-validated before it is offered.
            foreach (var s in result.Suggestions)
            {
                var check = _shell.Services.Validator.Check(s.Formula, caps);
                if (!check.IsValid && s.RequiredLevel <= caps.Level)
                {
                    _shell.Services.Log.Warn($"Generated formula failed validation and was dropped: {s.Formula} :: {string.Join("; ", check.Issues.Select(i => i.Title))}");
                    continue;
                }
                Suggestions.Add(new FormulaSuggestionItem(this, s, caps));
            }
            if (Suggestions.Count == 0 && Warnings.Count == 0)
                Warnings.Add("No formula could be built for that request.");
        }

        public void ShowSuggestion(FormulaSuggestion s, string title)
        {
            GenerateTab = true;
            Request = title;
            Interpretation = "Recommended for the analyzed data";
            Warnings.Clear();
            Suggestions.Clear();
            Suggestions.Add(new FormulaSuggestionItem(this, s, _shell.Services.Capabilities));
        }

        private void ReadActiveCell()
        {
            try
            {
                var cell = _shell.Services.Host.GetActiveCell();
                GenerateTab = false;
                if (!cell.HasFormula)
                {
                    FormulaText = null;
                    Steps.Clear();
                    Issues.Clear();
                    ExplainSummary = null;
                    CellNote = $"{cell.SheetName}!{cell.Address} does not contain a formula" + (cell.IsEmpty ? " (it is empty)." : $" (it contains the value {cell.DisplayText}).");
                    return;
                }
                FormulaText = cell.Formula;
                ExplainText(cell.Formula);
                var note = $"Formula from {cell.SheetName}!{cell.Address}, current result: {cell.DisplayText}.";
                var err = FormulaValidator.ExplainErrorValue(cell.ErrorText);
                CellNote = err == null ? note : note + " " + err;
            }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); }
            catch (Exception ex)
            {
                _shell.Services.Log.Error("Reading the active cell failed.", ex);
                _shell.ShowBanner(BannerKind.Error, "Could not read the active cell: " + ex.Message);
            }
        }

        public void ExplainText(string formula)
        {
            GenerateTab = false;
            if (FormulaText != formula) { FormulaText = formula; CellNote = null; }
            Steps.Clear();
            Issues.Clear();
            var check = _shell.Services.Validator.Check(formula, _shell.Services.Capabilities);
            if (check.Explanation != null)
            {
                ExplainSummary = check.Explanation.Summary + $" Requires {check.Explanation.RequiredLevel.DisplayName()} or later.";
                foreach (var s in check.Explanation.Steps) Steps.Add(s);
            }
            else ExplainSummary = "The formula could not be read. Fix the syntax error below.";
            foreach (var i in check.Issues.OrderBy(i => i.Severity)) Issues.Add(new IssueItem(this, i));
            if (check.Issues.Count == 0) ExplainSummary += " No problems found.";
        }

        public void Copy(string formula)
        {
            try
            {
                Clipboard.SetText(formula);
                _shell.ShowBanner(BannerKind.Success, "Formula copied to the clipboard.");
            }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, "The clipboard is in use by another program: " + ex.Message); }
        }

        public Task InsertAsync(string formula, bool spills, string title)
        {
            var services = _shell.Services;
            CellInfo cell;
            try { cell = services.Host.GetActiveCell(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return Task.CompletedTask; }

            var check = services.Validator.Check(formula, services.Capabilities);
            if (!check.IsValid)
            {
                _shell.ShowBanner(BannerKind.Warning, "The formula was not inserted: " + check.Issues.First(i => i.Severity == IssueSeverity.Error).Title + ".");
                return Task.CompletedTask;
            }
            if (cell.SheetProtected && cell.IsLocked)
            {
                _shell.ShowBanner(BannerKind.Warning, $"{cell.SheetName} is protected and {cell.Address} is locked. Unprotect the sheet (Review > Unprotect Sheet) or choose an unlocked cell.");
                return Task.CompletedTask;
            }
            if (!cell.IsEmpty && !services.Dialogs.Confirm("Replace cell contents?",
                    $"{cell.SheetName}!{cell.Address} already contains:\n\n{(cell.HasFormula ? cell.Formula : cell.DisplayText)}\n\nReplace it with:\n\n{formula}"))
                return Task.CompletedTask;

            return _shell.RunAsync("Inserting formula...", (ct, progress) =>
            {
                var result = services.Host.InsertFormula(formula, spills);
                services.Record("formula", (result.Success ? "Inserted " : "Failed to insert ") + title, formula, result.Success, _shell.Context);
                if (result.Success)
                {
                    try { services.FormulaStore?.SaveFormula(new SavedFormula { Request = Request, Title = title, Formula = formula }); }
                    catch (Exception ex) { services.Log.Warn("Could not save formula history.", ex); }
                }
                _shell.ShowBanner(result.Success ? (result.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success) : BannerKind.Error,
                    result.Message + (result.Warnings.Count > 0 ? " " + string.Join(" ", result.Warnings) : string.Empty));
                return Task.CompletedTask;
            });
        }
    }
}
