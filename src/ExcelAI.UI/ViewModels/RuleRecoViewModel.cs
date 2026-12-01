using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    /// <summary>One editable item rule.</summary>
    public sealed class RuleRow : ObservableObject
    {
        private string _pattern, _match, _entryBy;
        private bool _active = true;
        private string _counts;
        private readonly Action _changed;

        public RuleRow(MatchRule rule, Action changed, ICommand remove)
        {
            _pattern = rule.Pattern; _match = MatchRule.MatchName(rule.Match); _entryBy = rule.EntryBy; _active = rule.Active;
            _changed = changed; RemoveCommand = remove;
        }

        public static IReadOnlyList<string> MatchTypes { get; } = new[] { "Starts With", "Contains", "Exact Match", "Ends With" };
        public string Pattern { get => _pattern; set { if (Set(ref _pattern, value)) _changed(); } }
        public string Match { get => _match; set { if (value != null && Set(ref _match, value)) _changed(); } }
        public string EntryBy { get => _entryBy; set { if (Set(ref _entryBy, value)) _changed(); } }
        public bool Active { get => _active; set { if (Set(ref _active, value)) _changed(); } }
        /// <summary>"12 matched, 3 new" after a run.</summary>
        public string Counts { get => _counts; set => Set(ref _counts, value); }
        public ICommand RemoveCommand { get; }

        public MatchRule ToRule() => new MatchRule { Pattern = _pattern?.Trim(), Match = MatchRule.ParseMatch(_match), EntryBy = string.IsNullOrWhiteSpace(_entryBy) ? null : _entryBy.Trim(), Active = _active };
    }

    /// <summary>A distinct item of the chosen column, offered as a starting point for a rule.</summary>
    public sealed class ItemSuggestion
    {
        public string Value { get; set; }
        public int Count { get; set; }
        public string CountText => Count.ToString("N0", CultureInfo.CurrentCulture);
    }

    /// <summary>A new record shown in the preview.</summary>
    public sealed class RuleRecoLine
    {
        public string Row { get; set; }
        public string Item { get; set; }
        public string EntryBy { get; set; }
        public string Rule { get; set; }
    }

    /// <summary>
    /// Item rules of the Reconcile page: picks the records of sheet A whose Description/Item matches the saved rules (and Entry By).
    /// Without a second sheet the new picked records are appended to the Reco sheet; with one, only the picked records are
    /// reconciled. Rules and column choices are saved, so next month's upload is one click.
    /// </summary>
    public sealed class RuleRecoViewModel : ObservableObject
    {
        public const string NoEntryBy = "(none - write the rule's Entry By as a label)";
        public const string WholeRow = "(whole row - identical rows are the same record)";
        private const string KeyRules = "rulereco.rules", KeyItem = "rulereco.itemColumn", KeyEntry = "rulereco.entryByColumn", KeyId = "rulereco.keyColumn",
            KeyTarget = "rulereco.target", KeySkip = "rulereco.skipRemoved", KeyIdentical = "rulereco.keepIdentical";

        private readonly ShellViewModel _shell;
        private string _itemColumn, _entryByColumn = NoEntryBy, _keyColumn = WholeRow, _target = "Reco", _itemSearch, _rulesSheet, _resultText, _loadedText;
        private bool _skipRemoved = true, _keepIdentical, _loading;
        private SourceTable _table;
        private RuleRecoResult _result;

        public RuleRecoViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _target = s.Get(KeyTarget, "Reco");
            _skipRemoved = s.Get(KeySkip, "1") != "0";
            _keepIdentical = s.Get(KeyIdentical, "0") == "1";
            RemoveRuleCommand = new RelayCommand(p => { if (p is RuleRow r) { Rules.Remove(r); RulesChanged(); } });
            foreach (var rule in RuleMatcher.Deserialize(s.Get(KeyRules)))
                Rules.Add(new RuleRow(rule, RulesChanged, RemoveRuleCommand));
            AddRuleCommand = new RelayCommand(() => { Rules.Add(new RuleRow(new MatchRule { Pattern = string.Empty }, RulesChanged, RemoveRuleCommand)); RulesChanged(); });
            AddSuggestionCommand = new RelayCommand(p =>
            {
                if (p is ItemSuggestion it && !Rules.Any(r => RuleMatcher.Normalize(r.Pattern) == RuleMatcher.Normalize(it.Value)))
                {
                    Rules.Add(new RuleRow(new MatchRule { Pattern = it.Value, Match = RuleMatchType.StartsWith }, RulesChanged, RemoveRuleCommand));
                    RulesChanged();
                }
            });
            ImportRulesCommand = new RelayCommand(ImportRules, () => !shell.IsBusy && !string.IsNullOrEmpty(_rulesSheet));
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _result != null && _result.NewCount > 0);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> EntryByColumns { get; } = new ObservableCollection<string> { NoEntryBy };
        public ObservableCollection<string> KeyColumns { get; } = new ObservableCollection<string> { WholeRow };
        public ObservableCollection<RuleRow> Rules { get; } = new ObservableCollection<RuleRow>();
        public ObservableCollection<ItemSuggestion> Suggestions { get; } = new ObservableCollection<ItemSuggestion>();
        public ObservableCollection<RuleRecoLine> NewLines { get; } = new ObservableCollection<RuleRecoLine>();
        public ObservableCollection<string> SummaryLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        private List<ItemSuggestion> _allItems = new List<ItemSuggestion>();

        public ICommand AddRuleCommand { get; }
        public ICommand RemoveRuleCommand { get; }
        public ICommand AddSuggestionCommand { get; }
        public ICommand ImportRulesCommand { get; }
        public ICommand CreateCommand { get; }

        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        /// <summary>True when the rules can run: a table, an item column and at least one active rule.</summary>
        public bool IsReady => _table != null && !string.IsNullOrEmpty(_itemColumn) && ActiveRules.Count > 0;
        public List<MatchRule> AllRules => Rules.Select(r => r.ToRule()).ToList();
        public List<MatchRule> ActiveRules => AllRules.Where(r => r.Active && !string.IsNullOrWhiteSpace(r.Pattern)).ToList();
        public string EntryByColumnOrNull => _entryByColumn == NoEntryBy ? null : _entryByColumn;
        /// <summary>Raised when anything that changes the picked records changes (rules, columns).</summary>
        public event Action Changed;
        public string ItemColumn
        {
            get => _itemColumn;
            set { if (value != null && Set(ref _itemColumn, value)) { if (!_loading) _shell.Services.Settings.Set(KeyItem, value); LoadSuggestions(); Invalidate(); } }
        }
        public string EntryByColumn
        {
            get => _entryByColumn;
            set { if (value != null && Set(ref _entryByColumn, value)) { if (!_loading) _shell.Services.Settings.Set(KeyEntry, value == NoEntryBy ? string.Empty : value); Invalidate(); } }
        }
        public string KeyColumn
        {
            get => _keyColumn;
            set { if (value != null && Set(ref _keyColumn, value)) { if (!_loading) _shell.Services.Settings.Set(KeyId, value == WholeRow ? string.Empty : value); OnPropertyChanged(nameof(IsWholeRow)); Invalidate(); } }
        }
        public bool IsWholeRow => _keyColumn == WholeRow;
        public string TargetSheet { get => _target; set { if (Set(ref _target, value)) { _shell.Services.Settings.Set(KeyTarget, value ?? string.Empty); Invalidate(); } } }
        public bool SkipRemoved { get => _skipRemoved; set { if (Set(ref _skipRemoved, value)) { _shell.Services.Settings.Set(KeySkip, value ? "1" : "0"); Invalidate(); } } }
        public bool KeepIdenticalRows { get => _keepIdentical; set { if (Set(ref _keepIdentical, value)) { _shell.Services.Settings.Set(KeyIdentical, value ? "1" : "0"); Invalidate(); } } }
        public string ItemSearch { get => _itemSearch; set { if (Set(ref _itemSearch, value)) RefreshSuggestions(); } }
        public string RulesSheet { get => _rulesSheet; set { if (Set(ref _rulesSheet, value)) CommandManager.InvalidateRequerySuggested(); } }
        public bool HasTable => _table != null;
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string CreateText => _result == null ? "Add records" : _result.NewCount == 0 ? $"Nothing new for {_target}" : $"Add {_result.NewCount:N0} new record(s) to {_target}";
        public string RulesText
        {
            get
            {
                int active = Rules.Count(r => r.Active && !string.IsNullOrWhiteSpace(r.Pattern));
                return Rules.Count == 0 ? "No rules yet. Add one, pick items from the list below, or import a rules sheet."
                    : $"{active} of {Rules.Count} rule(s) active. Rules are saved automatically and used again next month.";
            }
        }

        /// <summary>Sheets offered for importing rules.</summary>
        public void LoadSheets(IEnumerable<string> names)
        {
            var list = names.ToList();
            Sync(Sheets, list);
            if (_rulesSheet == null || !list.Contains(_rulesSheet))
            {
                _rulesSheet = list.FirstOrDefault(n => n.IndexOf("rule", StringComparison.OrdinalIgnoreCase) >= 0);
                OnPropertyChanged(nameof(RulesSheet));
            }
        }

        private static void Sync(ObservableCollection<string> target, IList<string> wanted)
        {
            for (int i = target.Count - 1; i >= 0; i--) if (!wanted.Contains(target[i])) target.RemoveAt(i);
            for (int i = 0; i < wanted.Count; i++)
            {
                if (i < target.Count && target[i] == wanted[i]) continue;
                if (target.Contains(wanted[i])) target.Remove(wanted[i]);
                target.Insert(i, wanted[i]);
            }
        }

        /// <summary>The records sheet (sheet A) was read: offer its columns and items.</summary>
        public void SetTable(SourceTable table)
        {
            _table = table;
            if (table != null) ApplyColumns(table);
            else { _allItems = new List<ItemSuggestion>(); RefreshSuggestions(); }
            LoadedText = table == null ? null : $"{table.Name}: {table.RowCount:N0} record(s). Every record is checked, including rows hidden by a filter.";
            OnPropertyChanged(nameof(HasTable));
            Invalidate();
        }

        private void ApplyColumns(SourceTable table)
        {
            var headers = table.Headers.Where(h => h.Length > 0).ToList();
            var s = _shell.Services.Settings;
            _loading = true;
            try
            {
                Sync(Columns, headers);
                Sync(EntryByColumns, new[] { NoEntryBy }.Concat(headers).ToList());
                Sync(KeyColumns, new[] { WholeRow }.Concat(headers).ToList());
                string Pick(string saved, string suggestion) => headers.FirstOrDefault(h => string.Equals(h, saved, StringComparison.OrdinalIgnoreCase)) ?? suggestion;
                _itemColumn = Pick(s.Get(KeyItem), RuleMatcher.SuggestItemColumn(headers) ?? headers.FirstOrDefault());
                var savedEntry = s.Get(KeyEntry);
                _entryByColumn = savedEntry == null ? RuleMatcher.SuggestEntryByColumn(headers) ?? NoEntryBy : Pick(savedEntry, NoEntryBy);
                _keyColumn = Pick(s.Get(KeyId), WholeRow);
                OnPropertyChanged(nameof(ItemColumn));
                OnPropertyChanged(nameof(EntryByColumn));
                OnPropertyChanged(nameof(KeyColumn));
                OnPropertyChanged(nameof(IsWholeRow));
            }
            finally { _loading = false; }
            LoadSuggestions();
        }

        private void LoadSuggestions()
        {
            _allItems = new List<ItemSuggestion>();
            if (_table != null && !string.IsNullOrEmpty(_itemColumn))
                _allItems = ColumnSplitter.DistinctValues(_table, _itemColumn).Where(v => v.Key.Length > 0)
                    .OrderByDescending(v => v.Count).Select(v => new ItemSuggestion { Value = v.Value, Count = v.Count }).ToList();
            RefreshSuggestions();
        }

        private void RefreshSuggestions()
        {
            var q = RuleMatcher.Normalize(_itemSearch);
            Suggestions.Clear();
            foreach (var s in _allItems.Where(i => q.Length == 0 || RuleMatcher.Normalize(i.Value).Contains(q)).Take(200)) Suggestions.Add(s);
        }

        private void RulesChanged()
        {
            _shell.Services.Settings.Set(KeyRules, RuleMatcher.Serialize(Rules.Select(r => r.ToRule())));
            OnPropertyChanged(nameof(RulesText));
            Invalidate();
        }

        private void Invalidate()
        {
            Changed?.Invoke();
            if (_result == null) { CommandManager.InvalidateRequerySuggested(); return; }
            _result = null;
            foreach (var r in Rules) r.Counts = null;
            OnPropertyChanged(nameof(HasResult));
            OnPropertyChanged(nameof(CreateText));
            CommandManager.InvalidateRequerySuggested();
        }

        /// <summary>Reads rules from a sheet with columns like Item Pattern | Match | Entry By (one rule per row).</summary>
        private void ImportRules()
        {
            try
            {
                var t = _shell.Services.Host.ReadSheetTable(_rulesSheet);
                int pattern = Array.FindIndex(t.Headers, h => System.Text.RegularExpressions.Regex.IsMatch(h, "pattern|item|description|narration", System.Text.RegularExpressions.RegexOptions.IgnoreCase));
                int match = Array.FindIndex(t.Headers, h => System.Text.RegularExpressions.Regex.IsMatch(h, "^\\s*match|condition|rule type|operator", System.Text.RegularExpressions.RegexOptions.IgnoreCase));
                int entry = Array.FindIndex(t.Headers, h => System.Text.RegularExpressions.Regex.IsMatch(h, "entry\\s*by|entered|user|maker", System.Text.RegularExpressions.RegexOptions.IgnoreCase));
                if (pattern < 0) { _shell.ShowBanner(BannerKind.Warning, $"{_rulesSheet} needs a column named like \"Item Pattern\" (and optionally \"Match\" and \"Entry By\")."); return; }
                int added = 0, skipped = 0;
                for (int r = 0; r < t.RowCount; r++)
                {
                    var p = Convert.ToString(t.Rows[r, pattern], CultureInfo.CurrentCulture)?.Trim();
                    if (string.IsNullOrEmpty(p)) continue;
                    var rule = new MatchRule
                    {
                        Pattern = p,
                        Match = match >= 0 ? MatchRule.ParseMatch(Convert.ToString(t.Rows[r, match], CultureInfo.CurrentCulture)) : RuleMatchType.StartsWith,
                        EntryBy = entry >= 0 ? Convert.ToString(t.Rows[r, entry], CultureInfo.CurrentCulture)?.Trim() : null
                    };
                    if (Rules.Any(x => RuleMatcher.Normalize(x.Pattern) == RuleMatcher.Normalize(rule.Pattern) && MatchRule.ParseMatch(x.Match) == rule.Match
                                       && RuleMatcher.Normalize(x.EntryBy) == RuleMatcher.Normalize(rule.EntryBy))) { skipped++; continue; }
                    Rules.Add(new RuleRow(rule, RulesChanged, RemoveRuleCommand));
                    added++;
                }
                RulesChanged();
                _shell.ShowBanner(BannerKind.Success, $"Imported {added} rule(s) from {_rulesSheet}" + (skipped > 0 ? $"; {skipped} were already in the list." : "."));
            }
            catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); }
        }

        private RuleRecoSpec BuildSpec() => new RuleRecoSpec
        {
            SourceName = _table?.Name,
            ItemColumn = _itemColumn,
            EntryByColumn = _entryByColumn == NoEntryBy ? null : _entryByColumn,
            KeyColumns = _keyColumn == WholeRow ? new List<string>() : new List<string> { _keyColumn },
            Rules = Rules.Select(r => r.ToRule()).ToList(),
            TargetSheet = (_target ?? string.Empty).Trim(),
            SkipRemoved = _skipRemoved,
            KeepIdenticalRows = _keepIdentical
        };

        /// <summary>Picks the records of the (freshly read) table and works out which are new for the Reco sheet. Call inside a shell operation.</summary>
        public async Task PreviewAsync(SourceTable table, CancellationToken ct)
        {
            _table = table;
            var spec = BuildSpec();
            var target = _shell.Services.Host.ReadRecoTarget(spec.TargetSheet);
            var result = await Task.Run(() => RuleMatcher.Run(table, spec, target, DateTime.Now, ct), ct);
            Show(result);
        }

        /// <summary>Shows per-rule counts after the rules were used to pick records for a two-sheet reconciliation.</summary>
        public void ShowCounts(int[] perRuleA, int[] perRuleB, string nameA, string nameB)
        {
            for (int i = 0; i < Rules.Count && i < perRuleA.Length; i++)
                Rules[i].Counts = Rules[i].Active && !string.IsNullOrWhiteSpace(Rules[i].Pattern)
                    ? $"{nameA}: {perRuleA[i]:N0}" + (perRuleB != null ? $", {nameB}: {perRuleB[i]:N0}" : string.Empty) : null;
        }

        public void ClearResult() => Invalidate();

        private void Show(RuleRecoResult r)
        {
            _result = r;
            var spec = r.Spec;
            for (int i = 0; i < Rules.Count && i < r.RuleMatched.Length; i++)
                Rules[i].Counts = Rules[i].Active && !string.IsNullOrWhiteSpace(Rules[i].Pattern) ? $"{r.RuleMatched[i]:N0} matched, {r.RuleNew[i]:N0} new" : null;
            SummaryLines.Clear();
            SummaryLines.Add($"Checked: {r.Scanned:N0}");
            SummaryLines.Add($"Match the rules: {r.Matches.Count:N0}");
            SummaryLines.Add($"New: {r.NewCount:N0}");
            SummaryLines.Add($"Already in {spec.TargetSheet}: {r.Count(RuleRecoState.AlreadyInTarget):N0}");
            if (r.Count(RuleRecoState.RemovedBefore) > 0) SummaryLines.Add($"Removed earlier: {r.Count(RuleRecoState.RemovedBefore):N0}");
            if (r.Count(RuleRecoState.DuplicateInSource) > 0) SummaryLines.Add($"Repeated: {r.Count(RuleRecoState.DuplicateInSource):N0}");
            ResultText = r.NewCount == 0
                ? $"No new records: everything that matches is already in {spec.TargetSheet}."
                : $"{r.NewCount:N0} new record(s) will be added to {spec.TargetSheet}" + (r.Target.Exists ? " below the existing rows; nothing there is changed." : " (a new sheet).");
            NewLines.Clear();
            int item = RuleMatcher.Find(r.Source.Headers, spec.ItemColumn);
            int entry = RuleMatcher.Find(r.Source.Headers, spec.EntryByColumn);
            foreach (var m in r.NewRecords.Take(100))
                NewLines.Add(new RuleRecoLine
                {
                    Row = m.SheetRow.ToString(CultureInfo.CurrentCulture),
                    Item = Convert.ToString(r.Source.Rows[m.Row, item], CultureInfo.CurrentCulture),
                    EntryBy = entry >= 0 ? Convert.ToString(r.Source.Rows[m.Row, entry], CultureInfo.CurrentCulture) : spec.Rules[m.RuleIndex].EntryBy,
                    Rule = (m.RuleIndex + 1).ToString(CultureInfo.CurrentCulture)
                });
            Warnings.Clear();
            foreach (var w in r.Warnings) Warnings.Add(w);
            OnPropertyChanged(nameof(HasResult));
            OnPropertyChanged(nameof(CreateText));
            CommandManager.InvalidateRequerySuggested();
        }

        private async Task CreateAsync()
        {
            var r = _result;
            if (r == null) return;
            if (!_shell.Services.Dialogs.Confirm("Add records?",
                    $"{r.NewCount:N0} new record(s) will be added to the sheet \"{r.Spec.TargetSheet}\"" + (r.Target.Exists ? " below its existing rows. Existing rows, including ones you moved or edited by hand, are not changed." : ", which will be created.") +
                    $"\n\nThe source sheet {r.Source.Name} is only read."))
                return;
            await _shell.RunAsync("Adding records...", (ct, progress) =>
            {
                var res = _shell.Services.Host.WriteRuleReco(r);
                _shell.Services.Record("reconcile", (res.Success ? "Rule-based records: " : "Failed: rule-based records: ") + r.Spec.TargetSheet, res.Message, res.Success, _shell.Context);
                var kind = !res.Success ? BannerKind.Error : res.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, res.Message + (res.Warnings.Count > 0 ? " " + string.Join(" ", res.Warnings.Take(4)) : string.Empty));
                if (res.Success)
                {
                    _result = null;
                    OnPropertyChanged(nameof(HasResult));
                    OnPropertyChanged(nameof(CreateText));
                }
                return Task.CompletedTask;
            });
        }
    }
}
