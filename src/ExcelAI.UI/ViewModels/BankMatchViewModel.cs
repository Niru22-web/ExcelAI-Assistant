using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Windows.Input;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class BankEntryLine
    {
        public string Sheet { get; set; }
        public string Row { get; set; }
        public string Date { get; set; }
        public string Amount { get; set; }
        public string Text { get; set; }
    }

    /// <summary>
    /// The "amount and date" matching method of the Reconcile page (bank statement vs ledger, no common key):
    /// the columns of each sheet, sign convention, date window, tolerance and split payments, plus the result.
    /// </summary>
    public sealed class BankMatchViewModel : ObservableObject
    {
        public const string None = "(none)";
        public static IReadOnlyList<string> GroupOptions { get; } = new[] { "Off (one to one)", "Up to 2 entries", "Up to 3 entries", "Up to 4 entries" };
        private const string KeyWindow = "bank.window", KeyGroup = "bank.group", KeyRefs = "bank.refs", KeyTol = "bank.tolerance";
        private readonly ShellViewModel _shell;
        private string _dateA, _amountA = None, _debitA = None, _creditA = None, _refA = None, _textA = None;
        private string _dateB, _amountB = None, _debitB = None, _creditB = None, _refB = None, _textB = None;
        private string _sign, _window, _tolerance, _group, _signNote, _resultText;
        private bool _useRefs;
        private BankMatchResult _result;

        public BankMatchViewModel(ShellViewModel shell, IReadOnlyList<string> signModes)
        {
            _shell = shell;
            SignModes = signModes;
            _sign = signModes[0];
            var s = shell.Services.Settings;
            _window = s.Get(KeyWindow, "3");
            _tolerance = s.Get(KeyTol, "0.01");
            _group = GroupOptions[Math.Max(0, Math.Min(3, (int.TryParse(s.Get(KeyGroup, "3"), out int g) ? g : 3) - 1))];
            _useRefs = s.Get(KeyRefs, "1") != "0";
        }

        public event Action Changed;
        public IReadOnlyList<string> SignModes { get; }
        public IReadOnlyList<string> GroupChoices => GroupOptions;
        public ObservableCollection<string> ColumnsA { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> ColumnsB { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> OptionalA { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> OptionalB { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> SummaryLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> StatementLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<BankEntryLine> Unmatched { get; } = new ObservableCollection<BankEntryLine>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();

        public string NameA { get; private set; } = "A";
        public string NameB { get; private set; } = "B";
        public string DateA { get => _dateA; set => Field(ref _dateA, value); }
        public string AmountA { get => _amountA; set => Field(ref _amountA, value); }
        public string DebitA { get => _debitA; set => Field(ref _debitA, value); }
        public string CreditA { get => _creditA; set => Field(ref _creditA, value); }
        public string RefA { get => _refA; set => Field(ref _refA, value); }
        public string TextA { get => _textA; set => Field(ref _textA, value); }
        public string DateB { get => _dateB; set => Field(ref _dateB, value); }
        public string AmountB { get => _amountB; set => Field(ref _amountB, value); }
        public string DebitB { get => _debitB; set => Field(ref _debitB, value); }
        public string CreditB { get => _creditB; set => Field(ref _creditB, value); }
        public string RefB { get => _refB; set => Field(ref _refB, value); }
        public string TextB { get => _textB; set => Field(ref _textB, value); }
        public string Sign { get => _sign; set { if (value != null && Set(ref _sign, value)) { SignNote = null; Raise(); } } }
        public string SignNote { get => _signNote; private set => Set(ref _signNote, value); }
        public string DateWindow { get => _window; set { if (Set(ref _window, value)) { _shell.Services.Settings.Set(KeyWindow, value ?? string.Empty); Raise(); } } }
        public string Tolerance { get => _tolerance; set { if (Set(ref _tolerance, value)) { _shell.Services.Settings.Set(KeyTol, value ?? string.Empty); Raise(); } } }
        public string Group
        {
            get => _group;
            set { if (value != null && Set(ref _group, value)) { _shell.Services.Settings.Set(KeyGroup, (GroupOptions.ToList().IndexOf(value) + 1).ToString(CultureInfo.InvariantCulture)); Raise(); } }
        }
        public bool UseRefs { get => _useRefs; set { if (Set(ref _useRefs, value)) { _shell.Services.Settings.Set(KeyRefs, value ? "1" : "0"); Raise(); } } }

        public bool HasTables { get; private set; }
        public bool IsReady => HasTables && !string.IsNullOrEmpty(_dateA) && !string.IsNullOrEmpty(_dateB) && HasAmount(_amountA, _debitA, _creditA) && HasAmount(_amountB, _debitB, _creditB);
        public bool HasResult => _result != null;
        public BankMatchResult Result => _result;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }

        public string SetupText
        {
            get
            {
                if (!HasTables) return null;
                if (!IsReady) return "Choose the date column and the amount (or debit / credit) column of both sheets.";
                string refs = _useRefs && (_refA != None || _refB != None || _textA != None || _textB != None) ? "references first, then " : string.Empty;
                string split = GroupIndex > 1 ? $"; one entry may also match up to {GroupIndex} entries with the same total" : string.Empty;
                return $"Match {refs}equal amounts on the same date, then within {Window} day(s){split}.";
            }
        }

        private static bool HasAmount(string amount, string debit, string credit) => amount != None && !string.IsNullOrEmpty(amount) || debit != None && !string.IsNullOrEmpty(debit) || credit != None && !string.IsNullOrEmpty(credit);
        private int GroupIndex => Math.Max(1, GroupOptions.ToList().IndexOf(_group) + 1);
        private int Window => int.TryParse((_window ?? string.Empty).Trim(), out int w) && w >= 0 && w <= 365 ? w : 3;

        private void Field(ref string field, string value)
        {
            if (value != null && Set(ref field, value)) Raise();
        }

        private void Raise()
        {
            Clear();
            OnPropertyChanged(nameof(IsReady));
            OnPropertyChanged(nameof(SetupText));
            Changed?.Invoke();
            CommandManager.InvalidateRequerySuggested();
        }

        /// <summary>New sheets were read: fill the column lists and suggest the columns and the sign convention.</summary>
        public void SetTables(SourceTable a, SourceTable b)
        {
            Clear();
            HasTables = a != null && b != null;
            OnPropertyChanged(nameof(HasTables));
            if (!HasTables) { Raise(); return; }
            NameA = a.Name; NameB = b.Name;
            OnPropertyChanged(nameof(NameA)); OnPropertyChanged(nameof(NameB));
            Fill(ColumnsA, OptionalA, a);
            Fill(ColumnsB, OptionalB, b);
            var sa = BankMatcher.Suggest(a);
            var sb = BankMatcher.Suggest(b);
            _dateA = sa.DateColumn ?? ColumnsA.FirstOrDefault(); _amountA = sa.AmountColumn ?? None; _debitA = sa.DebitColumn ?? None; _creditA = sa.CreditColumn ?? None; _refA = sa.RefColumn ?? None; _textA = sa.TextColumn ?? None;
            _dateB = sb.DateColumn ?? ColumnsB.FirstOrDefault(); _amountB = sb.AmountColumn ?? None; _debitB = sb.DebitColumn ?? None; _creditB = sb.CreditColumn ?? None; _refB = sb.RefColumn ?? None; _textB = sb.TextColumn ?? None;
            foreach (var p in new[] { nameof(DateA), nameof(AmountA), nameof(DebitA), nameof(CreditA), nameof(RefA), nameof(TextA), nameof(DateB), nameof(AmountB), nameof(DebitB), nameof(CreditB), nameof(RefB), nameof(TextB) })
                OnPropertyChanged(p);
            // Sign convention from the amounts themselves (a ledger usually shows bank receipts with the other sign).
            try
            {
                var probe = BankMatcher.Match(a, b, new BankMatchSpec { NameA = a.Name, NameB = b.Name, A = Side(true), B = Side(false), MaxGroup = 1, UseReferences = false });
                var mode = BankMatcher.SuggestSigns(probe.A.Select(x => x.Amount), probe.B.Select(x => x.Amount));
                _sign = SignModes[mode == ReconSignMode.Opposite ? 1 : mode == ReconSignMode.IgnoreSign ? 2 : 0];
                OnPropertyChanged(nameof(Sign));
                SignNote = $"Suggested from the amounts: {_sign}.";
            }
            catch (UserFacingException) { SignNote = null; }
            Raise();
        }

        private static void Fill(ObservableCollection<string> required, ObservableCollection<string> optional, SourceTable t)
        {
            var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            Sync(required, headers);
            var opt = new List<string> { None };
            opt.AddRange(headers);
            Sync(optional, opt);
        }

        private static void Sync(ObservableCollection<string> list, List<string> wanted)
        {
            for (int i = list.Count - 1; i >= 0; i--) if (!wanted.Contains(list[i])) list.RemoveAt(i);
            for (int i = 0; i < wanted.Count; i++)
            {
                if (i < list.Count && list[i] == wanted[i]) continue;
                if (list.Contains(wanted[i])) list.Remove(wanted[i]);
                list.Insert(i, wanted[i]);
            }
        }

        private static string Opt(string v) => v == None || string.IsNullOrWhiteSpace(v) ? null : v;

        private BankSide Side(bool a)
        {
            var side = a
                ? new BankSide { DateColumn = _dateA, AmountColumn = Opt(_amountA), DebitColumn = Opt(_debitA), CreditColumn = Opt(_creditA), RefColumn = Opt(_refA), TextColumn = Opt(_textA) }
                : new BankSide { DateColumn = _dateB, AmountColumn = Opt(_amountB), DebitColumn = Opt(_debitB), CreditColumn = Opt(_creditB), RefColumn = Opt(_refB), TextColumn = Opt(_textB) };
            return side;
        }

        /// <summary>The settings; shows a banner and returns null when one is not valid.</summary>
        public BankMatchSpec BuildSpec(string nameA, string nameB)
        {
            if (!double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.CurrentCulture, out double tol) && !double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.InvariantCulture, out tol) || tol < 0)
            {
                _shell.ShowBanner(BannerKind.Warning, "Enter the amount tolerance as a number, e.g. 0.01 or 1.");
                return null;
            }
            if (!int.TryParse((_window ?? string.Empty).Trim(), out int w) || w < 0 || w > 365)
            {
                _shell.ShowBanner(BannerKind.Warning, "Enter the date window as whole days (0 to 365).");
                return null;
            }
            int s = SignModes.ToList().IndexOf(_sign);
            return new BankMatchSpec
            {
                NameA = nameA, NameB = nameB, A = Side(true), B = Side(false), Tolerance = tol, DateWindow = w, MaxGroup = GroupIndex, UseReferences = _useRefs,
                Signs = s == 1 ? ReconSignMode.Opposite : s == 2 ? ReconSignMode.IgnoreSign : ReconSignMode.Same
            };
        }

        public void Clear()
        {
            if (_result == null && SummaryLines.Count == 0) return;
            _result = null;
            SummaryLines.Clear();
            StatementLines.Clear();
            Unmatched.Clear();
            Warnings.Clear();
            ResultText = null;
            OnPropertyChanged(nameof(HasResult));
        }

        public void Show(BankMatchResult r, IEnumerable<string> notes)
        {
            Clear();
            _result = r;
            var spec = r.Spec;
            string M(double v) => v.ToString("N2", CultureInfo.CurrentCulture);
            int Count(BankMatchRule rule) => r.A.Where(e => e.Rule == rule).Select(e => e.MatchId).Distinct().Count();
            SummaryLines.Add($"By reference: {Count(BankMatchRule.Reference):N0}");
            SummaryLines.Add($"Same date: {Count(BankMatchRule.SameDate):N0}");
            SummaryLines.Add($"Within {spec.DateWindow} day(s): {Count(BankMatchRule.NearDate):N0}");
            if (spec.MaxGroup > 1) SummaryLines.Add($"Split payments: {Count(BankMatchRule.Split):N0}");
            if (Count(BankMatchRule.AmountDiffers) > 0) SummaryLines.Add($"Same ref, amount differs: {Count(BankMatchRule.AmountDiffers):N0}");
            var ua = r.A.Where(e => !e.Matched).ToList();
            var ub = r.B.Where(e => !e.Matched).ToList();
            SummaryLines.Add($"Only in {spec.NameA}: {ua.Count:N0} ({M(ua.Sum(e => e.Amount))})");
            SummaryLines.Add($"Only in {spec.NameB}: {ub.Count:N0} ({M(ub.Sum(e => e.Amount))})");

            double totalA = r.A.Sum(e => e.Key), totalB = r.B.Sum(e => e.Key);
            double differs = r.A.Where(e => e.Rule == BankMatchRule.AmountDiffers).Sum(e => e.Key) - r.B.Where(e => e.Rule == BankMatchRule.AmountDiffers).Sum(e => e.Key);
            string turned = spec.Signs == ReconSignMode.Opposite ? " (sign turned)" : string.Empty;
            StatementLines.Add($"Total of {spec.NameA}: {M(totalA)}   Total of {spec.NameB}{turned}: {M(totalB)}   Difference: {M(totalA - totalB)}");
            StatementLines.Add($"Explained by: only in {spec.NameA} {M(ua.Sum(e => e.Key))}, less only in {spec.NameB} {M(ub.Sum(e => e.Key))}" + (Math.Abs(differs) > 0.000001 ? $", amount differences {M(differs)}" : string.Empty) + ".");

            foreach (var e in ua.Concat(ub).OrderBy(e => e.IsA ? 0 : 1).ThenBy(e => e.Date ?? double.MaxValue).Take(100))
                Unmatched.Add(new BankEntryLine
                {
                    Sheet = e.IsA ? spec.NameA : spec.NameB, Row = e.SheetRow.ToString(CultureInfo.CurrentCulture),
                    Date = e.Date.HasValue ? DateTime.FromOADate(e.Date.Value).ToString("dd-MMM-yy", CultureInfo.InvariantCulture) : "-",
                    Amount = M(e.Amount), Text = e.Text ?? Convert.ToString(e.RefDisplay, CultureInfo.CurrentCulture)
                });
            foreach (var n in notes ?? Enumerable.Empty<string>()) if (!string.IsNullOrWhiteSpace(n)) Warnings.Add(n);
            foreach (var w in r.Warnings) Warnings.Add(w);
            if (ua.Count + ub.Count > 100) Warnings.Add($"The pane lists the first 100 of {ua.Count + ub.Count:N0} unmatched entries; the sheet lists all.");
            ResultText = ua.Count + ub.Count == 0
                ? $"Fully reconciled: {r.Matches:N0} match(es), nothing left over."
                : $"{r.Matches:N0} match(es); {ua.Count + ub.Count:N0} entr(ies) unmatched.";
            OnPropertyChanged(nameof(HasResult));
            CommandManager.InvalidateRequerySuggested();
        }
    }
}
