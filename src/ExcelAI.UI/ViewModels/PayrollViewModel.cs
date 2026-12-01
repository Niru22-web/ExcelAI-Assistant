using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class PickColumn : ObservableObject
    {
        private bool _selected;
        private readonly Action _changed;
        public PickColumn(string name, bool selected, Action changed) { Name = name; _selected = selected; _changed = changed; }
        public string Name { get; }
        public bool IsSelected { get => _selected; set { if (Set(ref _selected, value)) _changed(); } }
    }

    public sealed class PayrollRow
    {
        public string Employee { get; set; }
        public string Gross { get; set; }
        public string Deductions { get; set; }
        public string Net { get; set; }
        public string Note { get; set; }
    }

    /// <summary>Monthly payroll: salary sheet -> earnings for paid days, PF, ESIC, PT, TDS, net pay and employer cost.</summary>
    public sealed class PayrollViewModel : ObservableObject
    {
        public const string None = "(none)";
        private readonly ShellViewModel _shell;
        private string _sheet, _employee, _id = None, _basic = None, _da = None, _paid = None, _lop = None, _tdsCol = None, _month, _pt, _ptText, _loadedText, _resultText, _totalsText;
        private bool _pf = true, _pfCap = true, _esic = true;
        private TdsMode _tds = TdsMode.None;
        private SourceTable _table;
        private PayrollResult _result;
        private int _loadVersion;

        public PayrollViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _pt = s.Get("payroll.ptState", "Maharashtra");
            _ptText = s.Get("payroll.ptSlabs", PayrollCalculator.PtPresets.First(p => p.State == _pt).Slabs);
            var prev = DateTime.Today.AddMonths(-1);
            _month = new DateTime(prev.Year, prev.Month, 1).ToString("MMM-yyyy", CultureInfo.InvariantCulture);
            for (int i = -12; i <= 2; i++) Months.Add(new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1).AddMonths(i).ToString("MMM-yyyy", CultureInfo.InvariantCulture));
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && CanRun);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _result != null);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Optional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<PickColumn> Earnings { get; } = new ObservableCollection<PickColumn>();
        public ObservableCollection<PickColumn> Deductions { get; } = new ObservableCollection<PickColumn>();
        public ObservableCollection<string> Months { get; } = new ObservableCollection<string>();
        public IReadOnlyList<string> PtStates { get; } = PayrollCalculator.PtPresets.Select(p => p.State).ToList();
        public ObservableCollection<PayrollRow> Rows { get; } = new ObservableCollection<PayrollRow>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand CreateCommand { get; }

        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public bool HasTable => _table != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public string Month { get => _month; set => Field(ref _month, value); }
        public string EmployeeColumn { get => _employee; set => Field(ref _employee, value); }
        public string IdColumn { get => _id; set => Field(ref _id, value); }
        public string BasicColumn { get => _basic; set => Field(ref _basic, value); }
        public string DaColumn { get => _da; set => Field(ref _da, value); }
        public string PaidDaysColumn { get => _paid; set => Field(ref _paid, value); }
        public string LopColumn { get => _lop; set => Field(ref _lop, value); }
        public bool Pf { get => _pf; set { if (Set(ref _pf, value)) Changed(); } }
        public bool PfCap { get => _pfCap; set { if (Set(ref _pfCap, value)) Changed(); } }
        public bool Esic { get => _esic; set { if (Set(ref _esic, value)) Changed(); } }
        public string PtState
        {
            get => _pt;
            set
            {
                if (value == null || !Set(ref _pt, value)) return;
                _shell.Services.Settings.Set("payroll.ptState", value);
                PtSlabs = PayrollCalculator.PtPresets.First(p => p.State == value).Slabs;
            }
        }
        public string PtSlabs { get => _ptText; set { if (Set(ref _ptText, value)) { _shell.Services.Settings.Set("payroll.ptSlabs", value ?? string.Empty); Changed(); } } }
        public bool TdsNone { get => _tds == TdsMode.None; set { if (value) SetTds(TdsMode.None); } }
        public bool TdsColumnMode { get => _tds == TdsMode.FromColumn; set { if (value) SetTds(TdsMode.FromColumn); } }
        public bool TdsEstimate { get => _tds == TdsMode.EstimateNewRegime; set { if (value) SetTds(TdsMode.EstimateNewRegime); } }
        public string TdsColumn { get => _tdsCol; set => Field(ref _tdsCol, value); }
        public bool CanRun => _table != null && !string.IsNullOrEmpty(_employee) && Earnings.Any(e => e.IsSelected);
        public bool HasResult => _result != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string TotalsText { get => _totalsText; private set => Set(ref _totalsText, value); }

        private void SetTds(TdsMode mode)
        {
            if (_tds == mode) return;
            _tds = mode;
            OnPropertyChanged(nameof(TdsNone)); OnPropertyChanged(nameof(TdsColumnMode)); OnPropertyChanged(nameof(TdsEstimate));
            Changed();
        }

        private void Field(ref string field, string value) { if (value != null && Set(ref field, value)) Changed(); }

        private void Changed()
        {
            if (_result != null || Rows.Count > 0)
            {
                _result = null; Rows.Clear(); Warnings.Clear(); ResultText = TotalsText = null;
                OnPropertyChanged(nameof(HasResult));
            }
            OnPropertyChanged(nameof(CanRun));
            CommandManager.InvalidateRequerySuggested();
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase) && !n.StartsWith("Payroll ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            Sync(Sheets, names);
            if (_sheet == null || !names.Contains(_sheet))
            {
                var active = _shell.Context?.SheetName;
                _sheet = names.FirstOrDefault(n => System.Text.RegularExpressions.Regex.IsMatch(n, "salary|payroll|employee|staff|wage", System.Text.RegularExpressions.RegexOptions.IgnoreCase))
                         ?? (names.Contains(active) ? active : names.FirstOrDefault());
                OnPropertyChanged(nameof(Sheet));
                if (_sheet != null) _ = LoadAsync();
            }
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

        private async Task LoadAsync()
        {
            int version = ++_loadVersion;
            var sheet = _sheet;
            _table = null;
            Changed();
            await _shell.RunAsync($"Reading {sheet}...", (ct, progress) =>
            {
                var t = _shell.Services.Host.ReadSheetTable(sheet);
                if (version != _loadVersion) return Task.CompletedTask;
                _table = t;
                var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                Sync(Columns, headers);
                Sync(Optional, new[] { None }.Concat(headers).ToList());
                var s = PayrollCalculator.Suggest(t);
                _employee = s.EmployeeColumn ?? headers.FirstOrDefault();
                _id = s.IdColumn ?? None; _basic = s.BasicColumn ?? None; _da = s.DaColumn ?? None;
                _paid = s.PaidDaysColumn ?? None; _lop = s.LopDaysColumn ?? None; _tdsCol = s.TdsColumn ?? None;
                _tds = s.Tds; _pf = s.Pf;
                Earnings.Clear(); Deductions.Clear();
                foreach (var h in headers) Earnings.Add(new PickColumn(h, s.EarningColumns.Contains(h), Changed));
                foreach (var h in headers) Deductions.Add(new PickColumn(h, s.DeductionColumns.Contains(h), Changed));
                foreach (var p in new[] { nameof(EmployeeColumn), nameof(IdColumn), nameof(BasicColumn), nameof(DaColumn), nameof(PaidDaysColumn), nameof(LopColumn), nameof(TdsColumn),
                                          nameof(TdsNone), nameof(TdsColumnMode), nameof(TdsEstimate), nameof(Pf) })
                    OnPropertyChanged(p);
                LoadedText = $"{sheet}: {t.RowCount:N0} row(s). Earnings and deductions are suggested from the headers; tick the right ones.";
                return Task.CompletedTask;
            });
            if (_table == null) LoadedText = null;
            OnPropertyChanged(nameof(HasTable));
            Changed();
        }

        private PayrollSpec BuildSpec()
        {
            string O(string v) => v == None ? null : v;
            return new PayrollSpec
            {
                Month = DateTime.ParseExact(_month, "MMM-yyyy", CultureInfo.InvariantCulture),
                EmployeeColumn = _employee, IdColumn = O(_id), BasicColumn = O(_basic), DaColumn = O(_da), PaidDaysColumn = O(_paid), LopDaysColumn = O(_lop),
                EarningColumns = Earnings.Where(e => e.IsSelected).Select(e => e.Name).ToList(),
                DeductionColumns = Deductions.Where(e => e.IsSelected).Select(e => e.Name).ToList(),
                Pf = _pf, PfCap = _pfCap, Esic = _esic, PtSlabs = _pt == "None" ? null : _ptText, Tds = _tds, TdsColumn = O(_tdsCol)
            };
        }

        private async Task PreviewAsync()
        {
            await _shell.RunAsync("Calculating the payroll...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                PayrollResult r;
                try { r = PayrollCalculator.Calculate(_table, BuildSpec()); }
                catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
                Show(r);
            });
        }

        private async Task CreateAsync()
        {
            var r = _result;
            if (r == null) return;
            await _shell.RunAsync("Writing the payroll register...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WritePayroll(r);
                _shell.Services.Record("report", $"Payroll {r.Spec.Month:MMM-yyyy}", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(2)) : string.Empty));
                return Task.CompletedTask;
            });
        }

        private void Show(PayrollResult r)
        {
            Changed();
            _result = r;
            string M(double v) => v.ToString("N0", CultureInfo.CurrentCulture);
            foreach (var l in r.Lines.Take(100))
                Rows.Add(new PayrollRow { Employee = l.Employee, Gross = M(l.Gross), Deductions = M(l.TotalDeductions), Net = M(l.NetPay), Note = string.Join("; ", l.Notes) });
            foreach (var w in r.Warnings) Warnings.Add(w);
            ResultText = $"{r.Spec.Month:MMM-yyyy}: {r.Lines.Count:N0} employee(s).";
            TotalsText = $"Gross {M(r.Lines.Sum(l => l.Gross))}  |  PF {M(r.Lines.Sum(l => l.PfEmployee))} + {M(r.Lines.Sum(l => l.EmployerEpf + l.EmployerEps))}  |  ESIC {M(r.Lines.Sum(l => l.EsicEmployee))} + {M(r.Lines.Sum(l => l.EmployerEsic))}  |  PT {M(r.Lines.Sum(l => l.ProfessionalTax))}"
                         + (r.Spec.Tds != TdsMode.None ? $"  |  TDS {M(r.Lines.Sum(l => l.Tds))}" : string.Empty) + $"  |  Net pay {M(r.Lines.Sum(l => l.NetPay))}  |  Cost {M(r.Lines.Sum(l => l.CostToCompany))}";
            OnPropertyChanged(nameof(HasResult));
            CommandManager.InvalidateRequerySuggested();
        }
    }
}
