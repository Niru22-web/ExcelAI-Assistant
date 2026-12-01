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
    /// <summary>One column of the GST mapping: what it is and the chosen column of each sheet.</summary>
    public sealed class GstFieldRow : ObservableObject
    {
        private string _a, _b;
        private readonly Action _changed;
        public GstFieldRow(string label, bool required, IReadOnlyList<string> optionsA, IReadOnlyList<string> optionsB, Action changed)
        {
            Label = label; Required = required; OptionsA = optionsA; OptionsB = optionsB; _changed = changed;
        }
        public string Label { get; }
        public bool Required { get; }
        public IReadOnlyList<string> OptionsA { get; }
        public IReadOnlyList<string> OptionsB { get; }
        public string A { get => _a; set { if (value != null && Set(ref _a, value)) _changed(); } }
        public string B { get => _b; set { if (value != null && Set(ref _b, value)) _changed(); } }
        internal void Init(string a, string b) { _a = a ?? GstMatchViewModel.None; _b = b ?? GstMatchViewModel.None; OnPropertyChanged(nameof(A)); OnPropertyChanged(nameof(B)); }
        internal string ValueA => _a == GstMatchViewModel.None ? null : _a;
        internal string ValueB => _b == GstMatchViewModel.None ? null : _b;
    }

    public sealed class GstInvoiceLine
    {
        public string Status { get; set; }
        public string Supplier { get; set; }
        public string Invoice { get; set; }
        public string Reason { get; set; }
        public string TaxDifference { get; set; }
    }

    public sealed class GstSupplierRow
    {
        public string Supplier { get; set; }
        public string Gstin { get; set; }
        public string Problems { get; set; }
        public string Difference { get; set; }
    }

    /// <summary>The "GST" matching method of the Reconcile page: purchase register (books) vs GSTR-2B.</summary>
    public sealed class GstMatchViewModel : ObservableObject
    {
        public const string None = "(none)";
        private const string KeyTol = "gst.tolerance", KeyLenient = "gst.lenient", KeyAmount = "gst.amount", KeyDates = "gst.dates";
        private readonly ShellViewModel _shell;
        private readonly List<string> _optionsA = new List<string> { None }, _optionsB = new List<string> { None };
        private string _tolerance, _resultText;
        private bool _lenient, _amount, _dates;
        private GstResult _result;

        public GstMatchViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _tolerance = s.Get(KeyTol, "1");
            _lenient = s.Get(KeyLenient, "1") != "0";
            _amount = s.Get(KeyAmount, "1") != "0";
            _dates = s.Get(KeyDates, "1") != "0";
            foreach (var (label, req) in new[] { ("Supplier GSTIN", true), ("Invoice no.", true), ("Invoice date", false), ("Taxable value", true), ("IGST", false), ("CGST", false), ("SGST / UTGST", false), ("Cess", false), ("Supplier name", false) })
                Fields.Add(new GstFieldRow(label, req, _optionsA, _optionsB, Raise));
        }

        public event Action Changed;
        public ObservableCollection<GstFieldRow> Fields { get; } = new ObservableCollection<GstFieldRow>();
        public ObservableCollection<string> SummaryLines { get; } = new ObservableCollection<string>();
        public ObservableCollection<GstInvoiceLine> Problems { get; } = new ObservableCollection<GstInvoiceLine>();
        public ObservableCollection<GstSupplierRow> Suppliers { get; } = new ObservableCollection<GstSupplierRow>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public string NameA { get; private set; } = "A";
        public string NameB { get; private set; } = "B";
        public bool HasTables { get; private set; }
        public string Tolerance { get => _tolerance; set { if (Set(ref _tolerance, value)) { _shell.Services.Settings.Set(KeyTol, value ?? string.Empty); Raise(); } } }
        public bool Lenient { get => _lenient; set { if (Set(ref _lenient, value)) { _shell.Services.Settings.Set(KeyLenient, value ? "1" : "0"); Raise(); } } }
        public bool MatchOnAmount { get => _amount; set { if (Set(ref _amount, value)) { _shell.Services.Settings.Set(KeyAmount, value ? "1" : "0"); Raise(); } } }
        public bool CompareDates { get => _dates; set { if (Set(ref _dates, value)) { _shell.Services.Settings.Set(KeyDates, value ? "1" : "0"); Raise(); } } }
        public bool IsReady => HasTables && Fields.Where(f => f.Required).All(f => f.ValueA != null && f.ValueB != null);
        public bool HasResult => _result != null;
        public GstResult Result => _result;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public bool HasSuppliers => Suppliers.Count > 0;

        public string SetupText
        {
            get
            {
                if (!HasTables) return null;
                var missing = Fields.Where(f => f.Required && (f.ValueA == null || f.ValueB == null)).Select(f => f.Label).ToList();
                if (missing.Count > 0) return "Choose the column of both sheets for: " + string.Join(", ", missing) + ".";
                var heads = Fields.Skip(4).Take(4).Where(f => f.ValueA != null && f.ValueB != null).Select(f => f.Label).ToList();
                return "Pair invoices on GSTIN + invoice no." + (_lenient ? " (also ignoring prefix, year and symbols)" : string.Empty) + (_amount ? ", then GSTIN + date + taxable value" : string.Empty)
                       + $"; compare taxable value{(heads.Count > 0 ? ", " + string.Join(", ", heads) : string.Empty)}{(_dates ? " and invoice date" : string.Empty)}.";
            }
        }

        private void Raise()
        {
            Clear();
            OnPropertyChanged(nameof(IsReady));
            OnPropertyChanged(nameof(SetupText));
            Changed?.Invoke();
            CommandManager.InvalidateRequerySuggested();
        }

        /// <summary>The two sheets (GSTR-2B headers already merged); suggests each column from the headers.</summary>
        public void SetTables(SourceTable a, SourceTable b)
        {
            Clear();
            HasTables = a != null && b != null;
            OnPropertyChanged(nameof(HasTables));
            if (!HasTables) { Raise(); return; }
            NameA = a.Name; NameB = b.Name;
            OnPropertyChanged(nameof(NameA)); OnPropertyChanged(nameof(NameB));
            Fill(_optionsA, a);
            Fill(_optionsB, b);
            var sa = GstReconciler.Suggest(a);
            var sb = GstReconciler.Suggest(b);
            string[] va = { sa.Gstin, sa.InvoiceNo, sa.InvoiceDate, sa.Taxable, sa.Igst, sa.Cgst, sa.Sgst, sa.Cess, sa.Supplier };
            string[] vb = { sb.Gstin, sb.InvoiceNo, sb.InvoiceDate, sb.Taxable, sb.Igst, sb.Cgst, sb.Sgst, sb.Cess, sb.Supplier };
            // The option lists are shared by every row; re-create the rows so the combo boxes see the new lists.
            var rows = Fields.ToList();
            Fields.Clear();
            for (int i = 0; i < rows.Count; i++)
            {
                var row = new GstFieldRow(rows[i].Label, rows[i].Required, _optionsA.ToList(), _optionsB.ToList(), Raise);
                row.Init(va[i], vb[i]);
                Fields.Add(row);
            }
            Raise();
        }

        private static void Fill(List<string> list, SourceTable t)
        {
            list.Clear();
            list.Add(None);
            list.AddRange(t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase));
        }

        public GstSpec BuildSpec(string nameA, string nameB)
        {
            if (!double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.CurrentCulture, out double tol) && !double.TryParse(_tolerance, NumberStyles.Float, CultureInfo.InvariantCulture, out tol) || tol < 0)
            {
                _shell.ShowBanner(BannerKind.Warning, "Enter the tolerance as a number of rupees, e.g. 1.");
                return null;
            }
            GstSide Side(Func<GstFieldRow, string> v) => new GstSide
            {
                Gstin = v(Fields[0]), InvoiceNo = v(Fields[1]), InvoiceDate = v(Fields[2]), Taxable = v(Fields[3]),
                Igst = v(Fields[4]), Cgst = v(Fields[5]), Sgst = v(Fields[6]), Cess = v(Fields[7]), Supplier = v(Fields[8])
            };
            return new GstSpec { NameA = nameA, NameB = nameB, A = Side(f => f.ValueA), B = Side(f => f.ValueB), Tolerance = tol, LenientInvoiceNo = _lenient, MatchOnAmount = _amount, CompareDates = _dates };
        }

        public void Clear()
        {
            if (_result == null && SummaryLines.Count == 0) return;
            _result = null;
            SummaryLines.Clear();
            Problems.Clear();
            Suppliers.Clear();
            Warnings.Clear();
            ResultText = null;
            OnPropertyChanged(nameof(HasResult));
            OnPropertyChanged(nameof(HasSuppliers));
        }

        public void Show(GstResult r, IEnumerable<string> notes)
        {
            Clear();
            _result = r;
            var spec = r.Spec;
            string M(double v) => v.ToString("N2", CultureInfo.CurrentCulture);
            int Count(GstStatus s) => r.Records.Count(x => x.Status == s);
            double Tax(GstStatus s, bool a) => r.Records.Where(x => x.Status == s).Sum(x => a ? x.A?.Tax ?? 0 : x.B?.Tax ?? 0);
            SummaryLines.Add($"Matched: {Count(GstStatus.Matched):N0}");
            SummaryLines.Add($"Mismatched: {Count(GstStatus.Mismatched):N0} (tax diff {M(r.Records.Where(x => x.Status == GstStatus.Mismatched).Sum(x => x.TaxDifference))})");
            SummaryLines.Add($"Only in {spec.NameA}: {Count(GstStatus.OnlyInA):N0} (tax {M(Tax(GstStatus.OnlyInA, true))})");
            SummaryLines.Add($"Only in {spec.NameB}: {Count(GstStatus.OnlyInB):N0} (tax {M(Tax(GstStatus.OnlyInB, false))})");
            foreach (var x in GstRecoWriterOrder(r).Where(x => x.Status != GstStatus.Matched).Take(100))
                Problems.Add(new GstInvoiceLine
                {
                    Status = x.Status == GstStatus.Mismatched ? "Mismatched" : x.Status == GstStatus.OnlyInA ? $"Only in {spec.NameA}" : $"Only in {spec.NameB}",
                    Supplier = string.IsNullOrWhiteSpace(x.Supplier) ? x.Gstin : x.Supplier,
                    Invoice = x.A?.InvoiceNo ?? x.B?.InvoiceNo,
                    Reason = string.Join(", ", x.Reasons),
                    TaxDifference = M(x.TaxDifference)
                });
            foreach (var s in r.Suppliers.Where(s => s.Mismatched + s.OnlyInA + s.OnlyInB > 0).Take(15))
                Suppliers.Add(new GstSupplierRow
                {
                    Supplier = string.IsNullOrWhiteSpace(s.Supplier) ? s.Gstin : s.Supplier, Gstin = s.Gstin,
                    Problems = $"{s.Mismatched} / {s.OnlyInA} / {s.OnlyInB}", Difference = M(s.Difference)
                });
            foreach (var n in notes ?? Enumerable.Empty<string>()) if (!string.IsNullOrWhiteSpace(n)) Warnings.Add(n);
            foreach (var w in r.Warnings) Warnings.Add(w);
            int problems = r.Records.Count(x => x.Status != GstStatus.Matched);
            if (problems > 100) Warnings.Add($"The pane lists the first 100 of {problems:N0} invoices to check; the sheet lists all.");
            ResultText = problems == 0
                ? $"All {r.Records.Count:N0} invoice(s) match."
                : $"{problems:N0} of {r.Records.Count:N0} invoice(s) need attention.";
            OnPropertyChanged(nameof(HasResult));
            OnPropertyChanged(nameof(HasSuppliers));
            CommandManager.InvalidateRequerySuggested();
        }

        private static IEnumerable<GstRecord> GstRecoWriterOrder(GstResult r)
        {
            int Order(GstStatus s) => s == GstStatus.Mismatched ? 0 : s == GstStatus.OnlyInA ? 1 : s == GstStatus.OnlyInB ? 2 : 3;
            return r.Records.OrderBy(x => Order(x.Status)).ThenByDescending(x => Math.Abs(x.TaxDifference));
        }
    }
}
