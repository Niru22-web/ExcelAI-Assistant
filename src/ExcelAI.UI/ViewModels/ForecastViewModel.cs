using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelAI.Analysis;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class ForecastRow
    {
        public string Period { get; set; }
        public string Actual { get; set; }
        public string Forecast { get; set; }
        public string Low { get; set; }
        public string High { get; set; }
        public bool IsFuture { get; set; }
    }

    public sealed class ForecastMethodRow
    {
        public string Method { get; set; }
        public string Accuracy { get; set; }
        public string Result { get; set; }
        public bool Chosen { get; set; }
    }

    /// <summary>
    /// Forecasting: a date column and a value column (optionally per group) are added up per period and forecast
    /// ahead with the most accurate of several methods, with a low-high range. Offline; the sheet is only read.
    /// </summary>
    public sealed class ForecastViewModel : ObservableObject
    {
        public const string None = "(none)";
        private const double ChartWidth = 320, ChartHeight = 120;
        private readonly ShellViewModel _shell;
        private string _sheet, _date, _value, _group = None, _horizon = "6", _period = "Auto", _model, _loadedText, _resultText, _series;
        private bool _sum = true, _skipPartial = true;
        private SourceTable _table;
        private ForecastResult _result;
        private int _loadVersion;
        private (string date, string value, string group)? _pending;

        public ForecastViewModel(ShellViewModel shell)
        {
            _shell = shell;
            _model = Forecaster.Name(ForecastModel.Auto);
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && IsReady);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _result != null);
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> OptionalColumns { get; } = new ObservableCollection<string> { None };
        public List<string> Periods { get; } = new List<string> { "Auto", "Day", "Week", "Month", "Quarter", "Year" };
        public List<string> Models { get; } = Enum.GetValues(typeof(ForecastModel)).Cast<ForecastModel>().Select(m => Forecaster.Name(m)).ToList();
        public ObservableCollection<ForecastRow> Rows { get; } = new ObservableCollection<ForecastRow>();
        public ObservableCollection<ForecastMethodRow> Methods { get; } = new ObservableCollection<ForecastMethodRow>();
        public ObservableCollection<string> SeriesNames { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand CreateCommand { get; }

        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public string DateColumn { get => _date; set => Field(ref _date, value); }
        public string ValueColumn { get => _value; set => Field(ref _value, value); }
        public string GroupColumn { get => _group; set => Field(ref _group, value); }
        public string Horizon { get => _horizon; set => Field(ref _horizon, value); }
        public string Period { get => _period; set => Field(ref _period, value); }
        public string Model { get => _model; set => Field(ref _model, value); }
        public bool IsSum { get => _sum; set { if (value && !_sum) { _sum = true; OnPropertyChanged(nameof(IsAverage)); OnPropertyChanged(); Changed(); } } }
        public bool IsAverage { get => !_sum; set { if (value && _sum) { _sum = false; OnPropertyChanged(nameof(IsSum)); OnPropertyChanged(); Changed(); } } }
        public bool SkipPartial { get => _skipPartial; set { if (Set(ref _skipPartial, value)) Changed(); } }
        public bool HasTable => _table != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public bool IsReady => HasTable && !string.IsNullOrEmpty(_date) && !string.IsNullOrEmpty(_value) && _date != _value;
        public bool HasResult => _result != null;
        public ForecastResult Result => _result;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public bool HasGroups => SeriesNames.Count > 1;
        public string Series { get => _series; set { if (value != null && Set(ref _series, value)) ShowSeries(); } }

        // Chart (history line, forecast line and the low-high band), in a ChartWidth x ChartHeight box.
        private PointCollection _historyPoints, _forecastPoints, _bandPoints;
        private string _chartMax, _chartMin, _chartFirst, _chartLast;
        public PointCollection HistoryPoints { get => _historyPoints; private set => Set(ref _historyPoints, value); }
        public PointCollection ForecastPoints { get => _forecastPoints; private set => Set(ref _forecastPoints, value); }
        public PointCollection BandPoints { get => _bandPoints; private set => Set(ref _bandPoints, value); }
        public string ChartMax { get => _chartMax; private set => Set(ref _chartMax, value); }
        public string ChartMin { get => _chartMin; private set => Set(ref _chartMin, value); }
        public string ChartFirst { get => _chartFirst; private set => Set(ref _chartFirst, value); }
        public string ChartLast { get => _chartLast; private set => Set(ref _chartLast, value); }

        private void Field(ref string field, string value)
        {
            if (value != null && Set(ref field, value)) Changed();
        }

        private void Changed()
        {
            ClearResult();
            OnPropertyChanged(nameof(IsReady));
            CommandManager.InvalidateRequerySuggested();
        }

        private void ClearResult()
        {
            if (_result == null && Rows.Count == 0) return;
            _result = null;
            Rows.Clear(); Methods.Clear(); SeriesNames.Clear(); Warnings.Clear();
            ResultText = null;
            HistoryPoints = ForecastPoints = BandPoints = null;
            OnPropertyChanged(nameof(HasResult)); OnPropertyChanged(nameof(HasGroups));
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase) && !n.StartsWith("Forecast ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            Sync(Sheets, names);
            if (_sheet == null || !names.Contains(_sheet))
            {
                _sheet = names.Contains(_shell.Profile?.Region?.SheetName) ? _shell.Profile.Region.SheetName : names.FirstOrDefault();
                OnPropertyChanged(nameof(Sheet));
                _ = LoadAsync();
            }
            else if (_table == null) _ = LoadAsync();
        }

        /// <summary>Opens the page on a sheet with the columns already chosen (from the chat).</summary>
        public void Open(string sheet, string date, string value, string group, int horizon, ForecastPeriod period)
        {
            _horizon = horizon.ToString(CultureInfo.InvariantCulture);
            _period = period.ToString();
            OnPropertyChanged(nameof(Horizon)); OnPropertyChanged(nameof(Period));
            _pending = (date, value, group);
            LoadSheets();
            if (sheet != null && Sheets.Contains(sheet) && sheet != _sheet) Sheet = sheet;
            else _ = LoadAsync();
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
            await Dispatcher.Yield(DispatcherPriority.Background);
            if (version != _loadVersion) return;
            ClearResult();
            _table = null;
            LoadedText = null;
            OnPropertyChanged(nameof(HasTable));
            if (_sheet == null) return;
            SourceTable t = null;
            string name = _sheet;
            await _shell.RunAsync("Reading the sheet...", (ct, progress) => { t = _shell.Services.Host.ReadSheetTable(name); return Task.CompletedTask; });
            if (t == null || version != _loadVersion) return;
            _table = t;
            var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            Sync(Columns, headers);
            Sync(OptionalColumns, new[] { None }.Concat(headers).ToList());
            var (date, value) = Suggest(t);
            var pending = _pending;
            _pending = null;
            _date = Pick(pending?.date, headers) ?? date ?? headers.FirstOrDefault();
            _value = Pick(pending?.value, headers) ?? value ?? headers.LastOrDefault();
            _group = Pick(pending?.group, headers) ?? None;
            foreach (var p in new[] { nameof(DateColumn), nameof(ValueColumn), nameof(GroupColumn), nameof(HasTable) }) OnPropertyChanged(p);
            LoadedText = $"{t.Name}: {t.RowCount:N0} rows." + (date == null ? " No column holds dates; choose the date column." : string.Empty);
            Changed();
            if (pending != null && IsReady) await PreviewAsync();
        }

        private static string Pick(string wanted, List<string> headers) =>
            string.IsNullOrWhiteSpace(wanted) ? null : headers.FirstOrDefault(h => string.Equals(h, wanted, StringComparison.OrdinalIgnoreCase));

        /// <summary>The date column (most values read as dates) and the amount column (numeric, named like amount / sales / value).</summary>
        public static (string date, string value) Suggest(SourceTable t)
        {
            string date = null, value = null;
            int bestDate = 0;
            double bestValue = 0;
            for (int c = 0; c < t.Headers.Length; c++)
            {
                string h = t.Headers[c];
                if (string.IsNullOrWhiteSpace(h)) continue;
                int dates = 0, nums = 0, filled = 0;
                int n = Math.Min(t.RowCount, 2000);
                for (int r = 0; r < n; r++)
                {
                    var v = t.Rows[r, c];
                    if (v == null || v is string s && s.Trim().Length == 0) continue;
                    filled++;
                    if (v is double d && d >= 20000 && d < 73000 && Regex.IsMatch(h, @"date|month|period|day|year|dt\b", RegexOptions.IgnoreCase) || v is string && Forecaster.ToDate(v) != null) dates++;
                    else if (v is double && IsDateFormat(t.NumberFormats, c)) dates++;
                    if (Forecaster.ToNumber(v) != null && !(v is string)) nums++;
                }
                if (filled == 0) continue;
                if (dates >= filled * 0.8 && dates > bestDate) { bestDate = dates; date = h; continue; }
                if (nums < filled * 0.8 || Regex.IsMatch(h, @"\b(id|code|no|number|pin|phone|mobile|year)\b", RegexOptions.IgnoreCase)) continue;
                double score = nums + (Regex.IsMatch(h, @"amount|sales|revenue|total|value|net|gross|income|collection|billing|qty|quantity|units|cost|expense", RegexOptions.IgnoreCase) ? 100000 : 0);
                if (score > bestValue) { bestValue = score; value = h; }
            }
            return (date, value);
        }

        private static bool IsDateFormat(string[] formats, int c)
        {
            var f = formats != null && c < formats.Length ? formats[c] : null;
            if (string.IsNullOrEmpty(f) || f == "General") return false;
            var k = Regex.Replace(f.ToLowerInvariant(), "\"[^\"]*\"|\\[[^\\]]*\\]", string.Empty);
            return (k.Contains("d") || k.Contains("y") || k.Contains("mmm")) && !k.Contains("0") && !k.Contains("#");
        }

        public ForecastSpec BuildSpec()
        {
            if (!int.TryParse(_horizon, NumberStyles.Integer, CultureInfo.CurrentCulture, out int h) || h < 1 || h > 120)
            {
                _shell.ShowBanner(BannerKind.Warning, "Enter how many periods to forecast, from 1 to 120.");
                return null;
            }
            return new ForecastSpec
            {
                SourceName = _table.Name, DateColumn = _date, ValueColumn = _value, GroupColumn = _group == None ? null : _group,
                Sum = _sum, Horizon = h, SkipPartialLast = _skipPartial,
                Period = (ForecastPeriod)Enum.Parse(typeof(ForecastPeriod), _period ?? "Auto"),
                Model = Enum.GetValues(typeof(ForecastModel)).Cast<ForecastModel>().FirstOrDefault(m => Forecaster.Name(m) == _model)
            };
        }

        private async Task PreviewAsync()
        {
            var spec = BuildSpec();
            if (spec == null) return;
            var table = _table;
            await _shell.RunAsync("Forecasting...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                try { Show(Forecaster.Run(table, spec, ct)); }
                catch (ArgumentException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); }
            });
        }

        private async Task CreateAsync()
        {
            var r = _result;
            if (r == null) return;
            await _shell.RunAsync("Writing the forecast...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WriteForecast(r);
                _shell.Services.Record("report", $"Forecast of {r.Spec.ValueColumn} ({r.Spec.SourceName})", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(2)) : string.Empty));
                return Task.CompletedTask;
            });
        }

        private static string M(double v) => v.ToString("N2", CultureInfo.CurrentCulture);

        /// <summary>One-paragraph summary of a series' forecast, used here and in the chat.</summary>
        public static string Describe(ForecastResult r, ForecastSeries s)
        {
            var spec = r.Spec;
            int n = s.Actual.Count, last = Math.Min(spec.Horizon, n);
            string pers = ForecastResult.Plural(r.Period, spec.Horizon);
            double recent = s.Actual.Skip(n - last).Sum(), coming = s.ForecastTotal;
            string acc = s.Best != null && !double.IsNaN(s.Best.Wape) ? $" (accuracy {s.Best.Accuracy:P0} on the held-back {ForecastResult.Plural(r.Period, 2)})" : string.Empty;
            string head = spec.Sum
                ? $"Next {spec.Horizon} {pers} ({ForecastResult.Label(s.FuturePeriods[0], r.Period)} to {ForecastResult.Label(s.FuturePeriods[s.FuturePeriods.Count - 1], r.Period)}): {M(coming)} in total"
                  + (last == spec.Horizon && recent != 0 ? $", {(coming >= recent ? "+" : string.Empty)}{(coming - recent) / Math.Abs(recent):P1} on the last {last} {ForecastResult.Plural(r.Period, last)} ({M(recent)})." : ".")
                : $"Next {spec.Horizon} {pers}: about {M(coming / spec.Horizon)} on average per {ForecastResult.Plural(r.Period, 1)}.";
            return head + $" Method: {s.ModelName}{acc} - {s.ModelDetail}.";
        }

        private void Show(ForecastResult r)
        {
            ClearResult();
            _result = r;
            foreach (var s in r.Series.Where(s => s.Error == null)) SeriesNames.Add(s.Name);
            foreach (var w in r.Warnings) Warnings.Add(w);
            _series = SeriesNames.FirstOrDefault();
            OnPropertyChanged(nameof(Series));
            ShowSeries();
            OnPropertyChanged(nameof(HasResult)); OnPropertyChanged(nameof(HasGroups));
            CommandManager.InvalidateRequerySuggested();
        }

        private void ShowSeries()
        {
            var r = _result;
            var s = r?.Series.FirstOrDefault(x => x.Name == _series);
            Rows.Clear(); Methods.Clear();
            if (s == null) return;
            ResultText = Describe(r, s);
            foreach (var m in s.Scores.OrderBy(x => x.Skipped != null).ThenBy(x => double.IsNaN(x.Mae) ? double.MaxValue : x.Mae))
                Methods.Add(new ForecastMethodRow
                {
                    Method = m.Name, Chosen = m.Chosen,
                    Accuracy = m.Skipped != null || double.IsNaN(m.Wape) ? "-" : m.Accuracy.ToString("P0", CultureInfo.CurrentCulture),
                    Result = m.Chosen ? "Used" : m.Skipped != null ? "Not tried: " + m.Skipped : string.Empty
                });
            int n = s.Actual.Count, from = Math.Max(0, n - 12);
            for (int i = from; i < n; i++) Rows.Add(new ForecastRow { Period = ForecastResult.Label(s.Periods[i], r.Period), Actual = M(s.Actual[i]) });
            for (int k = 0; k < s.Forecast.Count; k++)
                Rows.Add(new ForecastRow { Period = ForecastResult.Label(s.FuturePeriods[k], r.Period), Forecast = M(s.Forecast[k]), Low = M(s.Low[k]), High = M(s.High[k]), IsFuture = true });
            Chart(r, s);
        }

        private void Chart(ForecastResult r, ForecastSeries s)
        {
            int n = s.Actual.Count, from = Math.Max(0, n - 36), h = s.Forecast.Count;
            var hist = s.Actual.Skip(from).ToList();
            int total = hist.Count + h;
            double max = hist.Concat(s.High).Max(), min = Math.Min(0, hist.Concat(s.Low).Min());
            if (max <= min) max = min + 1;
            double X(int i) => total <= 1 ? 0 : i * ChartWidth / (total - 1);
            double Y(double v) => ChartHeight - (v - min) / (max - min) * ChartHeight;
            var hp = new PointCollection(hist.Select((v, i) => new Point(X(i), Y(v))));
            var fp = new PointCollection { new Point(X(hist.Count - 1), Y(hist[hist.Count - 1])) };
            for (int k = 0; k < h; k++) fp.Add(new Point(X(hist.Count + k), Y(s.Forecast[k])));
            var band = new PointCollection { new Point(X(hist.Count - 1), Y(hist[hist.Count - 1])) };
            for (int k = 0; k < h; k++) band.Add(new Point(X(hist.Count + k), Y(s.High[k])));
            for (int k = h - 1; k >= 0; k--) band.Add(new Point(X(hist.Count + k), Y(s.Low[k])));
            hp.Freeze(); fp.Freeze(); band.Freeze();
            HistoryPoints = hp; ForecastPoints = fp; BandPoints = band;
            ChartMax = max.ToString("N0", CultureInfo.CurrentCulture);
            ChartMin = min.ToString("N0", CultureInfo.CurrentCulture);
            ChartFirst = ForecastResult.Label(s.Periods[from], r.Period);
            ChartLast = ForecastResult.Label(s.FuturePeriods[h - 1], r.Period);
        }
    }
}
