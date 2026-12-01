using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Pivot;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class FieldItem
    {
        public FieldItem(string name, ObservableCollection<FieldItem> owner, Action changed)
        {
            Name = name;
            RemoveCommand = new RelayCommand(() => { owner.Remove(this); changed(); });
        }
        public string Name { get; }
        public ICommand RemoveCommand { get; }
    }

    public sealed class ValueFieldItem : ObservableObject
    {
        private Aggregation _aggregation;
        private readonly Action _changed;

        public ValueFieldItem(PivotValueField v, ObservableCollection<ValueFieldItem> owner, Action changed)
        {
            Field = v.Field;
            NumberFormat = v.NumberFormat;
            _aggregation = v.Aggregation;
            _changed = changed;
            RemoveCommand = new RelayCommand(() => { owner.Remove(this); changed(); });
        }

        public string Field { get; }
        public string NumberFormat { get; }
        public Aggregation Aggregation { get => _aggregation; set { if (Set(ref _aggregation, value)) _changed(); } }
        public IEnumerable<Aggregation> Aggregations => new[] { Aggregation.Sum, Aggregation.Count, Aggregation.Average, Aggregation.Min, Aggregation.Max };
        public ICommand RemoveCommand { get; }
        public PivotValueField ToModel() => new PivotValueField { Field = Field, Aggregation = Aggregation, NumberFormat = Aggregation == Aggregation.Count ? "#,##0" : NumberFormat };
    }

    /// <summary>Editable preview of a PivotSpec; validated live against the analyzed dataset.</summary>
    public sealed class PivotEditor : ObservableObject
    {
        private readonly DatasetProfile _profile;
        private string _name;
        private string _selectedField;
        private DateGrouping _dateGrouping;
        private ChartKind _chart;
        private int _topN;
        private bool _sortDesc;
        private string _dateField;

        public PivotEditor(PivotSpec spec, DatasetProfile profile, string why)
        {
            _profile = profile;
            Why = why;
            _name = spec.Name;
            foreach (var f in spec.Rows) Rows.Add(new FieldItem(f, Rows, Validate));
            foreach (var f in spec.Columns) Columns.Add(new FieldItem(f, Columns, Validate));
            foreach (var f in spec.Filters) Filters.Add(new FieldItem(f, Filters, Validate));
            foreach (var v in spec.Values) Values.Add(new ValueFieldItem(v, Values, Validate));
            _dateGrouping = spec.DateGrouping;
            _dateField = spec.DateField;
            _chart = spec.Chart;
            _topN = spec.TopN;
            _sortDesc = spec.SortByValueDescending;
            AvailableFields = profile.Columns.Where(c => !string.IsNullOrWhiteSpace(c.Name) && c.DataType != ColumnDataType.Empty).Select(c => c.Name).ToList();
            _selectedField = AvailableFields.FirstOrDefault();

            AddRowCommand = new RelayCommand(() => AddTo(Rows), CanAdd);
            AddColumnCommand = new RelayCommand(() => AddTo(Columns), CanAdd);
            AddFilterCommand = new RelayCommand(() => AddTo(Filters), CanAdd);
            AddValueCommand = new RelayCommand(AddValue, () => SelectedField != null);
            Validate();
        }

        public string Why { get; }
        public string Name { get => _name; set { if (Set(ref _name, value)) Validate(); } }
        public ObservableCollection<FieldItem> Rows { get; } = new ObservableCollection<FieldItem>();
        public ObservableCollection<FieldItem> Columns { get; } = new ObservableCollection<FieldItem>();
        public ObservableCollection<FieldItem> Filters { get; } = new ObservableCollection<FieldItem>();
        public ObservableCollection<ValueFieldItem> Values { get; } = new ObservableCollection<ValueFieldItem>();
        public ObservableCollection<string> Errors { get; } = new ObservableCollection<string>();
        public List<string> AvailableFields { get; }
        public string SelectedField { get => _selectedField; set => Set(ref _selectedField, value); }

        public IEnumerable<DateGrouping> Groupings => new[] { DateGrouping.None, DateGrouping.Months, DateGrouping.MonthsAndYears, DateGrouping.Quarters, DateGrouping.Years };
        public IEnumerable<ChartKind> Charts => new[] { ChartKind.None, ChartKind.Column, ChartKind.Bar, ChartKind.Line, ChartKind.Pie, ChartKind.Doughnut };

        public DateGrouping DateGrouping { get => _dateGrouping; set { if (Set(ref _dateGrouping, value)) Validate(); } }
        public ChartKind Chart { get => _chart; set { if (Set(ref _chart, value)) Validate(); } }
        public int TopN { get => _topN; set { if (Set(ref _topN, value)) Validate(); } }
        public bool SortDescending { get => _sortDesc; set => Set(ref _sortDesc, value); }
        public bool HasDateField => _profile.Columns.Any(c => c.Role == ColumnRole.Date);
        public bool IsValid => Errors.Count == 0;

        public ICommand AddRowCommand { get; }
        public ICommand AddColumnCommand { get; }
        public ICommand AddFilterCommand { get; }
        public ICommand AddValueCommand { get; }

        private bool CanAdd() => SelectedField != null &&
            !Rows.Concat(Columns).Concat(Filters).Any(f => string.Equals(f.Name, SelectedField, StringComparison.OrdinalIgnoreCase));

        private void AddTo(ObservableCollection<FieldItem> target)
        {
            target.Add(new FieldItem(SelectedField, target, Validate));
            Validate();
        }

        private void AddValue()
        {
            var col = _profile.Column(SelectedField);
            bool numeric = col?.DataType == ColumnDataType.Number;
            Values.Add(new ValueFieldItem(new PivotValueField
            {
                Field = SelectedField,
                Aggregation = numeric ? Aggregation.Sum : Aggregation.Count,
                NumberFormat = numeric ? (col.Numeric?.AllIntegers == true ? "#,##0" : "#,##0.00") : "#,##0"
            }, Values, Validate));
            Validate();
        }

        public PivotSpec ToSpec()
        {
            var spec = new PivotSpec
            {
                Name = string.IsNullOrWhiteSpace(Name) ? "PivotTable" : Name.Trim(),
                Rows = Rows.Select(r => r.Name).ToList(),
                Columns = Columns.Select(r => r.Name).ToList(),
                Filters = Filters.Select(r => r.Name).ToList(),
                Values = Values.Select(v => v.ToModel()).ToList(),
                DateGrouping = DateGrouping,
                Chart = Chart,
                TopN = TopN,
                SortByValueDescending = SortDescending || TopN > 0
            };
            if (DateGrouping != DateGrouping.None)
            {
                // Group the date field placed in Rows/Columns (prefer the one the recommendation chose).
                var placed = spec.Rows.Concat(spec.Columns).ToList();
                spec.DateField = placed.FirstOrDefault(f => string.Equals(f, _dateField, StringComparison.OrdinalIgnoreCase))
                                 ?? placed.FirstOrDefault(f => _profile.Column(f)?.Role == ColumnRole.Date)
                                 ?? _dateField;
            }
            return spec;
        }

        public void Validate()
        {
            Errors.Clear();
            foreach (var e in PivotSpecValidator.Validate(ToSpec(), _profile)) Errors.Add(e);
            OnPropertyChanged(nameof(IsValid));
            OnPropertyChanged(nameof(Description));
        }

        public string Description => ToSpec().Describe();
    }

    public sealed class PivotViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private PivotEditor _editor;
        private RecommendationItem _selected;
        private PivotInfo _selectedExisting;

        public PivotViewModel(ShellViewModel shell)
        {
            _shell = shell;
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && Editor != null && Editor.IsValid);
            AnalyzeCommand = new AsyncCommand(() => shell.Data.AnalyzeAsync(force: false, navigate: false), () => !shell.IsBusy);
            NewBlankCommand = new RelayCommand(() => OpenSpec(new PivotSpec { Name = "Custom PivotTable" }, "Build your own layout: pick a field, then add it to Rows, Columns, Values or Filters."), () => shell.HasProfile);
            RefreshSelectedCommand = new AsyncCommand(RefreshSelectedAsync, () => !shell.IsBusy && SelectedExisting != null);
            RefreshAllCommand = new AsyncCommand(RefreshAllAsync, () => !shell.IsBusy);
            ReloadExistingCommand = new RelayCommand(RefreshExisting);
            shell.AnalysisChanged += (s, e) => Rebuild();
        }

        public ShellViewModel Shell => _shell;
        public ObservableCollection<RecommendationItem> Recommendations { get; } = new ObservableCollection<RecommendationItem>();
        public ObservableCollection<PivotInfo> Existing { get; } = new ObservableCollection<PivotInfo>();

        public RecommendationItem Selected
        {
            get => _selected;
            set
            {
                if (Set(ref _selected, value) && value?.Recommendation.Pivot != null)
                    Editor = new PivotEditor(value.Recommendation.Pivot.Clone(), _shell.Profile, value.Explanation);
            }
        }

        public PivotEditor Editor { get => _editor; private set { if (Set(ref _editor, value)) OnPropertyChanged(nameof(HasEditor)); } }
        public bool HasEditor => _editor != null;
        public PivotInfo SelectedExisting { get => _selectedExisting; set => Set(ref _selectedExisting, value); }

        public ICommand CreateCommand { get; }
        public ICommand AnalyzeCommand { get; }
        public ICommand NewBlankCommand { get; }
        public ICommand RefreshSelectedCommand { get; }
        public ICommand RefreshAllCommand { get; }
        public ICommand ReloadExistingCommand { get; }

        public void OpenSpec(PivotSpec spec, string why)
        {
            if (_shell.Profile == null) return;
            _selected = Recommendations.FirstOrDefault(r => r.Recommendation.Pivot == spec);
            OnPropertyChanged(nameof(Selected));
            Editor = new PivotEditor(spec.Clone(), _shell.Profile, why);
        }

        private void Rebuild()
        {
            Recommendations.Clear();
            foreach (var r in _shell.Recommendations.Where(r => r.Pivot != null)) Recommendations.Add(new RecommendationItem(_shell, r));
            Editor = null;
        }

        public void RefreshExisting()
        {
            Existing.Clear();
            try { foreach (var p in _shell.Services.Host.GetPivotTables()) Existing.Add(p); }
            catch (Exception ex) { _shell.Services.Log.Warn("Listing PivotTables failed.", ex); }
        }

        private async Task CreateAsync()
        {
            var editor = Editor;
            var profile = _shell.Profile;
            if (editor == null || profile == null) return;
            editor.Validate();
            if (!editor.IsValid) return;
            var spec = editor.ToSpec();
            await _shell.RunAsync("Creating PivotTable...", (ct, progress) =>
            {
                var result = _shell.Services.Host.CreatePivotTable(profile.Region, spec);
                _shell.Services.Record("pivot", (result.Success ? "Created " : "Failed: ") + spec.Name, spec.Describe(), result.Success, _shell.Context);
                var kind = !result.Success ? BannerKind.Error : result.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, result.Message + (result.Warnings.Count > 0 ? " " + string.Join(" ", result.Warnings) : string.Empty));
                return Task.CompletedTask;
            });
            RefreshExisting();
        }

        private async Task RefreshSelectedAsync()
        {
            var p = SelectedExisting;
            if (p == null) return;
            await _shell.RunAsync("Refreshing " + p.Name + "...", (ct, progress) =>
            {
                var r = _shell.Services.Host.RefreshPivotTable(p);
                _shell.Services.Record("refresh", "Refreshed " + p.Name, r.Message, r.Success, _shell.Context);
                _shell.ShowBanner(r.Success ? BannerKind.Success : BannerKind.Error, r.Message);
                return Task.CompletedTask;
            });
            RefreshExisting();
        }

        public async Task RefreshAllAsync()
        {
            await _shell.RunAsync("Refreshing all PivotTables...", (ct, progress) =>
            {
                var r = _shell.Services.Host.RefreshAllPivotTables();
                _shell.Services.Record("refresh", "Refreshed all PivotTables", r.Message, r.Success, _shell.Context);
                _shell.ShowBanner(r.Success ? (r.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success) : BannerKind.Error,
                    r.Message + (r.Warnings.Count > 0 ? " " + string.Join(" ", r.Warnings) : string.Empty));
                return Task.CompletedTask;
            });
            RefreshExisting();
        }
    }
}
