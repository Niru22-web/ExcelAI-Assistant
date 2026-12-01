using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelAI.Core.Models
{
    public enum Aggregation { Sum, Count, Average, Min, Max, DistinctCount }

    public enum DateGrouping { None, Months, Quarters, Years, MonthsAndYears }

    public enum ChartKind { None, Column, Bar, Line, Pie, Doughnut }

    public sealed class PivotValueField
    {
        public string Field { get; set; }
        public Aggregation Aggregation { get; set; }
        /// <summary>Excel number format applied to the value field; null keeps Excel's default.</summary>
        public string NumberFormat { get; set; }

        public string Caption => Aggregation switch
        {
            Aggregation.Sum => "Total " + Field,
            Aggregation.Count => "Count of " + Field,
            Aggregation.Average => "Average " + Field,
            Aggregation.Min => "Min " + Field,
            Aggregation.Max => "Max " + Field,
            Aggregation.DistinctCount => "Distinct " + Field,
            _ => Field
        };

        public PivotValueField Clone() => (PivotValueField)MemberwiseClone();
    }

    /// <summary>Declarative description of a PivotTable. Validated before it reaches Excel.</summary>
    public sealed class PivotSpec
    {
        public string Name { get; set; }
        public List<string> Rows { get; set; } = new List<string>();
        public List<string> Columns { get; set; } = new List<string>();
        public List<PivotValueField> Values { get; set; } = new List<PivotValueField>();
        public List<string> Filters { get; set; } = new List<string>();
        /// <summary>Date field in Rows that should be grouped, and how.</summary>
        public string DateField { get; set; }
        public DateGrouping DateGrouping { get; set; }
        /// <summary>Sort the first row field by the first value field, descending.</summary>
        public bool SortByValueDescending { get; set; }
        /// <summary>Keep only the top N items of the first row field (0 = all).</summary>
        public int TopN { get; set; }
        public ChartKind Chart { get; set; }
        public string Style { get; set; } = "PivotStyleMedium7";

        public IEnumerable<string> AllFields =>
            Rows.Concat(Columns).Concat(Filters).Concat(Values.Select(v => v.Field));

        public PivotSpec Clone()
        {
            var c = (PivotSpec)MemberwiseClone();
            c.Rows = new List<string>(Rows);
            c.Columns = new List<string>(Columns);
            c.Filters = new List<string>(Filters);
            c.Values = Values.Select(v => v.Clone()).ToList();
            return c;
        }

        public string Describe()
        {
            var parts = new List<string>();
            if (Rows.Count > 0) parts.Add("Rows: " + string.Join(", ", Rows));
            if (Columns.Count > 0) parts.Add("Columns: " + string.Join(", ", Columns));
            if (Values.Count > 0) parts.Add("Values: " + string.Join(", ", Values.Select(v => v.Caption)));
            if (Filters.Count > 0) parts.Add("Filters: " + string.Join(", ", Filters));
            if (DateGrouping != DateGrouping.None && DateField != null) parts.Add($"{DateField} grouped by {DateGrouping}");
            if (TopN > 0) parts.Add($"Top {TopN}");
            return string.Join(" | ", parts);
        }
    }

    public sealed class FormulaSuggestion
    {
        public string Title { get; set; }
        public string Formula { get; set; }
        public string Explanation { get; set; }
        public ExcelVersionLevel RequiredLevel { get; set; } = ExcelVersionLevel.Excel2007;
        /// <summary>True when the formula returns a spilled dynamic array.</summary>
        public bool Spills { get; set; }
        public List<string> Notes { get; set; } = new List<string>();
    }

    public enum RecommendationKind { PivotTable, Chart, Formula, Report, Dashboard, DataQuality }

    /// <summary>A scored, explained suggestion produced by the rule engine.</summary>
    public sealed class Recommendation
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string RuleId { get; set; }
        public RecommendationKind Kind { get; set; }
        public string Title { get; set; }
        public string Explanation { get; set; }
        /// <summary>0..100 after rule weighting.</summary>
        public double Score { get; set; }
        public PivotSpec Pivot { get; set; }
        public FormulaSuggestion Formula { get; set; }
        public ReportRequest Report { get; set; }
        public DashboardSpec Dashboard { get; set; }
        /// <summary>True when the recommendation can be executed in Excel (otherwise it is advisory).</summary>
        public bool IsExecutable => Pivot != null || Formula != null || Report != null || Dashboard != null;
    }
}
