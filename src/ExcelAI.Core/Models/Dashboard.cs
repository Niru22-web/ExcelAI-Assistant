using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>
    /// Declarative dashboard: KPI cards plus up to four PivotCharts and a summary table, all driven by one
    /// PivotCache so slicers (and a timeline) filter every element together.
    /// </summary>
    public sealed class DashboardSpec
    {
        public string Title { get; set; }
        /// <summary>Numeric column that is totalled; null makes a count-only dashboard.</summary>
        public string Measure { get; set; }
        /// <summary>Column counted for "Transactions" (an identifier or the most complete column).</summary>
        public string CountField { get; set; }
        public string Date { get; set; }
        public string Category { get; set; }
        public ChartKind CategoryChart { get; set; } = ChartKind.Bar;
        public string Distribution { get; set; }
        public ChartKind DistributionChart { get; set; } = ChartKind.Doughnut;
        public string TopField { get; set; }
        public int TopN { get; set; } = 10;
        public List<string> SlicerFields { get; set; } = new List<string>();
        public bool UseTimeline { get; set; } = true;
        public bool ShowSummaryTable { get; set; } = true;
        /// <summary>Number format for the measure (set from the analysis by DashboardPlanner.Complete).</summary>
        public string MeasureFormat { get; set; }
        /// <summary>True when the date column covers more than one year, so months are grouped with years.</summary>
        public bool DateSpansYears { get; set; }

        public DashboardSpec Clone()
        {
            var c = (DashboardSpec)MemberwiseClone();
            c.SlicerFields = new List<string>(SlicerFields);
            return c;
        }
    }

    public sealed class PreviewPoint
    {
        public PreviewPoint(string label, double value) { Label = label; Value = value; }
        public string Label { get; }
        public double Value { get; }
    }

    public sealed class PreviewSeries
    {
        public string Title { get; set; }
        public ChartKind Chart { get; set; }
        public List<PreviewPoint> Points { get; } = new List<PreviewPoint>();
    }

    /// <summary>Numbers the dashboard will show for the unfiltered data (computed in C# for the preview and tests).</summary>
    public sealed class DashboardPreview
    {
        public List<ReportKpi> Kpis { get; } = new List<ReportKpi>();
        public List<PreviewSeries> Charts { get; } = new List<PreviewSeries>();
        public List<string> Warnings { get; } = new List<string>();
    }
}
