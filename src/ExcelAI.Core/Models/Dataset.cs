using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Core.Models
{
    /// <summary>Location of a tabular data block inside a workbook. Contains no cell values.</summary>
    public sealed class DataRegion
    {
        public string WorkbookName { get; set; }
        public string WorkbookFullName { get; set; }
        public string SheetName { get; set; }
        /// <summary>1-based worksheet row of the first row of the region (header row when HasHeader).</summary>
        public int FirstRow { get; set; }
        /// <summary>1-based worksheet column of the first column.</summary>
        public int FirstColumn { get; set; }
        /// <summary>Total rows including the header row.</summary>
        public int TotalRows { get; set; }
        public int ColumnCount { get; set; }
        public bool HasHeader { get; set; }
        /// <summary>Name of the Excel Table (ListObject) when the region is a table, else null.</summary>
        public string TableName { get; set; }

        public int DataRowCount => HasHeader ? TotalRows - 1 : TotalRows;
        public int FirstDataRow => HasHeader ? FirstRow + 1 : FirstRow;
        public int LastRow => FirstRow + TotalRows - 1;
        public int LastColumn => FirstColumn + ColumnCount - 1;

        /// <summary>Absolute A1 address of the whole region, e.g. $A$1:$H$500.</summary>
        public string Address => ExcelAddress.Range(FirstRow, FirstColumn, LastRow, LastColumn);

        /// <summary>Absolute A1 address of one data column (no header), e.g. $C$2:$C$500.</summary>
        public string DataColumnAddress(int columnIndex)
        {
            int col = FirstColumn + columnIndex;
            int lastDataRow = Math.Max(FirstDataRow, LastRow);
            return ExcelAddress.Range(FirstDataRow, col, lastDataRow, col);
        }

        public string CacheKey => (WorkbookFullName ?? WorkbookName) + "|" + SheetName + "|" + Address;

        public override string ToString() => $"'{SheetName}'!{Address}";
    }

    /// <summary>
    /// Column-oriented in-memory copy of a data region. Values are Excel Value2 values:
    /// double, string, bool, int (CVErr error code) or null.
    /// </summary>
    public sealed class DatasetSnapshot
    {
        public DatasetSnapshot(DataRegion region, string[] headers, object[][] columns, string[] numberFormats, int rowCount, bool truncated)
        {
            Region = region ?? throw new ArgumentNullException(nameof(region));
            Headers = headers ?? throw new ArgumentNullException(nameof(headers));
            Columns = columns ?? throw new ArgumentNullException(nameof(columns));
            NumberFormats = numberFormats ?? new string[headers.Length];
            RowCount = rowCount;
            Truncated = truncated;
            if (columns.Length != headers.Length) throw new ArgumentException("Header and column counts differ.");
        }

        public DataRegion Region { get; }
        public string[] Headers { get; }
        public object[][] Columns { get; }
        public string[] NumberFormats { get; }
        public int RowCount { get; }
        public int ColumnCount => Headers.Length;
        /// <summary>True when only the first N rows were read because of the configured row limit.</summary>
        public bool Truncated { get; }

        /// <summary>Converts a 0-based data row index to the 1-based worksheet row number.</summary>
        public int WorksheetRow(int dataRowIndex) => Region.FirstDataRow + dataRowIndex;
    }

    public enum ColumnDataType { Empty, Number, Date, Text, Boolean, Mixed }

    public enum ColumnRole { Unknown, Identifier, Measure, Category, Date, FreeText, Flag }

    /// <summary>Business meaning inferred from header wording and content.</summary>
    public enum SemanticTag
    {
        None, Identifier, Location, Department, Employee, Customer, Product, Status, Period, Category,
        Revenue, Amount, Expense, Salary, Quantity, Price, Date, Description, Mode
    }

    public sealed class ValueCount
    {
        public ValueCount(string value, int count) { Value = value; Count = count; }
        public string Value { get; }
        public int Count { get; }
        public override string ToString() => $"{Value} ({Count:N0})";
    }

    public sealed class RowValue
    {
        public RowValue(int worksheetRow, double value) { WorksheetRow = worksheetRow; Value = value; }
        public int WorksheetRow { get; }
        public double Value { get; }
    }

    public sealed class NumericStats
    {
        public int Count { get; set; }
        public double Sum { get; set; }
        public double Min { get; set; }
        public double Max { get; set; }
        public double Mean { get; set; }
        public double Median { get; set; }
        public double StdDev { get; set; }
        public double Q1 { get; set; }
        public double Q3 { get; set; }
        public int NegativeCount { get; set; }
        public int ZeroCount { get; set; }
        public bool AllIntegers { get; set; }
        public RowValue MaxAt { get; set; }
        public RowValue MinAt { get; set; }
        public int OutlierCount { get; set; }
        public List<RowValue> OutlierSamples { get; } = new List<RowValue>();
        public double LowerFence { get; set; }
        public double UpperFence { get; set; }
    }

    public sealed class DateStats
    {
        public DateTime Min { get; set; }
        public DateTime Max { get; set; }
        public int DistinctMonths { get; set; }
        public int DistinctYears { get; set; }
    }

    public sealed class ColumnProfile
    {
        public int Index { get; set; }
        public string Name { get; set; }
        public string ColumnLetter { get; set; }
        public ColumnDataType DataType { get; set; }
        public ColumnRole Role { get; set; }
        public SemanticTag Tag { get; set; }
        /// <summary>Short human explanation of why the role was chosen.</summary>
        public string RoleReason { get; set; }

        public int NonBlankCount { get; set; }
        public int BlankCount { get; set; }
        public int NumberCount { get; set; }
        public int TextCount { get; set; }
        public int DateCount { get; set; }
        public int BooleanCount { get; set; }
        public int ErrorCount { get; set; }
        public int NumbersStoredAsText { get; set; }
        public int DatesStoredAsText { get; set; }
        public int ExtraSpacesCount { get; set; }

        /// <summary>Distinct value count; when DistinctCapped it is a lower bound.</summary>
        public int DistinctCount { get; set; }
        public bool DistinctCapped { get; set; }
        public int DuplicateValueCount { get; set; }
        public List<ValueCount> TopValues { get; set; } = new List<ValueCount>();
        /// <summary>Groups of values that differ only by case or spacing, e.g. "Pune" / "pune ".</summary>
        public List<List<string>> InconsistentVariants { get; set; } = new List<List<string>>();
        /// <summary>All distinct text values when cardinality is small enough (used for natural-language matching).</summary>
        public List<string> KnownValues { get; set; } = new List<string>();

        public NumericStats Numeric { get; set; }
        public DateStats Dates { get; set; }
        public string NumberFormat { get; set; }

        public double FillRate(int rows) => rows == 0 ? 0 : (double)NonBlankCount / rows;
        public double DistinctRatio => NonBlankCount == 0 ? 0 : (double)DistinctCount / NonBlankCount;

        public override string ToString() => $"{Name} [{DataType}/{Role}]";
    }

    public enum InsightSeverity { Info, Notice, Warning }

    public enum InsightCategory { Summary, DataQuality, Pattern, Trend }

    public sealed class Insight
    {
        public InsightSeverity Severity { get; set; }
        public InsightCategory Category { get; set; }
        public string Title { get; set; }
        public string Detail { get; set; }
        public string ColumnName { get; set; }
        /// <summary>Optional worksheet rows the user can jump to.</summary>
        public List<int> Rows { get; set; } = new List<int>();
    }

    public sealed class MonthlyPoint
    {
        public MonthlyPoint(int year, int month, double total, int count) { Year = year; Month = month; Total = total; Count = count; }
        public int Year { get; }
        public int Month { get; }
        public double Total { get; }
        public int Count { get; }
        public string Label => new DateTime(Year, Month, 1).ToString("MMM yyyy", System.Globalization.CultureInfo.InvariantCulture);
    }

    public sealed class DatasetProfile
    {
        public DataRegion Region { get; set; }
        public int RowCount { get; set; }
        public int ColumnCount { get; set; }
        public bool Truncated { get; set; }
        public List<ColumnProfile> Columns { get; set; } = new List<ColumnProfile>();
        public int BlankCellCount { get; set; }
        public int BlankRowCount { get; set; }
        public List<int> BlankRowSamples { get; set; } = new List<int>();
        public int DuplicateRowCount { get; set; }
        /// <summary>Worksheet rows that repeat an earlier row exactly.</summary>
        public List<int> DuplicateRowSamples { get; set; } = new List<int>();
        public List<Insight> Insights { get; set; } = new List<Insight>();
        /// <summary>Monthly totals of the primary measure by the primary date column (when both exist).</summary>
        public List<MonthlyPoint> MonthlyTrend { get; set; } = new List<MonthlyPoint>();
        public string TrendMeasure { get; set; }
        public string TrendDate { get; set; }
        public TimeSpan Elapsed { get; set; }
        public DateTime CreatedAt { get; set; } = DateTime.Now;

        public IEnumerable<ColumnProfile> ColumnsWithRole(ColumnRole role) => Columns.Where(c => c.Role == role);
        public ColumnProfile Column(string name) =>
            Columns.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));
        public int TotalCells => RowCount * ColumnCount;
    }
}
