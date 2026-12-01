using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ExcelAI.Core.Models
{
    public enum TextCase { None, Upper, Lower, Proper }

    /// <summary>What the user asked to clean. Column lists hold header names.</summary>
    public sealed class CleaningOptions
    {
        public List<string> TrimColumns { get; set; } = new List<string>();
        public Dictionary<string, TextCase> CaseColumns { get; set; } = new Dictionary<string, TextCase>(StringComparer.OrdinalIgnoreCase);
        public List<string> UnifyColumns { get; set; } = new List<string>();
        public List<string> NumberColumns { get; set; } = new List<string>();
        public List<string> TextDateColumns { get; set; } = new List<string>();
        /// <summary>Display format applied to every converted date and, when FormatDateColumns is set, to all date columns.</summary>
        public string DateFormat { get; set; } = "dd-mmm-yyyy";
        public bool FormatDateColumns { get; set; }
        public bool RemoveBlankRows { get; set; }
        public bool RemoveDuplicates { get; set; }
        /// <summary>Columns that define a duplicate; empty means every column.</summary>
        public List<string> DuplicateKeyColumns { get; set; } = new List<string>();
        public bool BackupSheet { get; set; } = true;
    }

    public sealed class CellChange
    {
        public CellChange(int row, int column, object before, object after, string operation)
        {
            Row = row; Column = column; Before = before; After = after; Operation = operation;
        }
        /// <summary>0-based data row.</summary>
        public int Row { get; }
        /// <summary>0-based column in the region.</summary>
        public int Column { get; }
        public object Before { get; }
        public object After { get; private set; }
        public string Operation { get; private set; }
        /// <summary>Records a later operation on the same cell.</summary>
        public void Update(object after, string operation)
        {
            After = after;
            if (!Operation.Contains(operation)) Operation = Operation + " + " + operation;
        }
    }

    /// <summary>The exact changes a cleaning run would make, computed before anything is written.</summary>
    public sealed class CleaningPlan
    {
        public DataRegion Region { get; set; }
        public string[] Headers { get; set; }
        /// <summary>One entry per changed cell (last value wins when several operations touch a cell).</summary>
        public List<CellChange> Changes { get; } = new List<CellChange>();
        /// <summary>Data rows (0-based) that are completely blank after the cell changes.</summary>
        public List<int> BlankRows { get; } = new List<int>();
        /// <summary>Data rows (0-based) removed as duplicates of an earlier row (after cell changes and blank-row removal).</summary>
        public List<int> DuplicateRows { get; } = new List<int>();
        public List<int> DuplicateKeyColumns { get; } = new List<int>();
        /// <summary>Columns that get the date display format.</summary>
        public List<int> DateFormatColumns { get; } = new List<int>();
        public string DateFormat { get; set; }
        public Dictionary<string, int> Counts { get; } = new Dictionary<string, int>();
        public List<string> Warnings { get; } = new List<string>();
        public bool BackupSheet { get; set; }

        public bool HasWork => Changes.Count > 0 || BlankRows.Count > 0 || DuplicateRows.Count > 0 || DateFormatColumns.Count > 0;

        public string Summary
        {
            get
            {
                var parts = Counts.Where(kv => kv.Value > 0).Select(kv => $"{kv.Key}: {kv.Value:N0}").ToList();
                if (DateFormatColumns.Count > 0) parts.Add($"Date format {DateFormat} on {DateFormatColumns.Count} column(s)");
                return parts.Count == 0 ? "Nothing to change." : string.Join("; ", parts);
            }
        }
    }

    /// <summary>A block of rows read from a worksheet or file, used when combining data.</summary>
    public sealed class SourceTable
    {
        public string Name { get; set; }
        public string[] Headers { get; set; }
        /// <summary>0-based [row, column] Value2 values without the header row.</summary>
        public object[,] Rows { get; set; }
        public string[] NumberFormats { get; set; }
        /// <summary>Worksheet row of Rows[0, *] (0 when unknown).</summary>
        public int FirstDataRow { get; set; }
        /// <summary>Worksheet row of each data row when the rows are not contiguous (a filtered copy); else null.</summary>
        public int[] SheetRows { get; set; }
        /// <summary>Worksheet column of each header (null when unknown, e.g. a file or a computed table).</summary>
        public int[] SheetColumns { get; set; }
        public int HeaderRow => FirstDataRow > 0 ? FirstDataRow - 1 : 1;
        public int SheetRow(int r) => SheetRows != null ? SheetRows[r] : FirstDataRow > 0 ? FirstDataRow + r : r + 2;
        public int RowCount => Rows?.GetLength(0) ?? 0;
    }

    public sealed class CombinedTable
    {
        public string[] Headers { get; set; }
        public object[,] Rows { get; set; }
        public string[] NumberFormats { get; set; }
        public List<string> Warnings { get; } = new List<string>();
        public int RowCount => Rows.GetLength(0);
    }

    public enum ExportFormat { Pdf, Workbook, Csv }

    /// <summary>Helpers for writing text through Range.Value2 without Excel re-interpreting it.</summary>
    public static class ExcelText
    {
        /// <summary>
        /// True when Excel would turn the text into a number, date, boolean or formula if it were written as a
        /// value (e.g. "00123", "12-04-2025", "TRUE", "=x", "-abc"). Such text is written with a leading apostrophe.
        /// </summary>
        public static bool NeedsTextPrefix(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            char c = s[0];
            if (c == '=' || c == '+' || c == '-' || c == '@' || c == '\'') return true;
            string t = s.Trim();
            if (t.Length == 0) return false;
            if (string.Equals(t, "TRUE", StringComparison.OrdinalIgnoreCase) || string.Equals(t, "FALSE", StringComparison.OrdinalIgnoreCase)) return true;
            if (t[0] == '#') return true;
            if (char.IsDigit(t[0]) || t[0] == '.' || t[0] == '(' || t[0] == '$' || t[0] == '₹' || t[0] == '€' || t[0] == '£')
            {
                if (double.TryParse(t, NumberStyles.Any, CultureInfo.CurrentCulture, out _)) return true;
                if (double.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out _)) return true;
                if (t.EndsWith("%")) return true;
                if (DateTime.TryParse(t, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out _)) return true;
                if (t.IndexOfAny(new[] { '/', '-', ':' }) > 0) return true; // fractions, dates and times
            }
            else if (DateTime.TryParse(t, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out _)) return true; // "Apr 2025"
            return false;
        }

        public static object ForValue2(object v) => v is string s && NeedsTextPrefix(s) ? "'" + s : v ?? string.Empty;
    }
}
