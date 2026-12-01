using System;
using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>Feature level of the running Excel build, ordered from oldest to newest.</summary>
    public enum ExcelVersionLevel
    {
        Excel2007 = 0,
        Excel2010 = 1,
        Excel2013 = 2,
        Excel2016 = 3,
        Excel2019 = 4,
        /// <summary>Dynamic arrays, XLOOKUP, LET (Excel 2021 / early Microsoft 365).</summary>
        Excel2021 = 5,
        /// <summary>LAMBDA, SCAN, TAKE, DROP, HSTACK, VSTACK, TEXTSPLIT (Excel 2024 / Microsoft 365).</summary>
        Excel2024 = 6,
        /// <summary>Newest Microsoft 365 functions such as GROUPBY, PIVOTBY, REGEXTEST.</summary>
        Microsoft365 = 7
    }

    public static class ExcelVersionLevelExtensions
    {
        public static string DisplayName(this ExcelVersionLevel level) => level switch
        {
            ExcelVersionLevel.Excel2007 => "Excel 2007",
            ExcelVersionLevel.Excel2010 => "Excel 2010",
            ExcelVersionLevel.Excel2013 => "Excel 2013",
            ExcelVersionLevel.Excel2016 => "Excel 2016",
            ExcelVersionLevel.Excel2019 => "Excel 2019",
            ExcelVersionLevel.Excel2021 => "Excel 2021",
            ExcelVersionLevel.Excel2024 => "Excel 2024",
            ExcelVersionLevel.Microsoft365 => "Microsoft 365",
            _ => level.ToString()
        };
    }

    public sealed class ExcelCapabilities
    {
        public string Version { get; set; }
        public string Build { get; set; }
        public bool Is64Bit { get; set; }
        public ExcelVersionLevel Level { get; set; }
        public bool DynamicArrays => Level >= ExcelVersionLevel.Excel2021;
        public bool XLookup => Level >= ExcelVersionLevel.Excel2021;
        public bool Let => Level >= ExcelVersionLevel.Excel2021;
        public bool Lambda => Level >= ExcelVersionLevel.Excel2024;
        public bool ArrayShaping => Level >= ExcelVersionLevel.Excel2024;
        public bool Ifs => Level >= ExcelVersionLevel.Excel2019;
        public string Description => $"{Level.DisplayName()} feature level (version {Version}, build {Build}, {(Is64Bit ? "64" : "32")}-bit)";

        public static ExcelCapabilities ForLevel(ExcelVersionLevel level) =>
            new ExcelCapabilities { Level = level, Version = "16.0", Build = "n/a", Is64Bit = true };
    }

    public sealed class WorkbookContext
    {
        public bool HasWorkbook { get; set; }
        public string WorkbookName { get; set; }
        public string SheetName { get; set; }
        public string SelectionAddress { get; set; }
        public long SelectionCellCount { get; set; }
        public bool SheetProtected { get; set; }
        public string TableName { get; set; }

        public string Summary => !HasWorkbook ? "No workbook is open"
            : $"{WorkbookName} > {SheetName} > {SelectionAddress}";
    }

    public sealed class CellInfo
    {
        public string SheetName { get; set; }
        public string Address { get; set; }
        public string Formula { get; set; }
        public bool HasFormula { get; set; }
        public string DisplayText { get; set; }
        /// <summary>Excel error text such as #N/A when the cell holds an error value.</summary>
        public string ErrorText { get; set; }
        public bool IsEmpty { get; set; }
        public bool IsLocked { get; set; }
        public bool SheetProtected { get; set; }
    }

    public sealed class PivotInfo
    {
        public string WorkbookName { get; set; }
        public string SheetName { get; set; }
        public string Name { get; set; }
        public string SourceDescription { get; set; }
        public DateTime? RefreshDate { get; set; }
        public string Location { get; set; }
        public string Display => $"{Name} on {SheetName}";
    }

    public sealed class OperationResult
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public string SheetName { get; set; }
        public string Address { get; set; }
        public List<string> Warnings { get; set; } = new List<string>();

        public static OperationResult Ok(string message, string sheet = null, string address = null) =>
            new OperationResult { Success = true, Message = message, SheetName = sheet, Address = address };

        public static OperationResult Fail(string message) => new OperationResult { Success = false, Message = message };
    }

    public sealed class OperationProgress
    {
        public OperationProgress(string stage, double percent) { Stage = stage; Percent = Math.Max(0, Math.Min(100, percent)); }
        public string Stage { get; }
        public double Percent { get; }
    }

    /// <summary>Raised for expected, user-actionable problems (no data selected, sheet protected...).</summary>
    public sealed class UserFacingException : Exception
    {
        public UserFacingException(string message) : base(message) { }
        public UserFacingException(string message, Exception inner) : base(message, inner) { }
    }

    public sealed class FunctionInfo
    {
        public string Name { get; set; }
        public string Category { get; set; }
        public ExcelVersionLevel MinLevel { get; set; }
        /// <summary>Argument list as shown in Excel, optional arguments in brackets, e.g. "lookup_value, lookup_array, [match_mode]".</summary>
        public string Arguments { get; set; }
        public string Description { get; set; }
        public string Example { get; set; }
        public bool Volatile { get; set; }

        public string Syntax => $"{Name}({Arguments})";

        public IReadOnlyList<string> ArgumentNames
        {
            get
            {
                var list = new List<string>();
                if (string.IsNullOrWhiteSpace(Arguments)) return list;
                foreach (var raw in Arguments.Split(','))
                {
                    var a = raw.Trim();
                    if (a.Length > 0) list.Add(a);
                }
                return list;
            }
        }

        public int MinArgs
        {
            get { int n = 0; foreach (var a in ArgumentNames) if (!a.StartsWith("[") && a != "...") n++; return n; }
        }

        public int MaxArgs
        {
            get
            {
                var names = ArgumentNames;
                foreach (var a in names) if (a.Contains("...")) return 255;
                return names.Count;
            }
        }

        /// <summary>Name of the argument at the given position, handling repeating "..." arguments.</summary>
        public string ArgumentName(int index)
        {
            var names = ArgumentNames;
            if (index < names.Count && !names[index].Contains("...")) return names[index].Trim('[', ']');
            int ellipsis = -1;
            for (int i = 0; i < names.Count; i++) if (names[i].Contains("...")) { ellipsis = i; break; }
            if (ellipsis <= 0) return "argument " + (index + 1);
            // The repeating group is the run of optional arguments immediately before "...".
            int groupStart = ellipsis;
            while (groupStart > 0 && names[groupStart - 1].StartsWith("[")) groupStart--;
            if (groupStart == ellipsis) groupStart = ellipsis - 1;
            int groupSize = ellipsis - groupStart;
            int offset = index - groupStart;
            if (offset < 0) return "argument " + (index + 1);
            string template = names[groupStart + offset % groupSize].Trim('[', ']');
            string stem = template.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
            int firstNumber = 1;
            if (stem.Length < template.Length) int.TryParse(template.Substring(stem.Length), out firstNumber);
            return stem + (firstNumber + offset / groupSize);
        }
    }
}
