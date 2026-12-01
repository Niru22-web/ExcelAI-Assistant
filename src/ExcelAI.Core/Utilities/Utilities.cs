using System;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelAI.Core.Utilities
{
    public static class ExcelAddress
    {
        public const int MaxRows = 1048576;
        public const int MaxColumns = 16384;

        public static string ColumnLetter(int column)
        {
            if (column < 1 || column > MaxColumns) throw new ArgumentOutOfRangeException(nameof(column));
            var sb = new StringBuilder();
            while (column > 0)
            {
                int rem = (column - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                column = (column - 1) / 26;
            }
            return sb.ToString();
        }

        public static int ColumnNumber(string letters)
        {
            if (string.IsNullOrEmpty(letters)) throw new ArgumentException("Column letters required.", nameof(letters));
            int n = 0;
            foreach (char ch in letters.ToUpperInvariant())
            {
                if (ch < 'A' || ch > 'Z') throw new ArgumentException("Invalid column letters: " + letters);
                n = n * 26 + (ch - 'A' + 1);
            }
            return n;
        }

        public static string Cell(int row, int column, bool absolute = true) =>
            absolute ? "$" + ColumnLetter(column) + "$" + row : ColumnLetter(column) + row;

        public static string Range(int firstRow, int firstColumn, int lastRow, int lastColumn, bool absolute = true) =>
            firstRow == lastRow && firstColumn == lastColumn
                ? Cell(firstRow, firstColumn, absolute)
                : Cell(firstRow, firstColumn, absolute) + ":" + Cell(lastRow, lastColumn, absolute);

        /// <summary>Quotes a sheet name for use in a reference when required, e.g. 'Sales Data'!.</summary>
        public static string SheetPrefix(string sheetName)
        {
            if (string.IsNullOrEmpty(sheetName)) return string.Empty;
            bool plain = Regex.IsMatch(sheetName, @"^[A-Za-z_][A-Za-z0-9_\.]*$") && !Regex.IsMatch(sheetName, @"^[A-Za-z]{1,3}\d+$");
            return plain ? sheetName + "!" : "'" + sheetName.Replace("'", "''") + "'!";
        }
    }

    public static class TextUtil
    {
        /// <summary>Lower-case, collapse whitespace and drop punctuation for fuzzy matching.</summary>
        public static string Normalize(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            var sb = new StringBuilder(s.Length);
            bool space = false;
            foreach (char ch in s)
            {
                if (char.IsLetterOrDigit(ch)) { sb.Append(char.ToLowerInvariant(ch)); space = false; }
                else if (!space && sb.Length > 0) { sb.Append(' '); space = true; }
            }
            return sb.ToString().Trim();
        }

        /// <summary>Normalized form with spaces removed: "Master ID" and "master_id" both become "masterid".</summary>
        public static string Compact(string s) => Normalize(s).Replace(" ", string.Empty);

        public static string QuoteFormulaString(string value) => "\"" + (value ?? string.Empty).Replace("\"", "\"\"") + "\"";

        public static string Truncate(string s, int max) =>
            string.IsNullOrEmpty(s) || s.Length <= max ? s : s.Substring(0, max - 1) + "…";

        public static string FormatNumber(double value)
        {
            double abs = Math.Abs(value);
            if (abs >= 1e7) return value.ToString("#,##0", CultureInfo.CurrentCulture);
            if (Math.Abs(value - Math.Round(value)) < 1e-9) return value.ToString("#,##0", CultureInfo.CurrentCulture);
            return value.ToString("#,##0.##", CultureInfo.CurrentCulture);
        }

        /// <summary>Makes a valid, unique-ish Excel sheet name (max 31 chars, no []:*?/\).</summary>
        public static string SafeSheetName(string s)
        {
            var cleaned = Regex.Replace(s ?? "Sheet", @"[\[\]\:\*\?\/\\]", " ").Trim().Trim('\'');
            if (cleaned.Length == 0) cleaned = "Sheet";
            return cleaned.Length > 31 ? cleaned.Substring(0, 31).TrimEnd() : cleaned;
        }
    }

    public static class AppPaths
    {
        public static string DataDirectory
        {
            get
            {
                var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelAI");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static string DatabasePath => Path.Combine(DataDirectory, "excelai.db");
        public static string LogDirectory => Path.Combine(DataDirectory, "logs");
    }

    /// <summary>Well-known keys in the settings store.</summary>
    public static class SettingKeys
    {
        public const string MaxRowsToAnalyze = "analysis.maxRows";
        public const string VersionOverride = "excel.versionOverride";
        public const string RulePrefix = "rules.";
        public static string RuleEnabled(string ruleId) => RulePrefix + ruleId + ".enabled";
        public static string RuleWeight(string ruleId) => RulePrefix + ruleId + ".weight";
        public const string MaxRecommendations = "rules.maxRecommendations";
    }
}
