using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Decides how each column of a report is formatted under the standard format: amounts get the amount format,
    /// whole numbers the count format, dates the date format; identifiers (invoice no., codes, phone, year...),
    /// percentages and text keep their look.
    /// </summary>
    public static class SheetStandardizer
    {
        private static readonly Regex IdWords = new Regex(@"\b(id|no|nos|num|number|code|ref|reference|pin|pincode|zip|phone|mobile|contact|year|yr|account|acct|a/c|gstin|pan|ifsc|invoice|inv|bill|voucher|vch|cheque|chq|utr|rrn|serial|sr|sl|s\.?no|emp|employee\s*code|batch|lot|hsn|sac)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex AmountWords = new Regex(@"amount|amt|value|total|balance|price|rate|cost|salary|wage|pay|tax|gst|igst|cgst|sgst|fee|charge|revenue|sales|income|expense|debit|credit|budget|actual|variance|net|gross|outstanding|due|paid|receipt|payment|discount|mrp|₹|\brs\b|inr", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DateWords = new Regex(@"date|\bdt\b|\bon\b|day|month|period|due\s*on|created|updated|posted|from|to\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static ColumnKind Classify(string header, IReadOnlyList<object> values, string numberFormat)
        {
            header = header ?? string.Empty;
            var f = (numberFormat ?? string.Empty).ToLowerInvariant();
            if (f.Contains("%")) return ColumnKind.Percent;
            var filled = values.Where(v => v != null && !(v is string s && s.Trim().Length == 0)).ToList();
            if (filled.Count == 0) return ColumnKind.Text;
            int numbers = filled.Count(v => v is double);
            bool mostlyNumbers = numbers * 10 >= filled.Count * 8;
            if (IsDateFormat(f) && mostlyNumbers) return ColumnKind.Date;
            if (mostlyNumbers && DateWords.IsMatch(header) && !AmountWords.IsMatch(header) && filled.OfType<double>().All(d => d >= 18000 && d < 73051))
                return ColumnKind.Date;
            if (!mostlyNumbers) return ColumnKind.Text;
            bool amountWord = AmountWords.IsMatch(header);
            if (IdWords.IsMatch(header) && !amountWord) return ColumnKind.Id;
            var nums = filled.OfType<double>().ToList();
            if (nums.Count > 0 && nums.All(d => d >= 0 && d < 1) && nums.Any(d => d > 0) && !amountWord) return ColumnKind.Percent;   // shares like 0.25
            bool decimals = nums.Any(d => Math.Abs(d - Math.Round(d)) > 1e-9);
            if (decimals || amountWord) return ColumnKind.Amount;
            // Whole numbers without a hint: long codes (e.g. 6+ digit numbers that never repeat) are identifiers.
            bool codes = nums.Count >= 5 && nums.All(d => d >= 100000) && nums.Distinct().Count() == nums.Count;
            return codes ? ColumnKind.Id : ColumnKind.Count;
        }

        public static bool IsDateFormat(string f)
        {
            if (string.IsNullOrEmpty(f) || f == "general" || f == "@") return false;
            var s = Regex.Replace(f, @"""[^""]*""|\[[^\]]*\]|\\.", string.Empty).ToLowerInvariant();
            return s.IndexOfAny(new[] { 'd', 'y', 'm' }) >= 0 && s.IndexOfAny(new[] { '0', '#' }) < 0;
        }

        /// <summary>The number format for a column, or null to keep it.</summary>
        public static string FormatFor(ColumnKind kind, StandardFormat f) => kind switch
        {
            ColumnKind.Amount => f.AmountFormat,
            ColumnKind.Count => f.CountFormat,
            ColumnKind.Date => f.DateFormat,
            _ => null
        };

        /// <summary>The header row: the first of the first 20 rows with at least two values (title rows above are skipped).</summary>
        public static int HeaderRow(object[,] values)
        {
            int r0 = values.GetLowerBound(0), r1 = values.GetUpperBound(0), c0 = values.GetLowerBound(1), c1 = values.GetUpperBound(1);
            for (int r = r0; r <= Math.Min(r1, r0 + 19); r++)
            {
                int n = 0;
                for (int c = c0; c <= c1; c++) if (values[r, c] != null && !(values[r, c] is string s && s.Trim().Length == 0)) n++;
                if (n >= 2) return r;
            }
            return -1;
        }

        public static readonly IReadOnlyList<(string Name, int Fill, int Font)> HeaderColours = new[]
        {
            ("Green", 0x417C10, 0xFFFFFF), ("Blue", 0x9C5A1F, 0xFFFFFF), ("Dark grey", 0x595959, 0xFFFFFF),
            ("Light grey", 0xF2F2F2, 0x000000), ("Light green", 0xDAEFE2, 0x000000), ("No fill (bold only)", -1, 0x000000)
        };
    }
}
