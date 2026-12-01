using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;

namespace ExcelAI.Reports
{
    /// <summary>A group of rows sharing one category value, with the label written to the report.</summary>
    internal sealed class Group
    {
        public string Key { get; set; }
        public object Label { get; set; }
        public bool IsBlank { get; set; }
        public List<int> Rows { get; } = new List<int>();
        public string Display => IsBlank ? "(blank)" : Convert.ToString(Label, CultureInfo.CurrentCulture);
    }

    /// <summary>
    /// Read-only access to the snapshot with the same matching rules Excel's *IFS functions use
    /// (case-insensitive equality, blanks match "=", only numeric cells are summed), so computed
    /// preview values equal the live formulas written to the sheet.
    /// </summary>
    internal sealed class ReportData
    {
        public ReportData(DatasetSnapshot snapshot, DatasetProfile profile, ExcelCapabilities caps)
        {
            Snapshot = snapshot;
            Profile = profile;
            Caps = caps ?? ExcelCapabilities.ForLevel(ExcelVersionLevel.Excel2016);
            // A target sheet that differs from the data sheet makes every range carry its sheet prefix.
            Ctx = FormulaContext.From(profile, Caps, "\u0001report");
        }

        public DatasetSnapshot Snapshot { get; }
        public DatasetProfile Profile { get; }
        public ExcelCapabilities Caps { get; }
        public FormulaContext Ctx { get; }
        public int RowCount => Snapshot.RowCount;

        public ColumnProfile Col(string name)
        {
            var c = Profile.Column(name);
            if (c == null) throw new UserFacingException($"The column \"{name}\" is not in the analyzed data. Analyze the data again.");
            return c;
        }

        public string Range(string name) => Ctx.Range(Col(name));

        public double? Num(ColumnProfile c, int row) => Snapshot.Columns[c.Index][row] is double d ? d : (double?)null;

        /// <summary>Month index (year*12 + month-1) of a date cell, or -1.</summary>
        public int MonthKey(ColumnProfile c, int row)
        {
            object v = Snapshot.Columns[c.Index][row];
            if (v is double d && d >= 1 && d < 2958466 && c.DataType == ColumnDataType.Date)
            {
                var dt = DateTime.FromOADate(d);
                return dt.Year * 12 + dt.Month - 1;
            }
            if (v is DateTime x) return x.Year * 12 + x.Month - 1;
            return -1;
        }

        public static DateTime MonthStart(int key) => new DateTime(key / 12, key % 12 + 1, 1);

        public static string Key(object v)
        {
            switch (v)
            {
                case null: return string.Empty;
                case string s: return s.Length == 0 ? string.Empty : "s:" + s.ToLowerInvariant();
                case double d: return "n:" + d.ToString("R", CultureInfo.InvariantCulture);
                case bool b: return b ? "b:1" : "b:0";
                case int e: return "e:" + e;
                default: return "o:" + v;
            }
        }

        /// <summary>Groups rows by a column's value in first-seen order (error cells are skipped).</summary>
        public List<Group> Groups(ColumnProfile c, Func<int, bool> filter = null)
        {
            var map = new Dictionary<string, Group>();
            var list = new List<Group>();
            var values = Snapshot.Columns[c.Index];
            for (int r = 0; r < RowCount; r++)
            {
                if (filter != null && !filter(r)) continue;
                object v = values[r];
                if (v is int) continue;
                string k = Key(v);
                if (!map.TryGetValue(k, out var g))
                {
                    g = new Group { Key = k, Label = v, IsBlank = k.Length == 0 };
                    map[k] = g;
                    list.Add(g);
                }
                g.Rows.Add(r);
            }
            return list;
        }

        public bool Matches(ColumnProfile c, int row, IEnumerable<string> values)
        {
            object v = Snapshot.Columns[c.Index][row];
            if (!(v is string s)) return false;
            foreach (var x in values) if (string.Equals(s, x, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public double Sum(ColumnProfile m, IEnumerable<int> rows)
        {
            double sum = 0, comp = 0;
            var col = Snapshot.Columns[m.Index];
            foreach (int r in rows)
            {
                if (!(col[r] is double d)) continue;
                double y = d - comp, t = sum + y;
                comp = (t - sum) - y;
                sum = t;
            }
            return sum;
        }

        public double Mean(ColumnProfile m, IEnumerable<int> rows)
        {
            double sum = 0; int n = 0;
            var col = Snapshot.Columns[m.Index];
            foreach (int r in rows) if (col[r] is double d) { sum += d; n++; }
            return n == 0 ? 0 : sum / n;
        }

        public IEnumerable<int> AllRows => Enumerable.Range(0, RowCount);

        // ---- formula fragments ---------------------------------------------------------------------

        /// <summary>Criteria referencing the row label, or "=" for the blank group.</summary>
        public static string LabelCrit(Group g) => g.IsBlank ? "\"=\"" : "\"=\"&{L}";

        /// <summary>Criteria for one value or an array constant for several, e.g. {"Pending","Due"}.</summary>
        public static string ValuesCrit(IList<string> values) =>
            values.Count == 1 ? TextUtil.QuoteFormulaString(values[0]) : "{" + string.Join(",", values.Select(TextUtil.QuoteFormulaString)) + "}";

        public static string MonthCrit(string dateRange, string monthStartCell) =>
            $"{dateRange},\">=\"&{monthStartCell},{dateRange},\"<\"&EDATE({monthStartCell},1)";

        public static string MonthCritLiteral(string dateRange, DateTime month)
        {
            var next = month.AddMonths(1);
            return $"{dateRange},\">=\"&DATE({month.Year},{month.Month},1),{dateRange},\"<\"&DATE({next.Year},{next.Month},1)";
        }

        public string RankFunction => Caps.Level >= ExcelVersionLevel.Excel2010 ? "RANK.EQ" : "RANK";
    }
}
