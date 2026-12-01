using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Reports
{
    /// <summary>
    /// Builds report documents from a <see cref="ReportRequest"/> and the dataset. Every number is computed
    /// in C# (for preview and "values only" output) and also expressed as a native Excel formula
    /// (SUMIFS/COUNTIFS/AVERAGEIFS...) so live reports recalculate when the source data changes.
    /// </summary>
    public sealed class ReportBuilder
    {
        public const int MaxGroups = 200;
        public const int MaxCrossTabRows = 25;
        public const int MaxCrossTabMonths = 12;

        public ReportDocument Build(ReportRequest request, DatasetSnapshot snapshot, DatasetProfile profile, ExcelCapabilities caps, CancellationToken ct = default)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));
            var d = new ReportData(snapshot, profile, caps);
            var doc = new ReportDocument
            {
                Kind = request.Kind,
                Title = request.Title,
                Subtitle = $"Source: {profile.Region}  |  {profile.RowCount:N0} rows"
            };
            switch (request.Kind)
            {
                case ReportKind.CategoryPerformance:
                    Kpis(doc, d, request);
                    doc.Tables.Add(GroupTable(d, $"{request.Category}-wise performance", d.Col(request.Category), d.Col(request.Measures[0]), DateOrNull(d, request), ct));
                    break;
                case ReportKind.MonthlyMis:
                    Kpis(doc, d, request);
                    doc.Tables.Add(MonthlyTable(d, "Monthly summary", d.Col(request.Date), request.Measures.Select(d.Col).ToList(), ct));
                    if (request.Category != null)
                        doc.Tables.Add(CrossTab(d, d.Col(request.Category), d.Col(request.Date), d.Col(request.Measures[0]), ct));
                    break;
                case ReportKind.FinancialMis:
                    Kpis(doc, d, request);
                    doc.Tables.Add(MonthlyTable(d, "Month-wise financial summary", d.Col(request.Date), request.Measures.Select(d.Col).ToList(), ct));
                    if (request.Category != null)
                        doc.Tables.Add(GroupTable(d, $"{request.Category}-wise summary", d.Col(request.Category), d.Col(request.Measures[0]), d.Col(request.Date), ct));
                    break;
                case ReportKind.EmployeeProductivity:
                    Kpis(doc, d, request);
                    doc.Tables.Add(ProductivityTable(d, request, ct));
                    break;
                case ReportKind.BillingPending:
                    PendingReport(doc, d, request, ct);
                    break;
                case ReportKind.Reconciliation:
                    ReconciliationReport(doc, d, request, ct);
                    break;
                case ReportKind.TransactionSummary:
                    Kpis(doc, d, request);
                    doc.Tables.Add(ShareTable(d, $"{request.Status}-wise transaction summary", d.Col(request.Status), MeasureOrNull(d, request), ct));
                    if (request.Category2 != null)
                        doc.Tables.Add(ShareTable(d, $"{request.Category2}-wise transaction summary", d.Col(request.Category2), MeasureOrNull(d, request), ct));
                    break;
                case ReportKind.Variance:
                    doc.Tables.Add(VarianceTable(d, d.Col(request.Category), d.Col(request.Date), d.Col(request.Measures[0]), ct));
                    break;
                case ReportKind.TopBottom:
                    doc.Tables.Add(RankedTable(d, d.Col(request.Category), d.Col(request.Measures[0]), request.TopN, top: true));
                    doc.Tables.Add(RankedTable(d, d.Col(request.Category), d.Col(request.Measures[0]), request.TopN, top: false));
                    doc.Notes.Add("The Top and Bottom lists are chosen when the report is created; their values update with the data, but the selection of names does not.");
                    break;
                case ReportKind.RevenueExpense:
                    RevenueExpenseReport(doc, d, request, ct);
                    break;
                default:
                    throw new NotSupportedException(request.Kind.ToString());
            }

            foreach (var m in request.Measures.Select(d.Col).Where(c => c.ErrorCount > 0))
                doc.Notes.Add($"{m.Name} contains {m.ErrorCount:N0} error value(s). Live formulas that total it will show an error until they are fixed; choose 'Values only' to ignore them.");
            return doc;
        }

        private static ColumnProfile DateOrNull(ReportData d, ReportRequest r) => r.Date == null ? null : d.Col(r.Date);
        private static ColumnProfile MeasureOrNull(ReportData d, ReportRequest r) => r.Measures.Count == 0 ? null : d.Col(r.Measures[0]);

        // ---- KPI block ---------------------------------------------------------------------------------

        private static void Kpis(ReportDocument doc, ReportData d, ReportRequest r)
        {
            string anyCol = d.Ctx.Range(d.Profile.Columns.OrderByDescending(c => c.NonBlankCount).First());
            doc.Kpis.Add(new ReportKpi("Records", (double)d.RowCount, CellFormat.Integer, $"=ROWS({anyCol})"));
            if (r.Measures.Count > 0)
            {
                var m = d.Col(r.Measures[0]);
                string mR = d.Range(m.Name);
                doc.Kpis.Add(new ReportKpi("Total " + m.Name, d.Sum(m, d.AllRows), CellFormat.Number, $"=SUM({mR})"));
                doc.Kpis.Add(new ReportKpi("Average " + m.Name, d.Mean(m, d.AllRows), CellFormat.Number, $"=IFERROR(AVERAGE({mR}),0)"));
            }
            if (r.Category != null)
            {
                var c = d.Col(r.Category);
                int distinct = d.Groups(c).Count(g => !g.IsBlank);
                string cR = d.Range(c.Name);
                doc.Kpis.Add(new ReportKpi(c.Name + " count", (double)distinct, CellFormat.Integer,
                    d.Caps.DynamicArrays ? $"=IFERROR(COUNTA(UNIQUE(FILTER({cR},{cR}<>\"\"))),0)" : null));
            }
            if (r.Date != null)
            {
                var dc = d.Col(r.Date);
                if (dc.Dates != null)
                    doc.Kpis.Add(new ReportKpi("Period", $"{dc.Dates.Min:dd-MMM-yyyy} to {dc.Dates.Max:dd-MMM-yyyy}", CellFormat.Text));
            }
        }

        // ---- Shared helpers ----------------------------------------------------------------------------

        private static ReportCell Cell(object value, string formula = null) => new ReportCell(value, formula);
        private static ReportCell Blank() => new ReportCell(string.Empty);

        private static object Ratio(double num, double den) => den == 0 ? (object)string.Empty : num / den;

        private static List<int> MonthsBetween(ColumnProfile date)
        {
            var list = new List<int>();
            if (date?.Dates == null) return list;
            int first = date.Dates.Min.Year * 12 + date.Dates.Min.Month - 1;
            int last = date.Dates.Max.Year * 12 + date.Dates.Max.Month - 1;
            for (int k = first; k <= last; k++) list.Add(k);
            return list;
        }

        private static string MonthName(int key) => ReportData.MonthStart(key).ToString("MMM yyyy", CultureInfo.InvariantCulture);

        private static List<Group> Limit(List<Group> groups, ReportTable t, int max)
        {
            if (groups.Count <= max) return groups;
            t.Note = $"Showing the {max} largest of {groups.Count:N0} groups.";
            return groups.Take(max).ToList();
        }

        // ---- Category performance --------------------------------------------------------------------

        internal static ReportTable GroupTable(ReportData d, string title, ColumnProfile cat, ColumnProfile m, ColumnProfile date, CancellationToken ct)
        {
            string catR = d.Range(cat.Name), mR = d.Range(m.Name);
            var t = new ReportTable { Title = title };
            t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            t.Columns.Add(new ReportColumn("Transactions", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("Total " + m.Name, CellFormat.Number));
            t.Columns.Add(new ReportColumn("Average " + m.Name, CellFormat.Number));
            t.Columns.Add(new ReportColumn("Share %", CellFormat.Percent));
            t.Columns.Add(new ReportColumn("Rank", CellFormat.Integer));

            var months = MonthsBetween(date);
            bool compare = months.Count >= 2;
            int cur = compare ? months[months.Count - 1] : 0, prev = cur - 1;
            string dR = date != null ? d.Range(date.Name) : null;
            if (compare)
            {
                t.Columns.Add(new ReportColumn(MonthName(prev), CellFormat.Number));
                t.Columns.Add(new ReportColumn(MonthName(cur), CellFormat.Number));
                t.Columns.Add(new ReportColumn("Growth %", CellFormat.Percent) { SignColoured = true });
            }

            var groups = d.Groups(cat).Select(g => new { g, total = d.Sum(m, g.Rows) }).OrderByDescending(x => x.total).ToList();
            double grand = groups.Sum(x => x.total);
            var limited = Limit(groups.Select(x => x.g).ToList(), t, MaxGroups);
            var totals = groups.Select(x => x.total).ToList();

            foreach (var g in limited)
            {
                ct.ThrowIfCancellationRequested();
                double total = d.Sum(m, g.Rows);
                string crit = ReportData.LabelCrit(g);
                var row = new ReportRow();
                row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                row.Cells.Add(Cell((double)g.Rows.Count, $"=COUNTIFS({catR},{crit})"));
                row.Cells.Add(Cell(total, $"=SUMIFS({mR},{catR},{crit})"));
                row.Cells.Add(Cell(d.Mean(m, g.Rows), $"=IFERROR(AVERAGEIFS({mR},{catR},{crit}),0)"));
                row.Cells.Add(Cell(grand == 0 ? 0 : total / grand, "=IFERROR({C3}/{TOT3},0)"));
                row.Cells.Add(Cell((double)(1 + totals.Count(x => x > total)), $"={d.RankFunction}({{C3}},{{COL3}})"));
                if (compare)
                {
                    double p = d.Sum(m, g.Rows.Where(r => d.MonthKey(date, r) == prev));
                    double c = d.Sum(m, g.Rows.Where(r => d.MonthKey(date, r) == cur));
                    row.Cells.Add(Cell(p, $"=SUMIFS({mR},{catR},{crit},{ReportData.MonthCritLiteral(dR, ReportData.MonthStart(prev))})"));
                    row.Cells.Add(Cell(c, $"=SUMIFS({mR},{catR},{crit},{ReportData.MonthCritLiteral(dR, ReportData.MonthStart(cur))})"));
                    row.Cells.Add(Cell(p == 0 ? (object)string.Empty : (c - p) / Math.Abs(p), "=IF({C7}=0,\"\",({C8}-{C7})/ABS({C7}))"));
                }
                t.Rows.Add(row);
            }

            // When groups were cut, the total row still reports the whole dataset.
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell("Total"));
            int allRows = groups.Sum(x => x.g.Rows.Count);
            bool cut = limited.Count < groups.Count;
            tot.Cells.Add(Cell((double)allRows, cut ? $"=ROWS({catR})" : "=SUM({COL2})"));
            tot.Cells.Add(Cell(grand, cut ? $"=SUM({mR})" : "=SUM({COL3})"));
            tot.Cells.Add(Cell(d.Mean(m, groups.SelectMany(x => x.g.Rows)), $"=IFERROR(AVERAGE({mR}),0)"));
            tot.Cells.Add(Cell(grand == 0 ? 0.0 : limited.Sum(g => d.Sum(m, g.Rows)) / grand, "=SUM({COL5})"));
            tot.Cells.Add(Blank());
            if (compare)
            {
                var all = groups.SelectMany(x => x.g.Rows).ToList();
                double p = d.Sum(m, all.Where(r => d.MonthKey(date, r) == prev));
                double c = d.Sum(m, all.Where(r => d.MonthKey(date, r) == cur));
                tot.Cells.Add(Cell(p, cut ? $"=SUMIFS({mR},{ReportData.MonthCritLiteral(dR, ReportData.MonthStart(prev))})" : "=SUM({COL7})"));
                tot.Cells.Add(Cell(c, cut ? $"=SUMIFS({mR},{ReportData.MonthCritLiteral(dR, ReportData.MonthStart(cur))})" : "=SUM({COL8})"));
                tot.Cells.Add(Cell(p == 0 ? (object)string.Empty : (c - p) / Math.Abs(p), "=IF({C7}=0,\"\",({C8}-{C7})/ABS({C7}))"));
                if (months.Count >= 2) t.Note = (t.Note == null ? string.Empty : t.Note + " ") + $"{MonthName(cur)} is the latest month in the data and may be incomplete.";
            }
            t.Total = tot;
            return t;
        }

        // ---- Monthly table -----------------------------------------------------------------------------

        internal static ReportTable MonthlyTable(ReportData d, string title, ColumnProfile date, List<ColumnProfile> measures, CancellationToken ct)
        {
            string dR = d.Range(date.Name);
            var months = MonthsBetween(date);
            if (months.Count == 0) throw new UserFacingException($"{date.Name} has no valid dates.");
            var m1 = measures.FirstOrDefault();
            var t = new ReportTable { Title = title };
            t.Columns.Add(new ReportColumn("Month", CellFormat.Month));
            t.Columns.Add(new ReportColumn("Transactions", CellFormat.Integer));
            foreach (var m in measures) t.Columns.Add(new ReportColumn("Total " + m.Name, CellFormat.Number));
            int avgCol = 0, momCol = 0;
            if (m1 != null)
            {
                t.Columns.Add(new ReportColumn("Average " + m1.Name, CellFormat.Number));
                avgCol = t.Columns.Count;
                t.Columns.Add(new ReportColumn("MoM change %", CellFormat.Percent) { SignColoured = true });
                momCol = t.Columns.Count;
            }

            // One pass: bucket every row by month.
            var buckets = new Dictionary<int, List<int>>();
            for (int r = 0; r < d.RowCount; r++)
            {
                int k = d.MonthKey(date, r);
                if (k < 0) continue;
                if (!buckets.TryGetValue(k, out var list)) buckets[k] = list = new List<int>();
                list.Add(r);
            }

            double? prevTotal = null;
            foreach (int k in months)
            {
                ct.ThrowIfCancellationRequested();
                var rows = buckets.TryGetValue(k, out var l) ? l : new List<int>();
                string crit = ReportData.MonthCrit(dR, "{L}");
                var row = new ReportRow();
                row.Cells.Add(Cell(ReportData.MonthStart(k).ToOADate()));
                row.Cells.Add(Cell((double)rows.Count, $"=COUNTIFS({crit})"));
                foreach (var m in measures) row.Cells.Add(Cell(d.Sum(m, rows), $"=SUMIFS({d.Range(m.Name)},{crit})"));
                if (m1 != null)
                {
                    double total = d.Sum(m1, rows);
                    row.Cells.Add(Cell(d.Mean(m1, rows), $"=IFERROR(AVERAGEIFS({d.Range(m1.Name)},{crit}),0)"));
                    if (prevTotal == null) row.Cells.Add(Blank());
                    else row.Cells.Add(Cell(prevTotal.Value == 0 ? (object)string.Empty : (total - prevTotal.Value) / Math.Abs(prevTotal.Value),
                        "=IF(OR({P3}=\"\",{P3}=0),\"\",({C3}-{P3})/ABS({P3}))"));
                    prevTotal = total;
                }
                t.Rows.Add(row);
            }

            var all = months.SelectMany(k => buckets.TryGetValue(k, out var l) ? l : Enumerable.Empty<int>()).ToList();
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell("Total"));
            tot.Cells.Add(Cell((double)all.Count, "=SUM({COL2})"));
            for (int i = 0; i < measures.Count; i++) tot.Cells.Add(Cell(d.Sum(measures[i], all), $"=SUM({{COL{i + 3}}})"));
            if (m1 != null)
            {
                var first = ReportData.MonthStart(months[0]);
                var end = ReportData.MonthStart(months[months.Count - 1]).AddMonths(1);
                tot.Cells.Add(Cell(d.Mean(m1, all),
                    $"=IFERROR(AVERAGEIFS({d.Range(m1.Name)},{dR},\">=\"&DATE({first.Year},{first.Month},1),{dR},\"<\"&DATE({end.Year},{end.Month},1)),0)"));
                tot.Cells.Add(Blank());
            }
            t.Total = tot;
            if (months.Count >= 2) t.Note = $"{MonthName(months[months.Count - 1])} is the latest month in the data and may be incomplete.";
            return t;
        }

        // ---- Category x month cross-tab ------------------------------------------------------------------

        internal static ReportTable CrossTab(ReportData d, ColumnProfile cat, ColumnProfile date, ColumnProfile m, CancellationToken ct)
        {
            string catR = d.Range(cat.Name), dR = d.Range(date.Name), mR = d.Range(m.Name);
            var months = MonthsBetween(date);
            var t = new ReportTable { Title = $"{cat.Name}-wise {m.Name} by month" };
            if (months.Count > MaxCrossTabMonths)
            {
                months = months.Skip(months.Count - MaxCrossTabMonths).ToList();
                t.Note = $"Last {MaxCrossTabMonths} months shown.";
            }
            t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            foreach (int k in months)
                t.Columns.Add(new ReportColumn(MonthName(k), CellFormat.Number, ReportData.MonthStart(k).ToOADate()) { HeaderFormat = CellFormat.Month });
            t.Columns.Add(new ReportColumn("Total", CellFormat.Number));
            int lastMonthCol = months.Count + 1;

            var groups = d.Groups(cat).OrderByDescending(g => d.Sum(m, g.Rows.Where(r => months.Contains(d.MonthKey(date, r))))).ToList();
            if (groups.Count > MaxCrossTabRows)
            {
                t.Note = (t.Note == null ? string.Empty : t.Note + " ") + $"Largest {MaxCrossTabRows} of {groups.Count:N0} {cat.Name} values shown.";
                groups = groups.Take(MaxCrossTabRows).ToList();
            }
            var monthSet = new HashSet<int>(months);
            foreach (var g in groups)
            {
                ct.ThrowIfCancellationRequested();
                string crit = ReportData.LabelCrit(g);
                var byMonth = g.Rows.GroupBy(r => d.MonthKey(date, r)).ToDictionary(x => x.Key, x => x.ToList());
                var row = new ReportRow();
                row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                double rowTotal = 0;
                foreach (int k in months)
                {
                    double v = byMonth.TryGetValue(k, out var rows) ? d.Sum(m, rows) : 0;
                    rowTotal += v;
                    row.Cells.Add(Cell(v, $"=SUMIFS({mR},{catR},{crit},{ReportData.MonthCrit(dR, "{H}")})"));
                }
                row.Cells.Add(Cell(rowTotal, $"=SUM({{C2}}:{{C{lastMonthCol}}})"));
                t.Rows.Add(row);
            }
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell("Total"));
            for (int i = 2; i <= lastMonthCol + 1; i++)
                tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[i - 1].Value), $"=SUM({{COL{i}}})"));
            t.Total = tot;
            return t;
        }

        // ---- Variance ------------------------------------------------------------------------------------

        internal static ReportTable VarianceTable(ReportData d, ColumnProfile cat, ColumnProfile date, ColumnProfile m, CancellationToken ct)
        {
            var months = MonthsBetween(date);
            if (months.Count < 2) throw new UserFacingException($"Variance analysis needs at least two months of {date.Name}.");
            int cur = months[months.Count - 1], prev = cur - 1, ly = cur - 12;
            bool yoy = months.Contains(ly);
            string catR = d.Range(cat.Name), dR = d.Range(date.Name), mR = d.Range(m.Name);
            var t = new ReportTable { Title = $"{m.Name} variance by {cat.Name}: {MonthName(cur)} vs {MonthName(prev)}" };
            t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            t.Columns.Add(new ReportColumn(MonthName(prev), CellFormat.Number));
            t.Columns.Add(new ReportColumn(MonthName(cur), CellFormat.Number));
            t.Columns.Add(new ReportColumn("Variance", CellFormat.Number) { SignColoured = true });
            t.Columns.Add(new ReportColumn("Variance %", CellFormat.Percent) { SignColoured = true });
            t.Columns.Add(new ReportColumn("Direction", CellFormat.Text));
            if (yoy)
            {
                t.Columns.Add(new ReportColumn(MonthName(ly), CellFormat.Number));
                t.Columns.Add(new ReportColumn("Year-on-year %", CellFormat.Percent) { SignColoured = true });
            }

            string Crit(int k) => ReportData.MonthCritLiteral(dR, ReportData.MonthStart(k));
            var rowsOut = new List<(ReportRow row, double variance)>();
            foreach (var g in d.Groups(cat))
            {
                ct.ThrowIfCancellationRequested();
                string crit = ReportData.LabelCrit(g);
                double p = d.Sum(m, g.Rows.Where(r => d.MonthKey(date, r) == prev));
                double c = d.Sum(m, g.Rows.Where(r => d.MonthKey(date, r) == cur));
                var row = new ReportRow();
                row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                row.Cells.Add(Cell(p, $"=SUMIFS({mR},{catR},{crit},{Crit(prev)})"));
                row.Cells.Add(Cell(c, $"=SUMIFS({mR},{catR},{crit},{Crit(cur)})"));
                row.Cells.Add(Cell(c - p, "={C3}-{C2}"));
                row.Cells.Add(Cell(p == 0 ? (object)string.Empty : (c - p) / Math.Abs(p), "=IF({C2}=0,\"\",{C4}/ABS({C2}))"));
                row.Cells.Add(Cell(c > p ? "Up" : c < p ? "Down" : "No change", "=IF({C4}>0,\"Up\",IF({C4}<0,\"Down\",\"No change\"))"));
                if (yoy)
                {
                    double y = d.Sum(m, g.Rows.Where(r => d.MonthKey(date, r) == ly));
                    row.Cells.Add(Cell(y, $"=SUMIFS({mR},{catR},{crit},{Crit(ly)})"));
                    row.Cells.Add(Cell(y == 0 ? (object)string.Empty : (c - y) / Math.Abs(y), "=IF({C7}=0,\"\",({C3}-{C7})/ABS({C7}))"));
                }
                rowsOut.Add((row, c - p));
            }
            var ordered = rowsOut.OrderByDescending(x => Math.Abs(x.variance)).Select(x => x.row).ToList();
            if (ordered.Count > MaxGroups) { t.Note = $"Showing the {MaxGroups} largest changes of {ordered.Count:N0}."; ordered = ordered.Take(MaxGroups).ToList(); }
            t.Rows.AddRange(ordered);

            var tot = new ReportRow { IsTotal = true };
            double tp = t.Rows.Sum(r => (double)r.Cells[1].Value), tc = t.Rows.Sum(r => (double)r.Cells[2].Value);
            tot.Cells.Add(Cell("Total"));
            tot.Cells.Add(Cell(tp, "=SUM({COL2})"));
            tot.Cells.Add(Cell(tc, "=SUM({COL3})"));
            tot.Cells.Add(Cell(tc - tp, "={C3}-{C2}"));
            tot.Cells.Add(Cell(tp == 0 ? (object)string.Empty : (tc - tp) / Math.Abs(tp), "=IF({C2}=0,\"\",{C4}/ABS({C2}))"));
            tot.Cells.Add(Cell(tc > tp ? "Up" : tc < tp ? "Down" : "No change", "=IF({C4}>0,\"Up\",IF({C4}<0,\"Down\",\"No change\"))"));
            if (yoy)
            {
                double ty = t.Rows.Sum(r => (double)r.Cells[6].Value);
                tot.Cells.Add(Cell(ty, "=SUM({COL7})"));
                tot.Cells.Add(Cell(ty == 0 ? (object)string.Empty : (tc - ty) / Math.Abs(ty), "=IF({C7}=0,\"\",({C3}-{C7})/ABS({C7}))"));
            }
            t.Total = tot;
            t.Note = (t.Note == null ? string.Empty : t.Note + " ") + $"Sorted by size of change. {MonthName(cur)} is the latest month in the data and may be incomplete.";
            return t;
        }

        // ---- Shares (transaction summary) --------------------------------------------------------------------

        internal static ReportTable ShareTable(ReportData d, string title, ColumnProfile cat, ColumnProfile m, CancellationToken ct)
        {
            string catR = d.Range(cat.Name);
            string mR = m != null ? d.Range(m.Name) : null;
            var t = new ReportTable { Title = title };
            t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            t.Columns.Add(new ReportColumn("Transactions", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("% of transactions", CellFormat.Percent));
            if (m != null)
            {
                t.Columns.Add(new ReportColumn("Total " + m.Name, CellFormat.Number));
                t.Columns.Add(new ReportColumn("% of " + m.Name, CellFormat.Percent));
                t.Columns.Add(new ReportColumn("Average " + m.Name, CellFormat.Number));
            }
            var groups = d.Groups(cat).OrderByDescending(g => g.Rows.Count).ToList();
            int n = groups.Sum(g => g.Rows.Count);
            double grand = m == null ? 0 : groups.Sum(g => d.Sum(m, g.Rows));
            groups = Limit(groups, t, MaxGroups);
            foreach (var g in groups)
            {
                ct.ThrowIfCancellationRequested();
                string crit = ReportData.LabelCrit(g);
                var row = new ReportRow();
                row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                row.Cells.Add(Cell((double)g.Rows.Count, $"=COUNTIFS({catR},{crit})"));
                row.Cells.Add(Cell(n == 0 ? 0 : (double)g.Rows.Count / n, "=IFERROR({C2}/{TOT2},0)"));
                if (m != null)
                {
                    double s = d.Sum(m, g.Rows);
                    row.Cells.Add(Cell(s, $"=SUMIFS({mR},{catR},{crit})"));
                    row.Cells.Add(Cell(grand == 0 ? 0 : s / grand, "=IFERROR({C4}/{TOT4},0)"));
                    row.Cells.Add(Cell(d.Mean(m, g.Rows), $"=IFERROR(AVERAGEIFS({mR},{catR},{crit}),0)"));
                }
                t.Rows.Add(row);
            }
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell("Total"));
            tot.Cells.Add(Cell((double)t.Rows.Sum(r => (double)r.Cells[1].Value), "=SUM({COL2})"));
            tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[2].Value), "=SUM({COL3})"));
            if (m != null)
            {
                tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[3].Value), "=SUM({COL4})"));
                tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[4].Value), "=SUM({COL5})"));
                tot.Cells.Add(Cell(d.Mean(m, d.AllRows), $"=IFERROR(AVERAGE({mR}),0)"));
            }
            t.Total = tot;
            return t;
        }

        // ---- Employee productivity ------------------------------------------------------------------------

        private static ReportTable ProductivityTable(ReportData d, ReportRequest req, CancellationToken ct)
        {
            var emp = d.Col(req.Category);
            var m = MeasureOrNull(d, req);
            var date = DateOrNull(d, req);
            string eR = d.Range(emp.Name), mR = m != null ? d.Range(m.Name) : null;
            int months = Math.Max(1, MonthsBetween(date).Count);
            var t = new ReportTable { Title = $"{emp.Name} productivity" };
            t.Columns.Add(new ReportColumn(emp.Name, CellFormat.Text));
            t.Columns.Add(new ReportColumn("Transactions", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("% of transactions", CellFormat.Percent));
            t.Columns.Add(new ReportColumn("Rank", CellFormat.Integer));
            if (date != null) t.Columns.Add(new ReportColumn("Transactions per month", CellFormat.Number));
            if (m != null)
            {
                t.Columns.Add(new ReportColumn("Total " + m.Name, CellFormat.Number));
                t.Columns.Add(new ReportColumn("Average per transaction", CellFormat.Number));
            }
            var groups = d.Groups(emp).OrderByDescending(g => g.Rows.Count).ToList();
            var counts = groups.Select(g => g.Rows.Count).ToList();
            int n = counts.Sum();
            groups = Limit(groups, t, MaxGroups);
            int mCol = date != null ? 6 : 5;
            foreach (var g in groups)
            {
                ct.ThrowIfCancellationRequested();
                string crit = ReportData.LabelCrit(g);
                var row = new ReportRow();
                row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                row.Cells.Add(Cell((double)g.Rows.Count, $"=COUNTIFS({eR},{crit})"));
                row.Cells.Add(Cell(n == 0 ? 0 : (double)g.Rows.Count / n, "=IFERROR({C2}/{TOT2},0)"));
                row.Cells.Add(Cell((double)(1 + counts.Count(x => x > g.Rows.Count)), $"={d.RankFunction}({{C2}},{{COL2}})"));
                if (date != null) row.Cells.Add(Cell((double)g.Rows.Count / months, $"={{C2}}/{months}"));
                if (m != null)
                {
                    row.Cells.Add(Cell(d.Sum(m, g.Rows), $"=SUMIFS({mR},{eR},{crit})"));
                    row.Cells.Add(Cell(d.Mean(m, g.Rows), $"=IFERROR(AVERAGEIFS({mR},{eR},{crit}),0)"));
                }
                t.Rows.Add(row);
            }
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell("Total"));
            tot.Cells.Add(Cell((double)t.Rows.Sum(r => (double)r.Cells[1].Value), "=SUM({COL2})"));
            tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[2].Value), "=SUM({COL3})"));
            tot.Cells.Add(Blank());
            if (date != null) tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[1].Value) / months, $"={{C2}}/{months}"));
            if (m != null)
            {
                tot.Cells.Add(Cell(t.Rows.Sum(r => (double)r.Cells[mCol - 1].Value), $"=SUM({{COL{mCol}}})"));
                tot.Cells.Add(Cell(d.Mean(m, d.AllRows), $"=IFERROR(AVERAGE({mR}),0)"));
            }
            t.Total = tot;
            if (date != null) t.Note = $"Transactions per month uses the {months} month(s) covered by {date.Name}.";
            return t;
        }

        // ---- Billing pending ---------------------------------------------------------------------------------

        private static void PendingReport(ReportDocument doc, ReportData d, ReportRequest req, CancellationToken ct)
        {
            var cat = d.Col(req.Category);
            var m = MeasureOrNull(d, req);
            string catR = d.Range(cat.Name), mR = m != null ? d.Range(m.Name) : null;
            var t = new ReportTable { Title = $"Billing pending by {cat.Name}" };
            t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            t.Columns.Add(new ReportColumn("Records", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("Pending records", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("% pending", CellFormat.Percent));

            Func<int, bool> isPending;
            string pendCount, pendSum;
            ColumnProfile status = req.Status != null ? d.Col(req.Status) : null;
            if (status != null && req.PendingValues.Count > 0)
            {
                string sR = d.Range(status.Name), vals = ReportData.ValuesCrit(req.PendingValues);
                isPending = r => d.Matches(status, r, req.PendingValues);
                pendCount = $"=SUM(COUNTIFS({catR},{{CRIT}},{sR},{vals}))";
                pendSum = m != null ? $"=SUM(SUMIFS({mR},{catR},{{CRIT}},{sR},{vals}))" : null;
                doc.Notes.Add($"Pending means {status.Name} is {string.Join(" or ", req.PendingValues.Select(v => "\"" + v + "\""))}.");
            }
            else if (m != null)
            {
                isPending = r => d.Num(m, r) is double v && v > 0;
                pendCount = $"=COUNTIFS({catR},{{CRIT}},{mR},\">0\")";
                pendSum = $"=SUMIFS({mR},{catR},{{CRIT}})";
                doc.Notes.Add($"Pending means {m.Name} is greater than zero.");
            }
            else throw new UserFacingException("A pending report needs a status column with pending values or an outstanding amount column.");

            if (m != null)
            {
                t.Columns.Add(new ReportColumn("Pending " + m.Name, CellFormat.Number));
                t.Columns.Add(new ReportColumn("% of " + m.Name + " pending", CellFormat.Percent));
            }
            var date = DateOrNull(d, req);
            bool oldest = date != null && status != null && req.PendingValues.Count > 0 && d.Caps.Level >= ExcelVersionLevel.Excel2010;
            if (oldest) t.Columns.Add(new ReportColumn("Oldest pending", CellFormat.Date));

            var groups = d.Groups(cat)
                .Select(g => new { g, pend = g.Rows.Where(isPending).ToList() })
                .OrderByDescending(x => m != null ? d.Sum(m, x.pend) : x.pend.Count).ToList();
            var limited = groups.Take(MaxGroups).ToList();
            if (groups.Count > MaxGroups) t.Note = $"Showing the {MaxGroups} groups with the most pending of {groups.Count:N0}.";
            foreach (var x in limited)
            {
                ct.ThrowIfCancellationRequested();
                string crit = ReportData.LabelCrit(x.g);
                var row = new ReportRow();
                row.Cells.Add(Cell(x.g.IsBlank ? "(blank)" : x.g.Label));
                row.Cells.Add(Cell((double)x.g.Rows.Count, $"=COUNTIFS({catR},{crit})"));
                row.Cells.Add(Cell((double)x.pend.Count, pendCount.Replace("{CRIT}", crit)));
                row.Cells.Add(Cell(Ratio(x.pend.Count, x.g.Rows.Count), "=IF({C2}=0,\"\",{C3}/{C2})"));
                if (m != null)
                {
                    double pAmt = d.Sum(m, x.pend), all = d.Sum(m, x.g.Rows);
                    row.Cells.Add(Cell(pAmt, pendSum.Replace("{CRIT}", crit)));
                    // For an outstanding-amount column the pending amount is the column itself, so share is 100%.
                    row.Cells.Add(Cell(Ratio(pAmt, all), $"=IFERROR({{C5}}/SUMIFS({mR},{catR},{crit}),\"\")"));
                }
                if (oldest)
                {
                    var dates = x.pend.Select(r => d.Snapshot.Columns[date.Index][r]).OfType<double>().ToList();
                    string dR = d.Range(date.Name), sR = d.Range(status.Name);
                    string catTest = x.g.IsBlank ? $"({catR}=\"\")" : $"({catR}={{L}})";
                    row.Cells.Add(Cell(dates.Count == 0 ? (object)string.Empty : dates.Min(),
                        $"=IFERROR(AGGREGATE(15,6,{dR}/({catTest}*ISNUMBER(MATCH({sR},{ReportData.ValuesCrit(req.PendingValues)},0))),1),\"\")"));
                }
                t.Rows.Add(row);
            }
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell("Total"));
            double recs = t.Rows.Sum(r => (double)r.Cells[1].Value), pend = t.Rows.Sum(r => (double)r.Cells[2].Value);
            tot.Cells.Add(Cell(recs, "=SUM({COL2})"));
            tot.Cells.Add(Cell(pend, "=SUM({COL3})"));
            tot.Cells.Add(Cell(Ratio(pend, recs), "=IF({C2}=0,\"\",{C3}/{C2})"));
            if (m != null)
            {
                double pAmt = t.Rows.Sum(r => (double)r.Cells[4].Value);
                double all = limited.Sum(x => d.Sum(m, x.g.Rows));
                tot.Cells.Add(Cell(pAmt, "=SUM({COL5})"));
                tot.Cells.Add(Cell(Ratio(pAmt, all), $"=IFERROR({{C5}}/SUM({mR}),\"\")"));
            }
            if (oldest)
            {
                var vals = t.Rows.Select(r => r.Cells[t.Columns.Count - 1].Value).OfType<double>().ToList();
                tot.Cells.Add(Cell(vals.Count == 0 ? (object)string.Empty : vals.Min(), $"=IFERROR(AGGREGATE(15,6,{{COL{t.Columns.Count}}},1),\"\")"));
            }
            t.Total = tot;

            doc.Kpis.Add(new ReportKpi("Pending records", pend, CellFormat.Integer));
            doc.Kpis.Add(new ReportKpi("Records", recs, CellFormat.Integer));
            if (m != null) doc.Kpis.Add(new ReportKpi("Pending " + m.Name, t.Total.Cells[4].Value, CellFormat.Number));
            doc.Tables.Add(t);
        }

        // ---- Reconciliation ----------------------------------------------------------------------------------

        private static void ReconciliationReport(ReportDocument doc, ReportData d, ReportRequest req, CancellationToken ct)
        {
            var cat = d.Col(req.Category);
            string catR = d.Range(cat.Name);
            if (req.Measures.Count >= 2)
            {
                var a = d.Col(req.Measures[0]);
                var b = d.Col(req.Measures[1]);
                string aR = d.Range(a.Name), bR = d.Range(b.Name);
                var t = new ReportTable { Title = $"{a.Name} vs {b.Name} by {cat.Name}" };
                t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
                t.Columns.Add(new ReportColumn(a.Name, CellFormat.Number));
                t.Columns.Add(new ReportColumn(b.Name, CellFormat.Number));
                t.Columns.Add(new ReportColumn("Difference", CellFormat.Number) { SignColoured = true });
                t.Columns.Add(new ReportColumn("Status", CellFormat.Text));
                var rows = new List<(ReportRow r, double diff)>();
                foreach (var g in d.Groups(cat))
                {
                    ct.ThrowIfCancellationRequested();
                    string crit = ReportData.LabelCrit(g);
                    double va = d.Sum(a, g.Rows), vb = d.Sum(b, g.Rows);
                    var row = new ReportRow();
                    row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                    row.Cells.Add(Cell(va, $"=SUMIFS({aR},{catR},{crit})"));
                    row.Cells.Add(Cell(vb, $"=SUMIFS({bR},{catR},{crit})"));
                    row.Cells.Add(Cell(va - vb, "={C2}-{C3}"));
                    row.Cells.Add(Cell(Math.Abs(va - vb) < 0.005 ? "Matched" : "Difference", "=IF(ABS({C4})<0.005,\"Matched\",\"Difference\")"));
                    rows.Add((row, va - vb));
                }
                t.Rows.AddRange(rows.OrderByDescending(x => Math.Abs(x.diff)).Take(MaxGroups).Select(x => x.r));
                var tot = new ReportRow { IsTotal = true };
                double ta = t.Rows.Sum(r => (double)r.Cells[1].Value), tb = t.Rows.Sum(r => (double)r.Cells[2].Value);
                tot.Cells.Add(Cell("Total"));
                tot.Cells.Add(Cell(ta, "=SUM({COL2})"));
                tot.Cells.Add(Cell(tb, "=SUM({COL3})"));
                tot.Cells.Add(Cell(ta - tb, "={C2}-{C3}"));
                tot.Cells.Add(Cell(Math.Abs(ta - tb) < 0.005 ? "Matched" : "Difference", "=IF(ABS({C4})<0.005,\"Matched\",\"Difference\")"));
                t.Total = tot;
                int mismatched = rows.Count(x => Math.Abs(x.diff) >= 0.005);
                doc.Kpis.Add(new ReportKpi($"{cat.Name} values with a difference", (double)mismatched, CellFormat.Integer));
                doc.Kpis.Add(new ReportKpi("Total difference", ta - tb, CellFormat.Number));
                doc.Tables.Add(t);
                return;
            }

            // Status based: gross vs refunds and voids.
            var status = d.Col(req.Status);
            var m = d.Col(req.Measures[0]);
            string sR = d.Range(status.Name), mR = d.Range(m.Name);
            var excluded = req.RefundValues.Concat(req.VoidValues).ToList();
            bool refundsNegative = d.Sum(m, d.AllRows.Where(r => d.Matches(status, r, req.RefundValues))) < 0;
            string notIn = string.Join(",", excluded.Select(v => sR + "," + TextUtil.QuoteFormulaString("<>" + v)));

            var rt = new ReportTable { Title = $"{m.Name} reconciliation by {cat.Name}" };
            rt.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            rt.Columns.Add(new ReportColumn("Gross " + m.Name, CellFormat.Number));
            rt.Columns.Add(new ReportColumn("Refunds", CellFormat.Number));
            rt.Columns.Add(new ReportColumn("Voids", CellFormat.Number));
            rt.Columns.Add(new ReportColumn("Net " + m.Name, CellFormat.Number));
            rt.Columns.Add(new ReportColumn("Refund %", CellFormat.Percent) { SignColoured = false });
            string netFormula = refundsNegative ? "={C2}+{C3}" : "={C2}-{C3}";
            foreach (var g in d.Groups(cat).OrderByDescending(g => d.Sum(m, g.Rows)).Take(MaxGroups))
            {
                ct.ThrowIfCancellationRequested();
                string crit = ReportData.LabelCrit(g);
                double gross = d.Sum(m, g.Rows.Where(r => !d.Matches(status, r, excluded)));
                double refunds = req.RefundValues.Count == 0 ? 0 : d.Sum(m, g.Rows.Where(r => d.Matches(status, r, req.RefundValues)));
                double voids = req.VoidValues.Count == 0 ? 0 : d.Sum(m, g.Rows.Where(r => d.Matches(status, r, req.VoidValues)));
                double net = refundsNegative ? gross + refunds : gross - refunds;
                var row = new ReportRow();
                row.Cells.Add(Cell(g.IsBlank ? "(blank)" : g.Label));
                row.Cells.Add(Cell(gross, $"=SUMIFS({mR},{catR},{crit}{(notIn.Length > 0 ? "," + notIn : string.Empty)})"));
                row.Cells.Add(Cell(refunds, req.RefundValues.Count == 0 ? "=0" : $"=SUM(SUMIFS({mR},{catR},{crit},{sR},{ReportData.ValuesCrit(req.RefundValues)}))"));
                row.Cells.Add(Cell(voids, req.VoidValues.Count == 0 ? "=0" : $"=SUM(SUMIFS({mR},{catR},{crit},{sR},{ReportData.ValuesCrit(req.VoidValues)}))"));
                row.Cells.Add(Cell(net, netFormula));
                row.Cells.Add(Cell(Ratio(Math.Abs(refunds), gross), "=IF({C2}=0,\"\",ABS({C3})/{C2})"));
                rt.Rows.Add(row);
            }
            var tr = new ReportRow { IsTotal = true };
            tr.Cells.Add(Cell("Total"));
            for (int i = 2; i <= 4; i++) tr.Cells.Add(Cell(rt.Rows.Sum(r => (double)r.Cells[i - 1].Value), $"=SUM({{COL{i}}})"));
            double tg = (double)tr.Cells[1].Value, trf = (double)tr.Cells[2].Value;
            tr.Cells.Add(Cell(refundsNegative ? tg + trf : tg - trf, netFormula));
            tr.Cells.Add(Cell(Ratio(Math.Abs(trf), tg), "=IF({C2}=0,\"\",ABS({C3})/{C2})"));
            rt.Total = tr;
            doc.Tables.Add(rt);
            doc.Notes.Add($"Gross excludes rows where {status.Name} is {string.Join(" or ", excluded.Select(v => "\"" + v + "\""))}. Net = Gross {(refundsNegative ? "+ Refunds (stored as negative amounts)" : "- Refunds")}; voided rows are excluded from Net.");

            // Identifiers that have both a void and a refund (a common duplicate-reversal problem).
            if (req.Identifier != null && req.RefundValues.Count > 0 && req.VoidValues.Count > 0)
            {
                var id = d.Col(req.Identifier);
                var both = d.Groups(id).Where(g => !g.IsBlank && g.Rows.Any(r => d.Matches(status, r, req.RefundValues)) && g.Rows.Any(r => d.Matches(status, r, req.VoidValues))).ToList();
                var it = new ReportTable { Title = $"{id.Name} values with both a refund and a void ({both.Count:N0})" };
                it.Columns.Add(new ReportColumn(id.Name, CellFormat.Text));
                it.Columns.Add(new ReportColumn("Rows", CellFormat.Integer));
                it.Columns.Add(new ReportColumn(status.Name + " values", CellFormat.Text));
                it.Columns.Add(new ReportColumn("Total " + m.Name, CellFormat.Number));
                string idR = d.Range(id.Name);
                foreach (var g in both.Take(500))
                {
                    var row = new ReportRow();
                    row.Cells.Add(Cell(g.Label));
                    row.Cells.Add(Cell((double)g.Rows.Count, $"=COUNTIFS({idR},\"=\"&{{L}})"));
                    row.Cells.Add(Cell(string.Join(", ", g.Rows.Select(r => Convert.ToString(d.Snapshot.Columns[status.Index][r], CultureInfo.CurrentCulture)).Distinct(StringComparer.OrdinalIgnoreCase))));
                    row.Cells.Add(Cell(d.Sum(m, g.Rows), $"=SUMIFS({mR},{idR},\"=\"&{{L}})"));
                    it.Rows.Add(row);
                }
                it.Note = both.Count == 0 ? "None found." : (both.Count > 500 ? "First 500 shown. " : string.Empty) + "The list is fixed when the report is created.";
                doc.Tables.Add(it);
                doc.Kpis.Add(new ReportKpi($"{id.Name} with refund and void", (double)both.Count, CellFormat.Integer));
            }
        }

        // ---- Top / bottom -------------------------------------------------------------------------------------

        internal static ReportTable RankedTable(ReportData d, ColumnProfile cat, ColumnProfile m, int n, bool top)
        {
            string catR = d.Range(cat.Name), mR = d.Range(m.Name);
            var groups = d.Groups(cat).Where(g => !g.IsBlank).Select(g => new { g, total = d.Sum(m, g.Rows) }).ToList();
            var ordered = (top ? groups.OrderByDescending(x => x.total) : groups.OrderBy(x => x.total)).Take(n).ToList();
            double grand = d.Sum(m, d.AllRows);
            var t = new ReportTable { Title = $"{(top ? "Top" : "Bottom")} {ordered.Count} {cat.Name} by {m.Name}" };
            t.Columns.Add(new ReportColumn(cat.Name, CellFormat.Text));
            t.Columns.Add(new ReportColumn("Position", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("Total " + m.Name, CellFormat.Number));
            t.Columns.Add(new ReportColumn("Transactions", CellFormat.Integer));
            t.Columns.Add(new ReportColumn("% of total " + m.Name, CellFormat.Percent));
            int pos = 1;
            foreach (var x in ordered)
            {
                var row = new ReportRow();
                row.Cells.Add(Cell(x.g.Label));
                row.Cells.Add(Cell((double)pos++));
                row.Cells.Add(Cell(x.total, $"=SUMIFS({mR},{catR},\"=\"&{{L}})"));
                row.Cells.Add(Cell((double)x.g.Rows.Count, $"=COUNTIFS({catR},\"=\"&{{L}})"));
                row.Cells.Add(Cell(grand == 0 ? 0 : x.total / grand, $"=IFERROR({{C3}}/SUM({mR}),0)"));
                t.Rows.Add(row);
            }
            var tot = new ReportRow { IsTotal = true };
            tot.Cells.Add(Cell($"{(top ? "Top" : "Bottom")} {ordered.Count} total"));
            tot.Cells.Add(Blank());
            tot.Cells.Add(Cell(ordered.Sum(x => x.total), "=SUM({COL3})"));
            tot.Cells.Add(Cell((double)ordered.Sum(x => x.g.Rows.Count), "=SUM({COL4})"));
            tot.Cells.Add(Cell(grand == 0 ? 0 : ordered.Sum(x => x.total) / grand, "=SUM({COL5})"));
            t.Total = tot;
            return t;
        }

        // ---- Revenue and expense ------------------------------------------------------------------------------

        private static void RevenueExpenseReport(ReportDocument doc, ReportData d, ReportRequest req, CancellationToken ct)
        {
            bool typeMode = req.TypeColumn != null;
            ColumnProfile rev, exp = null, type = null;
            rev = d.Col(req.Measures[0]);
            if (typeMode) type = d.Col(req.TypeColumn);
            else exp = d.Col(req.Measures[1]);

            Func<IEnumerable<int>, double> Rev = rows => typeMode ? d.Sum(rev, rows.Where(r => d.Matches(type, r, req.IncomeValues))) : d.Sum(rev, rows);
            Func<IEnumerable<int>, double> Exp = rows => typeMode ? d.Sum(rev, rows.Where(r => d.Matches(type, r, req.ExpenseValues))) : d.Sum(exp, rows);
            bool expNegative = Exp(d.AllRows) < 0;
            string revLabel = typeMode ? "Income" : rev.Name, expLabel = typeMode ? "Expense" : exp.Name;

            string RevF(string extra) => typeMode
                ? $"=SUM(SUMIFS({d.Range(rev.Name)},{d.Range(type.Name)},{ReportData.ValuesCrit(req.IncomeValues)}{extra}))"
                : $"=SUMIFS({d.Range(rev.Name)}{extra})";
            string ExpF(string extra) => typeMode
                ? $"=SUM(SUMIFS({d.Range(rev.Name)},{d.Range(type.Name)},{ReportData.ValuesCrit(req.ExpenseValues)}{extra}))"
                : $"=SUMIFS({d.Range(exp.Name)}{extra})";
            string net = expNegative ? "={C2}+{C3}" : "={C2}-{C3}";

            ReportTable Make(string title, string firstHeader, CellFormat firstFormat)
            {
                var t = new ReportTable { Title = title };
                t.Columns.Add(new ReportColumn(firstHeader, firstFormat));
                t.Columns.Add(new ReportColumn(revLabel, CellFormat.Number));
                t.Columns.Add(new ReportColumn(expLabel, CellFormat.Number));
                t.Columns.Add(new ReportColumn("Net", CellFormat.Number) { SignColoured = true });
                t.Columns.Add(new ReportColumn("Margin %", CellFormat.Percent) { SignColoured = true });
                return t;
            }
            void AddRow(ReportTable t, object label, IEnumerable<int> rows, string extra)
            {
                var list = rows.ToList();
                double r = Rev(list), e = Exp(list), n = expNegative ? r + e : r - e;
                var row = new ReportRow();
                row.Cells.Add(Cell(label));
                row.Cells.Add(Cell(r, RevF(extra)));
                row.Cells.Add(Cell(e, ExpF(extra)));
                row.Cells.Add(Cell(n, net));
                row.Cells.Add(Cell(Ratio(n, r), "=IF({C2}=0,\"\",{C4}/{C2})"));
                t.Rows.Add(row);
            }
            void AddTotal(ReportTable t)
            {
                var tot = new ReportRow { IsTotal = true };
                double r = t.Rows.Sum(x => (double)x.Cells[1].Value), e = t.Rows.Sum(x => (double)x.Cells[2].Value), n = expNegative ? r + e : r - e;
                tot.Cells.Add(Cell("Total"));
                tot.Cells.Add(Cell(r, "=SUM({COL2})"));
                tot.Cells.Add(Cell(e, "=SUM({COL3})"));
                tot.Cells.Add(Cell(n, net));
                tot.Cells.Add(Cell(Ratio(n, r), "=IF({C2}=0,\"\",{C4}/{C2})"));
                t.Total = tot;
            }

            if (req.Date != null)
            {
                var date = d.Col(req.Date);
                string dR = d.Range(date.Name);
                var t = Make("Monthly income and expense", "Month", CellFormat.Month);
                var byMonth = d.AllRows.GroupBy(r => d.MonthKey(date, r)).ToDictionary(g => g.Key, g => g.ToList());
                foreach (int k in MonthsBetween(date))
                {
                    ct.ThrowIfCancellationRequested();
                    AddRow(t, ReportData.MonthStart(k).ToOADate(), byMonth.TryGetValue(k, out var rows) ? rows : new List<int>(), "," + ReportData.MonthCrit(dR, "{L}"));
                }
                AddTotal(t);
                doc.Tables.Add(t);
            }
            if (req.Category != null)
            {
                var cat = d.Col(req.Category);
                string catR = d.Range(cat.Name);
                var t = Make($"{cat.Name}-wise income and expense", cat.Name, CellFormat.Text);
                foreach (var g in d.Groups(cat).OrderByDescending(g => Rev(g.Rows)).Take(MaxGroups))
                    AddRow(t, g.IsBlank ? "(blank)" : g.Label, g.Rows, $",{catR},{ReportData.LabelCrit(g)}");
                AddTotal(t);
                doc.Tables.Add(t);
            }
            double tr = Rev(d.AllRows), te = Exp(d.AllRows), tn = expNegative ? tr + te : tr - te;
            doc.Kpis.Add(new ReportKpi(revLabel, tr, CellFormat.Number));
            doc.Kpis.Add(new ReportKpi(expLabel, te, CellFormat.Number));
            doc.Kpis.Add(new ReportKpi("Net", tn, CellFormat.Number));
            doc.Kpis.Add(new ReportKpi("Margin %", Ratio(tn, tr), CellFormat.Percent));
            if (typeMode) doc.Notes.Add($"Income = {type.Name} is {string.Join("/", req.IncomeValues)}; expense = {string.Join("/", req.ExpenseValues)}.");
        }
    }
}
