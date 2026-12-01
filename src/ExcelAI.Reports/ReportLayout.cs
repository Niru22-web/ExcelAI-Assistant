using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Reports
{
    public enum BlockKind { Title, Subtitle, KpiLabels, KpiValues, TableTitle, TableNote, TableHeader, TableBody, TableTotal, Note }

    /// <summary>A rectangular block of cells to write in one COM call, with its styling hints.</summary>
    public sealed class LayoutBlock
    {
        public BlockKind Kind { get; set; }
        public int Row { get; set; }
        public int Column { get; set; }
        /// <summary>0-based [row, column] values or formula strings (formulas start with "=").</summary>
        public object[,] Content { get; set; }
        /// <summary>Number format per block column (index into Content's second dimension).</summary>
        public Dictionary<int, CellFormat> Formats { get; } = new Dictionary<int, CellFormat>();
        public List<int> SignColumns { get; } = new List<int>();
        public int Rows => Content.GetLength(0);
        public int Columns => Content.GetLength(1);
        public string Address => ExcelAddress.Range(Row, Column, Row + Rows - 1, Column + Columns - 1, absolute: false);
    }

    public sealed class ReportLayout
    {
        public List<LayoutBlock> Blocks { get; } = new List<LayoutBlock>();
        public int LastRow { get; set; }
        public int LastColumn { get; set; }

        public static string NumberFormat(CellFormat f) => f switch
        {
            CellFormat.Integer => "#,##0",
            CellFormat.Number => "#,##0.00",
            CellFormat.Percent => "0.0%",
            CellFormat.Month => "mmm-yyyy",
            CellFormat.Date => "dd-mmm-yyyy",
            _ => "General"
        };
    }

    /// <summary>
    /// Places a report on a sheet (title, KPI strip, tables stacked vertically) and resolves the
    /// formula tokens ({L}, {H}, {Cn}, {Pn}, {COLn}, {TOTn}) into A1 references.
    /// With live = false every cell gets its computed value instead of the formula.
    /// </summary>
    public static class ReportLayoutEngine
    {
        private static readonly Regex Token = new Regex(@"\{(L|H|C\d+|P\d+|COL\d+|TOT\d+)\}", RegexOptions.Compiled);

        public static ReportLayout Layout(ReportDocument doc, bool live, int startRow = 1, int startColumn = 1)
        {
            var layout = new ReportLayout();
            int row = startRow, col = startColumn, maxCol = col;

            layout.Blocks.Add(Single(BlockKind.Title, row++, col, doc.Title));
            layout.Blocks.Add(Single(BlockKind.Subtitle, row++, col,
                $"{doc.Subtitle}  |  Created {DateTime.Now.ToString("dd-MMM-yyyy HH:mm", CultureInfo.InvariantCulture)}  |  " +
                (live ? "Live formulas: values recalculate when the source data changes" : "Values only: a snapshot that does not change")));
            row++;

            if (doc.Kpis.Count > 0)
            {
                var labels = new object[1, doc.Kpis.Count];
                var values = new object[1, doc.Kpis.Count];
                var vb = new LayoutBlock { Kind = BlockKind.KpiValues, Row = row + 1, Column = col, Content = values };
                for (int i = 0; i < doc.Kpis.Count; i++)
                {
                    var k = doc.Kpis[i];
                    labels[0, i] = Text(k.Label);
                    values[0, i] = live && k.Formula != null ? k.Formula : Value(k.Value);
                    vb.Formats[i] = k.Format;
                }
                layout.Blocks.Add(new LayoutBlock { Kind = BlockKind.KpiLabels, Row = row, Column = col, Content = labels });
                layout.Blocks.Add(vb);
                maxCol = Math.Max(maxCol, col + doc.Kpis.Count - 1);
                row += 3;
            }

            foreach (var t in doc.Tables)
            {
                int n = t.Columns.Count;
                layout.Blocks.Add(Single(BlockKind.TableTitle, row++, col, t.Title));
                if (!string.IsNullOrEmpty(t.Note)) layout.Blocks.Add(Single(BlockKind.TableNote, row++, col, t.Note));

                int headerRow = row;
                var header = new object[1, n];
                var hb = new LayoutBlock { Kind = BlockKind.TableHeader, Row = headerRow, Column = col, Content = header };
                for (int c = 0; c < n; c++)
                {
                    var column = t.Columns[c];
                    header[0, c] = column.HeaderValue != null ? Value(column.HeaderValue) : Text(column.Header);
                    if (column.HeaderValue != null) hb.Formats[c] = column.HeaderFormat;
                }
                layout.Blocks.Add(hb);
                row++;

                int firstData = row, lastData = row + Math.Max(0, t.Rows.Count - 1);
                int totalRow = t.Total != null ? row + t.Rows.Count : -1;
                var ctx = new TokenContext { Col = col, HeaderRow = headerRow, FirstData = firstData, LastData = lastData, TotalRow = totalRow };

                if (t.Rows.Count > 0)
                {
                    var body = new object[t.Rows.Count, n];
                    for (int r = 0; r < t.Rows.Count; r++)
                        for (int c = 0; c < n; c++)
                            body[r, c] = CellContent(t.Rows[r].Cells[c], live, ctx, firstData + r, c);
                    var bb = new LayoutBlock { Kind = BlockKind.TableBody, Row = firstData, Column = col, Content = body };
                    ApplyColumnFormats(bb, t);
                    layout.Blocks.Add(bb);
                    row += t.Rows.Count;
                }
                if (t.Total != null)
                {
                    var tot = new object[1, n];
                    for (int c = 0; c < n; c++) tot[0, c] = CellContent(t.Total.Cells[c], live, ctx, totalRow, c);
                    var tb = new LayoutBlock { Kind = BlockKind.TableTotal, Row = totalRow, Column = col, Content = tot };
                    ApplyColumnFormats(tb, t);
                    layout.Blocks.Add(tb);
                    row++;
                }
                maxCol = Math.Max(maxCol, col + n - 1);
                row += 2;
            }

            foreach (var note in doc.Notes) layout.Blocks.Add(Single(BlockKind.Note, row++, col, note));
            layout.LastRow = row;
            layout.LastColumn = maxCol;
            return layout;
        }

        private static void ApplyColumnFormats(LayoutBlock b, ReportTable t)
        {
            for (int c = 0; c < t.Columns.Count; c++)
            {
                b.Formats[c] = t.Columns[c].Format;
                if (t.Columns[c].SignColoured) b.SignColumns.Add(c);
            }
        }

        private static LayoutBlock Single(BlockKind kind, int row, int col, string text) =>
            new LayoutBlock { Kind = kind, Row = row, Column = col, Content = new object[,] { { Text(text) } } };

        internal sealed class TokenContext
        {
            public int Col, HeaderRow, FirstData, LastData, TotalRow;
        }

        private static object CellContent(ReportCell cell, bool live, TokenContext ctx, int row, int column)
        {
            if (live && cell.Formula != null) return Resolve(cell.Formula, ctx, row, column);
            return Value(cell.Value);
        }

        internal static string Resolve(string formula, TokenContext ctx, int row, int cellColumn)
        {
            return Token.Replace(formula, m =>
            {
                string t = m.Groups[1].Value;
                if (t == "L") return ExcelAddress.ColumnLetter(ctx.Col) + row;
                if (t == "H") return ExcelAddress.ColumnLetter(ctx.Col + cellColumn) + "$" + ctx.HeaderRow;
                if (t.StartsWith("COL")) { int n = int.Parse(t.Substring(3)); string L = ExcelAddress.ColumnLetter(ctx.Col + n - 1); return $"${L}${ctx.FirstData}:${L}${ctx.LastData}"; }
                if (t.StartsWith("TOT")) { int n = int.Parse(t.Substring(3)); return "$" + ExcelAddress.ColumnLetter(ctx.Col + n - 1) + "$" + ctx.TotalRow; }
                if (t[0] == 'C') { int n = int.Parse(t.Substring(1)); return ExcelAddress.ColumnLetter(ctx.Col + n - 1) + row; }
                if (t[0] == 'P') { int n = int.Parse(t.Substring(1)); return ExcelAddress.ColumnLetter(ctx.Col + n - 1) + (row - 1); }
                return m.Value;
            });
        }

        /// <summary>Text that Excel would otherwise read as a formula or number gets an apostrophe prefix.</summary>
        private static object Text(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            char c = s[0];
            return c == '=' || c == '+' || c == '-' || c == '@' ? "'" + s : s;
        }

        private static object Value(object v) => v is string s ? Text(s) : v ?? string.Empty;    }
}
