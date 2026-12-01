using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    public sealed class PdfImportSpec
    {
        public string Path { get; set; }
        /// <summary>Pages to read, e.g. "1-3, 5"; empty = all.</summary>
        public string Pages { get; set; }
        /// <summary>Rows of a statement start with a date: lines without one are joined to the row above (wrapped narration) or left out (totals).</summary>
        public bool DateRowsOnly { get; set; } = true;
        /// <summary>Text lines without values are added to the row above (a narration over two lines).</summary>
        public bool JoinWrappedLines { get; set; } = true;
    }

    public sealed class PdfTable
    {
        public string FileName { get; set; }
        public int PageCount { get; set; }
        public List<string> Headers { get; } = new List<string>();
        /// <summary>Values: text, number, or a date serial in the date column.</summary>
        public List<object[]> Rows { get; } = new List<object[]>();
        public List<int> RowPages { get; } = new List<int>();
        public int DateColumn { get; set; } = -1;
        public HashSet<int> NumberColumns { get; } = new HashSet<int>();
        public bool HeaderFound { get; set; }
        public int LinesSkipped { get; set; }
        public List<string> Warnings { get; } = new List<string>();
    }
}
