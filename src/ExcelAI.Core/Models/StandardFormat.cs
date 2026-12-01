using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    /// <summary>The house style applied to many sheets or files at once.</summary>
    public sealed class StandardFormat
    {
        public bool HeaderStyle { get; set; } = true;
        /// <summary>Header fill colour (Excel BGR); -1 = no fill.</summary>
        public int HeaderFill { get; set; } = 0x417C10;
        public int HeaderFontColor { get; set; } = 0xFFFFFF;
        public bool WrapHeader { get; set; } = true;
        /// <summary>Font for the whole table; null = keep.</summary>
        public string FontName { get; set; } = "Calibri";
        /// <summary>0 = keep.</summary>
        public double FontSize { get; set; } = 10;
        public bool NumberFormats { get; set; } = true;
        public string AmountFormat { get; set; } = "#,##0.00";
        public string CountFormat { get; set; } = "#,##0";
        public string DateFormat { get; set; } = "dd-mmm-yyyy";
        public bool Borders { get; set; } = true;
        public BorderOption BorderStyle { get; set; } = BorderOption.All;
        public bool AutoWidth { get; set; } = true;
        public double MaxWidth { get; set; } = 50;
        public bool FreezeHeader { get; set; } = true;
        public bool AutoFilter { get; set; } = true;
        public bool HideGridlines { get; set; }
    }

    /// <summary>What a column holds, which decides its number format.</summary>
    public enum ColumnKind { Text, Id, Amount, Count, Percent, Date }

    public sealed class SheetFormatLine
    {
        public string Workbook { get; set; }
        public string Sheet { get; set; }
        public string Range { get; set; }
        public int Amounts { get; set; }
        public int Dates { get; set; }
        public bool Ok { get; set; }
        public string Note { get; set; }
    }
}
