using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using ExcelAI.Core.Logging;
using ExcelAI.UI.ViewModels;
using Office = Microsoft.Office.Core;

namespace ExcelAI.AddIn.Ribbon
{
    /// <summary>Ribbon XML callbacks. Every button maps to a working feature of the task pane.</summary>
    [ComVisible(true)]
    public sealed class AssistantRibbon : Office.IRibbonExtensibility
    {
        private static readonly Dictionary<string, char> Glyphs = new Dictionary<string, char>
        {
            ["btnPane"] = '\uE8A0',
            ["btnHome"] = '\uE80F',
            ["btnChat"] = '\uE8BD',     // Message
            ["btnAnalyze"] = '\uE9D9',
            ["btnFormula"] = '\uE8EF',
            ["btnPivot"] = '\uE80A',
            ["btnRefresh"] = '\uE72C',
            ["btnReports"] = '\uE8A5',
            ["btnDashboard"] = '\uE9F9',
            ["btnClean"] = '\uE8D7',
            ["btnReconcile"] = '\uE8AB', // Switch
            ["btnSplit"] = '\uE8C6', // Cut
            ["btnAging"] = '\uE823', // Recent (clock)
            ["btnExtract"] = '\uE8D2', // Font / text
            ["btnBudget"] = '\uE9D2', // Area chart
            ["btnForecast"] = '\uE9D9', // Chart / trend
            ["btnFilter"] = '\uE71C', // Filter
            ["btnFormat"] = '\uE790', // Color
            ["btnPayroll"] = '\uE8C7', // Payment card
            ["btnEmail"] = '\uE715', // Mail
            ["btnPdf"] = '\uE8A5', // Document
            ["btnLookup"] = '\uE721', // Search
            ["btnCompare"] = '\uE8F1', // Library / stacks
            ["btnStock"] = '\uE7B8', // Package
            ["btnAudit"] = '\uE81C', // History
            ["btnSop"] = '\uE82D', // Dictionary / book
            ["btnAutomate"] = '\uE945',
            ["btnSettings"] = '\uE713'
        };

        private readonly Dictionary<string, Bitmap> _images = new Dictionary<string, Bitmap>();
        private Office.IRibbonUI _ribbon;

        internal TaskPaneManager Panes { get; set; }
        internal ILogger Log { get; set; } = NullLogger.Instance;

        public string GetCustomUI(string ribbonId)
        {
            using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("ExcelAI.AddIn.Ribbon.Ribbon.xml");
            using var reader = new StreamReader(stream);
            return reader.ReadToEnd();
        }

        public void OnLoad(Office.IRibbonUI ribbon) => _ribbon = ribbon;

        public void Invalidate()
        {
            try { _ribbon?.InvalidateControl("btnPane"); } catch (COMException) { }
        }

        public bool GetPanePressed(Office.IRibbonControl control) => Panes?.IsVisible ?? false;

        public void OnTogglePane(Office.IRibbonControl control, bool pressed) => Safe(() => Panes.SetVisible(pressed));

        public void OnNavigate(Office.IRibbonControl control) => Safe(() =>
        {
            if (Enum.TryParse(control.Tag, out Page page)) Panes.Show(page);
        });

        public void OnAnalyze(Office.IRibbonControl control) => Safe(() =>
        {
            Panes.Show(Page.Data);
            _ = Panes.Shell.Data.AnalyzeAsync(force: false, navigate: true);
        });

        public void OnRefreshPivots(Office.IRibbonControl control) => Safe(() =>
        {
            Panes.Show(Page.PivotTables);
            _ = Panes.Shell.PivotTables.RefreshAllAsync();
        });

        public Bitmap GetImage(Office.IRibbonControl control)
        {
            if (_images.TryGetValue(control.Id, out var cached)) return cached;
            var bmp = RenderGlyph(Glyphs.TryGetValue(control.Id, out var g) ? g : '\uE946');
            _images[control.Id] = bmp;
            return bmp;
        }

        /// <summary>Draws a Segoe Fluent/MDL2 glyph in the accent colour as a 32x32 ribbon icon.</summary>
        private static Bitmap RenderGlyph(char glyph)
        {
            var bmp = new Bitmap(32, 32, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.Transparent);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            using var font = CreateIconFont(22f);
            using var brush = new SolidBrush(Color.FromArgb(0x10, 0x7C, 0x41));
            using var format = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
            g.DrawString(glyph.ToString(), font, brush, new RectangleF(0, 1, 32, 32), format);
            return bmp;
        }

        private static Font CreateIconFont(float size)
        {
            foreach (var name in new[] { "Segoe Fluent Icons", "Segoe MDL2 Assets" })
            {
                try
                {
                    var f = new Font(name, size, FontStyle.Regular, GraphicsUnit.Pixel);
                    if (string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase)) return f;
                    f.Dispose();
                }
                catch (ArgumentException) { }
            }
            return new Font(FontFamily.GenericSansSerif, size * 0.7f, FontStyle.Bold, GraphicsUnit.Pixel);
        }

        private void Safe(Action action)
        {
            try { action(); }
            catch (Exception ex)
            {
                Log.Error("Ribbon action failed.", ex);
                System.Windows.Forms.MessageBox.Show("The Excel AI Assistant could not complete this action:\n\n" + ex.Message,
                    "Excel AI Assistant", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
            }
        }
    }
}
