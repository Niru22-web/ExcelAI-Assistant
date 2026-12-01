using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using ExcelAI.Core.Logging;
using ExcelAI.UI.ViewModels;
using ExcelAI.UI.Views;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn
{
    /// <summary>WinForms host for the WPF task pane content.</summary>
    [ComVisible(true)]
    public sealed class TaskPaneHost : UserControl
    {
        public TaskPaneHost(ShellViewModel shell)
        {
            BackColor = System.Drawing.Color.FromArgb(0xF4, 0xF5, 0xF7);
            var host = new ElementHost { Dock = DockStyle.Fill, Child = new MainView { DataContext = shell } };
            Controls.Add(host);
        }
    }

    /// <summary>
    /// Excel 2013+ uses one window per workbook, so each window gets its own task pane.
    /// All panes share the same view model, so the analysis follows the user between windows.
    /// </summary>
    internal sealed class TaskPaneManager
    {
        private const string Title = "Excel AI Assistant";
        private const int DefaultWidth = 430;
        private readonly ThisAddIn _addIn;
        private readonly ILogger _log;
        private readonly Dictionary<int, Microsoft.Office.Tools.CustomTaskPane> _panes = new Dictionary<int, Microsoft.Office.Tools.CustomTaskPane>();

        public TaskPaneManager(ThisAddIn addIn, ShellViewModel shell, ILogger log)
        {
            _addIn = addIn;
            Shell = shell;
            _log = log;
        }

        public ShellViewModel Shell { get; }
        public event EventHandler VisibilityChanged;

        public bool IsVisible
        {
            get
            {
                var pane = Find(createIfMissing: false);
                return pane != null && pane.Visible;
            }
        }

        public void SetVisible(bool visible)
        {
            var pane = Find(createIfMissing: visible);
            if (pane != null) pane.Visible = visible;
        }

        public void Show(Page page)
        {
            Shell.Navigate(page);
            SetVisible(true);
        }

        private Microsoft.Office.Tools.CustomTaskPane Find(bool createIfMissing)
        {
            RemoveClosedWindows();
            Excel.Window window = null;
            try { window = _addIn.Application.ActiveWindow; } catch (COMException) { }
            int key = window == null ? 0 : window.Hwnd;
            if (_panes.TryGetValue(key, out var existing)) return existing;
            if (!createIfMissing) return null;

            var control = new TaskPaneHost(Shell);
            var pane = window == null
                ? _addIn.CustomTaskPanes.Add(control, Title)
                : _addIn.CustomTaskPanes.Add(control, Title, window);
            pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight;
            pane.Width = DefaultWidth;
            pane.VisibleChanged += (s, e) => VisibilityChanged?.Invoke(this, EventArgs.Empty);
            _panes[key] = pane;
            _log.Debug($"Task pane created for window {key}.");
            return pane;
        }

        /// <summary>Drops panes whose workbook window has been closed (accessing their Window throws).</summary>
        private void RemoveClosedWindows()
        {
            foreach (var kv in _panes.ToList())
            {
                bool alive;
                try { alive = kv.Key == 0 || kv.Value.Window != null; }
                catch (Exception) { alive = false; }
                if (alive) continue;
                try { _addIn.CustomTaskPanes.Remove(kv.Value); } catch (Exception) { }
                _panes.Remove(kv.Key);
            }
        }
    }
}
