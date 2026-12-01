using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>
    /// Audit trail: for workbooks where tracking is switched on, records every cell change (time, user, sheet, cell,
    /// old and new value or formula) in a very hidden sheet inside the workbook, so the history travels with the file.
    /// The old value comes from a copy of the selected cells taken before the edit. Entries are kept in memory and written
    /// when the workbook is saved (writing to a workbook clears Excel's Undo, so it is not done after every edit).
    /// </summary>
    internal sealed class AuditTracker
    {
        public const string LogSheet = "ExcelAI Audit Log";
        private const int MaxSnapshotCells = 20000, MaxLoggedCells = 2000;
        private static readonly string[] Headers = { "Time", "User", "Sheet", "Cell", "Old value", "New value", "Note" };
        private readonly Excel.Application _app;
        private readonly ILogger _log;
        private readonly Dictionary<string, bool> _tracked = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, List<AuditEntry>> _pending = new Dictionary<string, List<AuditEntry>>(StringComparer.OrdinalIgnoreCase);
        private string _snapBook, _snapSheet;
        private int _snapRow, _snapCol;
        private object[,] _snapshot;
        private readonly Excel.AppEvents_WorkbookBeforeSaveEventHandler _onSave;
        private readonly Excel.AppEvents_WorkbookOpenEventHandler _onOpen;

        public AuditTracker(Excel.Application app, ILogger log)
        {
            _app = app; _log = log;
            _onSave = OnBeforeSave;
            _onOpen = wb => { try { _tracked.Remove(wb.FullName); } catch (COMException) { } };
            _app.WorkbookBeforeSave += _onSave;
            _app.WorkbookOpen += _onOpen;
        }

        public void Detach()
        {
            try { _app.WorkbookBeforeSave -= _onSave; _app.WorkbookOpen -= _onOpen; } catch { }
        }

        private static string Key(Excel.Workbook wb) => wb.FullName;

        /// <summary>Tracking is on when the log sheet exists and says so (cell I1 = "on").</summary>
        public bool IsTracked(Excel.Workbook wb)
        {
            if (wb == null) return false;
            string key = Key(wb);
            if (_tracked.TryGetValue(key, out bool on)) return on;
            var ws = SheetLookup.Find(wb, LogSheet);
            on = false;
            if (ws != null)
            {
                try { on = string.Equals(Convert.ToString(((Excel.Range)ws.Cells[1, 9]).Value2, CultureInfo.InvariantCulture), "on", StringComparison.OrdinalIgnoreCase); }
                finally { Marshal.ReleaseComObject(ws); }
            }
            _tracked[key] = on;
            return on;
        }

        /// <summary>Remembers the selected cells' formulas/values before they are edited.</summary>
        public void OnSelection(object sh, Excel.Range target)
        {
            try
            {
                _snapshot = null;
                if (!(sh is Excel.Worksheet ws) || ws.Name == LogSheet) return;
                var wb = (Excel.Workbook)ws.Parent;
                if (!IsTracked(wb)) return;
                var area = target.Areas.Count == 1 ? target : (Excel.Range)target.Areas[1];
                long cells = area.CountLarge is double d ? (long)d : Convert.ToInt64(area.CountLarge, CultureInfo.InvariantCulture);
                if (cells > MaxSnapshotCells) return;
                _snapshot = Formulas(area);
                _snapBook = Key(wb); _snapSheet = ws.Name; _snapRow = area.Row; _snapCol = area.Column;
            }
            catch (COMException ex) { _log.Debug("Audit snapshot: " + ex.Message); }
        }

        private static object[,] Formulas(Excel.Range r)
        {
            var f = r.Formula;
            if (f is object[,] a) return a;
            var one = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
            one[1, 1] = f;
            return one;
        }

        private object Old(string book, string sheet, int row, int col)
        {
            if (_snapshot == null || book != _snapBook || sheet != _snapSheet) return null;
            int r = row - _snapRow + 1, c = col - _snapCol + 1;
            return r >= 1 && c >= 1 && r <= _snapshot.GetUpperBound(0) && c <= _snapshot.GetUpperBound(1) ? _snapshot[r, c] : null;
        }

        private bool Known(string book, string sheet, int row, int col)
        {
            if (_snapshot == null || book != _snapBook || sheet != _snapSheet) return false;
            int r = row - _snapRow + 1, c = col - _snapCol + 1;
            return r >= 1 && c >= 1 && r <= _snapshot.GetUpperBound(0) && c <= _snapshot.GetUpperBound(1);
        }

        private string UserName()
        {
            string office = null;
            try { office = _app.UserName; } catch (COMException) { }
            string windows = Environment.UserName;
            return string.IsNullOrWhiteSpace(office) || string.Equals(office, windows, StringComparison.OrdinalIgnoreCase) ? windows : $"{office} ({windows})";
        }

        /// <summary>Records the changed cells (old value from the snapshot, new value or formula now).</summary>
        public void OnChange(object sh, Excel.Range target)
        {
            try
            {
                if (!(sh is Excel.Worksheet ws) || ws.Name == LogSheet) return;
                var wb = (Excel.Workbook)ws.Parent;
                if (!IsTracked(wb)) return;
                string book = Key(wb), sheet = ws.Name, user = UserName();
                var now = DateTime.Now;
                if (!_pending.TryGetValue(book, out var list)) _pending[book] = list = new List<AuditEntry>();
                foreach (Excel.Range area in target.Areas)
                {
                    long cells = area.CountLarge is double d ? (long)d : Convert.ToInt64(area.CountLarge, CultureInfo.InvariantCulture);
                    if (cells > MaxLoggedCells)
                    {
                        list.Add(new AuditEntry { Time = now, User = user, Sheet = sheet, Cell = area.Address[false, false], Note = $"{cells:N0} cells changed at once (rows or columns inserted, deleted, cleared or pasted); values not listed" });
                        continue;
                    }
                    var after = Formulas(area);
                    for (int r = 1; r <= after.GetUpperBound(0); r++)
                        for (int c = 1; c <= after.GetUpperBound(1); c++)
                        {
                            int row = area.Row + r - 1, col = area.Column + c - 1;
                            bool known = Known(book, sheet, row, col);
                            string oldText = known ? Text(Old(book, sheet, row, col)) : null;
                            string newText = Text(after[r, c]);
                            if (known && oldText == newText) continue;
                            list.Add(new AuditEntry
                            {
                                Time = now, User = user, Sheet = sheet, Cell = ExcelAddress.ColumnLetter(col) + row.ToString(CultureInfo.InvariantCulture),
                                OldValue = oldText, NewValue = newText, Note = known ? null : "old value not known (cell was not selected before the change)"
                            });
                        }
                }
                // The edited cells now hold the new values: refresh the snapshot so the next edit has the right "old" value.
                if (_snapshot != null && book == _snapBook && sheet == _snapSheet)
                {
                    var sel = _app.Selection as Excel.Range;
                    if (sel != null) OnSelection(sh, sel);
                }
                if (list.Count >= 5000) Flush(wb);
            }
            catch (COMException ex) { _log.Debug("Audit change: " + ex.Message); }
        }

        private static string Text(object v) => v switch
        {
            null => string.Empty,
            double d => d.ToString("R", CultureInfo.InvariantCulture),
            bool b => b ? "TRUE" : "FALSE",
            _ => Convert.ToString(v, CultureInfo.InvariantCulture)
        };

        private void OnBeforeSave(Excel.Workbook wb, bool saveAsUi, ref bool cancel)
        {
            try { if (IsTracked(wb)) Flush(wb); }
            catch (Exception ex) { _log.Warn("Audit log could not be written before saving.", ex); }
        }

        public int PendingCount(Excel.Workbook wb) => wb != null && _pending.TryGetValue(Key(wb), out var l) ? l.Count : 0;

        /// <summary>Writes the entries kept in memory to the log sheet (without raising change events).</summary>
        public void Flush(Excel.Workbook wb)
        {
            if (!_pending.TryGetValue(Key(wb), out var list) || list.Count == 0) return;
            using var com = new ComScope();
            var ws = SheetLookup.Find(wb, LogSheet) ?? throw new UserFacingException("The audit log sheet is missing; switch tracking on again.");
            com.Track(ws);
            bool events = _app.EnableEvents;
            _app.EnableEvents = false;
            try
            {
                int next = LastRow(ws) + 1;
                var data = new object[list.Count, Headers.Length];
                for (int i = 0; i < list.Count; i++)
                {
                    var e = list[i];
                    data[i, 0] = e.Time.ToOADate(); data[i, 1] = e.User; data[i, 2] = e.Sheet; data[i, 3] = e.Cell;
                    data[i, 4] = "'" + e.OldValue; data[i, 5] = "'" + e.NewValue; data[i, 6] = e.Note;
                }
                var range = com.Track(ws.Range[ExcelAddress.Range(next, 1, next + list.Count - 1, Headers.Length)]);
                com.Track(ws.Range[ExcelAddress.Range(next, 1, next + list.Count - 1, 1)]).NumberFormat = "dd-mmm-yyyy hh:mm:ss";
                range.Value2 = data;
                list.Clear();
            }
            finally { _app.EnableEvents = events; }
        }

        private static int LastRow(Excel.Worksheet ws)
        {
            var cell = (Excel.Range)ws.Cells[ws.Rows.Count, 1];
            try { var end = cell.End[Excel.XlDirection.xlUp]; try { return end.Row; } finally { Marshal.ReleaseComObject(end); } }
            finally { Marshal.ReleaseComObject(cell); }
        }

        /// <summary>Switches tracking on (creating the very hidden log sheet) or off (the log is kept).</summary>
        public OperationResult SetTracking(Excel.Workbook wb, bool on)
        {
            if (wb == null) return OperationResult.Fail("Open a workbook first.");
            using var com = new ComScope();
            var ws = SheetLookup.Find(wb, LogSheet);
            bool events = _app.EnableEvents;
            _app.EnableEvents = false;
            try
            {
                if (ws == null)
                {
                    if (!on) return OperationResult.Ok("Tracking is off.");
                    if (wb.ProtectStructure) return OperationResult.Fail("The workbook structure is protected, so the audit log sheet cannot be added.");
                    var sheets = com.Track(wb.Worksheets);
                    var active = _app.ActiveSheet;
                    ws = (Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count]));
                    ws.Name = LogSheet;
                    var head = new object[1, Headers.Length];
                    for (int c = 0; c < Headers.Length; c++) head[0, c] = Headers[c];
                    com.Track(ws.Range[ExcelAddress.Range(1, 1, 1, Headers.Length)]).Value2 = head;
                    ws.Visible = Excel.XlSheetVisibility.xlSheetVeryHidden;
                    try { ((Excel._Worksheet)active)?.Activate(); } catch (COMException) { }
                    if (active != null) Marshal.ReleaseComObject(active);
                }
                com.Track(ws);
                if (!on) Flush(wb);
                ((Excel.Range)ws.Cells[1, 9]).Value2 = on ? "on" : "off";
                _tracked[Key(wb)] = on;
                if (on) { var sel = _app.Selection as Excel.Range; if (sel != null) OnSelection(_app.ActiveSheet, sel); }
                return OperationResult.Ok(on
                    ? $"Tracking changes in {wb.Name}. Each change is recorded with time, user, cell, old and new value; the log is kept in the workbook (hidden) and written when you save."
                    : $"Tracking is off for {wb.Name}. The log recorded so far is kept.");
            }
            finally { _app.EnableEvents = events; }
        }

        public AuditStatus Status(Excel.Workbook wb, int max)
        {
            var s = new AuditStatus { HasWorkbook = wb != null };
            if (wb == null) return s;
            s.Workbook = wb.Name;
            s.Tracking = IsTracked(wb);
            s.Pending = PendingCount(wb);
            var all = ReadAll(wb);
            if (_pending.TryGetValue(Key(wb), out var pend)) all.AddRange(pend);
            s.Total = all.Count;
            s.Entries.AddRange(all.OrderByDescending(e => e.Time).Take(max));
            return s;
        }

        public List<AuditEntry> ReadAll(Excel.Workbook wb)
        {
            var list = new List<AuditEntry>();
            using var com = new ComScope();
            var ws = SheetLookup.Find(wb, LogSheet);
            if (ws == null) return list;
            com.Track(ws);
            int last = LastRow(ws);
            if (last < 2) return list;
            var v = com.Track(ws.Range[ExcelAddress.Range(2, 1, last, Headers.Length)]).Value2 as object[,];
            if (v == null) return list;
            for (int r = 1; r <= v.GetUpperBound(0); r++)
                list.Add(new AuditEntry
                {
                    Time = v[r, 1] is double t ? DateTime.FromOADate(t) : DateTime.MinValue, User = Convert.ToString(v[r, 2], CultureInfo.InvariantCulture),
                    Sheet = Convert.ToString(v[r, 3], CultureInfo.InvariantCulture), Cell = Convert.ToString(v[r, 4], CultureInfo.InvariantCulture),
                    OldValue = Convert.ToString(v[r, 5], CultureInfo.InvariantCulture), NewValue = Convert.ToString(v[r, 6], CultureInfo.InvariantCulture), Note = Convert.ToString(v[r, 7], CultureInfo.InvariantCulture)
                });
            return list;
        }

        /// <summary>Copies the log (newest first) to a visible sheet as an Excel Table.</summary>
        public OperationResult Report(Excel.Workbook wb)
        {
            if (wb == null) return OperationResult.Fail("Open a workbook first.");
            if (IsTracked(wb)) Flush(wb);
            var all = ReadAll(wb).OrderByDescending(e => e.Time).ToList();
            if (all.Count == 0) return OperationResult.Fail("The audit log is empty.");
            using var com = new ComScope();
            bool events = _app.EnableEvents;
            _app.EnableEvents = false;
            try
            {
                var sheets = com.Track(wb.Worksheets);
                var ws = com.Track((Excel.Worksheet)sheets.Add(After: com.Track((Excel.Worksheet)sheets[sheets.Count])));
                ws.Name = SheetNames.Unique(wb, "Audit report");
                var data = new object[all.Count + 1, Headers.Length];
                for (int c = 0; c < Headers.Length; c++) data[0, c] = Headers[c];
                for (int i = 0; i < all.Count; i++)
                {
                    var e = all[i];
                    data[i + 1, 0] = e.Time.ToOADate(); data[i + 1, 1] = e.User; data[i + 1, 2] = e.Sheet; data[i + 1, 3] = e.Cell;
                    data[i + 1, 4] = string.IsNullOrEmpty(e.OldValue) ? null : "'" + e.OldValue; data[i + 1, 5] = string.IsNullOrEmpty(e.NewValue) ? null : "'" + e.NewValue; data[i + 1, 6] = e.Note;
                }
                com.Track(ws.Range[ExcelAddress.Range(2, 1, all.Count + 1, 1)]).NumberFormat = "dd-mmm-yyyy hh:mm:ss";
                com.Track(ws.Range[ExcelAddress.Range(1, 1, all.Count + 1, Headers.Length)]).Value2 = data;
                var lo = com.Track(ws.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, com.Track(ws.Range[ExcelAddress.Range(1, 1, all.Count + 1, Headers.Length)]), Type.Missing, Excel.XlYesNoGuess.xlYes));
                try { lo.TableStyle = "TableStyleLight8"; } catch (COMException) { }
                com.Track(com.Track(ws.UsedRange).Columns).AutoFit();
                ws.Activate();
                return OperationResult.Ok($"Created \"{ws.Name}\" with {all.Count:N0} change(s), newest first. Filter by user, sheet or cell.", ws.Name, "A1");
            }
            finally { _app.EnableEvents = events; }
        }

        /// <summary>Deletes all entries (the user confirmed); tracking stays as it is.</summary>
        public OperationResult Clear(Excel.Workbook wb)
        {
            if (wb == null) return OperationResult.Fail("Open a workbook first.");
            if (_pending.TryGetValue(Key(wb), out var list)) list.Clear();
            using var com = new ComScope();
            var ws = SheetLookup.Find(wb, LogSheet);
            if (ws == null) return OperationResult.Ok("There is no audit log.");
            com.Track(ws);
            int last = LastRow(ws);
            bool events = _app.EnableEvents;
            _app.EnableEvents = false;
            try { if (last >= 2) com.Track(com.Track(ws.Range[ExcelAddress.Range(2, 1, last, Headers.Length)]).EntireRow).Delete(); }
            finally { _app.EnableEvents = events; }
            return OperationResult.Ok($"Cleared {Math.Max(0, last - 1):N0} audit entr(ies) of {wb.Name}.");
        }
    }
}
