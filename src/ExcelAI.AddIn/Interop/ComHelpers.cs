using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAI.AddIn.Interop
{
    /// <summary>Tracks COM objects created during an operation and releases them in reverse order.</summary>
    internal sealed class ComScope : IDisposable
    {
        private readonly List<object> _objects = new List<object>();

        public T Track<T>(T comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject)) _objects.Add(comObject);
            return comObject;
        }

        public void Dispose()
        {
            for (int i = _objects.Count - 1; i >= 0; i--)
            {
                try { Marshal.ReleaseComObject(_objects[i]); } catch { /* already released */ }
            }
            _objects.Clear();
        }
    }

    /// <summary>
    /// Turns off screen updating and events for the duration of a write operation and restores the
    /// user's original settings afterwards, even when the operation fails.
    /// </summary>
    internal sealed class ExcelStateScope : IDisposable
    {
        private readonly Excel.Application _app;
        private readonly bool _screenUpdating;
        private readonly bool _enableEvents;
        private readonly bool _displayAlerts;
        private readonly object _cursor;

        public ExcelStateScope(Excel.Application app, bool suppressAlerts = false)
        {
            _app = app;
            _screenUpdating = app.ScreenUpdating;
            _enableEvents = app.EnableEvents;
            _displayAlerts = app.DisplayAlerts;
            _cursor = app.Cursor;
            app.ScreenUpdating = false;
            app.EnableEvents = false;
            app.Cursor = Excel.XlMousePointer.xlWait;
            if (suppressAlerts) app.DisplayAlerts = false;
        }

        public void Dispose()
        {
            try { _app.ScreenUpdating = _screenUpdating; } catch { }
            try { _app.EnableEvents = _enableEvents; } catch { }
            try { _app.DisplayAlerts = _displayAlerts; } catch { }
            try { _app.Cursor = (Excel.XlMousePointer)_cursor; } catch { }
        }
    }

    internal static class ExcelErrors
    {
        private const int Base = unchecked((int)0x800A0000);

        /// <summary>Converts a CVErr Int32 (as returned by Range.Value2) to its display text.</summary>
        public static string ToText(int code)
        {
            switch (code - Base)
            {
                case 2000: return "#NULL!";
                case 2007: return "#DIV/0!";
                case 2015: return "#VALUE!";
                case 2023: return "#REF!";
                case 2029: return "#NAME?";
                case 2036: return "#NUM!";
                case 2042: return "#N/A";
                case 2043: return "#GETTING_DATA";
                case 2045: return "#SPILL!";
                case 2046: return "#CONNECT!";
                case 2047: return "#BLOCKED!";
                case 2048: return "#UNKNOWN!";
                case 2049: return "#FIELD!";
                case 2050: return "#CALC!";
                default: return "#ERROR";
            }
        }

        public static bool IsError(object value) => value is int;
    }

    internal static class LateBound
    {
        /// <summary>Reads a property that may not exist in the PIA version we compile against (e.g. Range.Formula2).</summary>
        public static bool TryGet(object target, string property, out object value)
        {
            try
            {
                value = target.GetType().InvokeMember(property, BindingFlags.GetProperty, null, target, null);
                return true;
            }
            catch (Exception ex) when (ex is MissingMethodException || ex is TargetInvocationException || ex is COMException)
            {
                value = null;
                return false;
            }
        }

        public static bool TrySet(object target, string property, object value)
        {
            try
            {
                target.GetType().InvokeMember(property, BindingFlags.SetProperty, null, target, new[] { value });
                return true;
            }
            catch (Exception ex) when (ex is MissingMethodException || ex is TargetInvocationException && IsMissingMember(ex.InnerException))
            {
                return false;
            }
        }

        private static bool IsMissingMember(Exception ex) =>
            ex is COMException c && (c.HResult == unchecked((int)0x80020006) /* DISP_E_UNKNOWNNAME */ || c.HResult == unchecked((int)0x80020003) /* DISP_E_MEMBERNOTFOUND */);
    }
}
