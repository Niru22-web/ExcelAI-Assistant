using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace ExcelAI.Core.Logging
{
    public enum LogLevel { Debug, Info, Warning, Error }

    public interface ILogger
    {
        void Log(LogLevel level, string message, Exception exception = null);
    }

    public static class LoggerExtensions
    {
        public static void Debug(this ILogger log, string message) => log.Log(LogLevel.Debug, message);
        public static void Info(this ILogger log, string message) => log.Log(LogLevel.Info, message);
        public static void Warn(this ILogger log, string message, Exception ex = null) => log.Log(LogLevel.Warning, message, ex);
        public static void Error(this ILogger log, string message, Exception ex = null) => log.Log(LogLevel.Error, message, ex);
    }

    public sealed class NullLogger : ILogger
    {
        public static readonly NullLogger Instance = new NullLogger();
        public void Log(LogLevel level, string message, Exception exception = null) { }
    }

    /// <summary>
    /// Thread-safe daily rolling file logger. Never throws: logging failures must not break Excel.
    /// Workbook cell values are never logged, only operation metadata.
    /// </summary>
    public sealed class FileLogger : ILogger
    {
        private readonly object _gate = new object();
        private readonly string _directory;
        private readonly LogLevel _minimum;

        public FileLogger(string directory, LogLevel minimum = LogLevel.Info)
        {
            _directory = directory;
            _minimum = minimum;
            try { Directory.CreateDirectory(directory); } catch { /* best effort */ }
            PurgeOldFiles(TimeSpan.FromDays(14));
        }

        public string LogDirectory => _directory;

        public void Log(LogLevel level, string message, Exception exception = null)
        {
            if (level < _minimum) return;
            var sb = new StringBuilder();
            sb.Append(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture))
              .Append(" [").Append(level.ToString().ToUpperInvariant()).Append("] ")
              .Append(message);
            if (exception != null) sb.AppendLine().Append(exception);
            sb.AppendLine();
            var path = Path.Combine(_directory, "excelai-" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".log");
            lock (_gate)
            {
                try { File.AppendAllText(path, sb.ToString(), Encoding.UTF8); } catch { /* best effort */ }
            }
        }

        private void PurgeOldFiles(TimeSpan maxAge)
        {
            try
            {
                foreach (var file in Directory.GetFiles(_directory, "excelai-*.log"))
                    if (DateTime.Now - File.GetLastWriteTime(file) > maxAge) File.Delete(file);
            }
            catch { /* best effort */ }
        }
    }
}
