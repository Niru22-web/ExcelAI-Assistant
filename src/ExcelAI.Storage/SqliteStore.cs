using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;

namespace ExcelAI.Storage
{
    /// <summary>
    /// Owns the SQLite file: creates it, applies embedded schema scripts (tracked with PRAGMA user_version)
    /// and hands out short-lived connections. Thread-safe.
    /// </summary>
    public sealed class SqliteDatabase
    {
        public const int SchemaVersion = 1;
        private readonly string _connectionString;
        private readonly ILogger _log;

        public SqliteDatabase(string path, ILogger log = null)
        {
            Path = path ?? throw new ArgumentNullException(nameof(path));
            _log = log ?? NullLogger.Instance;
            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(path));
            _connectionString = new SQLiteConnectionStringBuilder
            {
                DataSource = path,
                JournalMode = SQLiteJournalModeEnum.Wal,
                SyncMode = SynchronizationModes.Normal,
                BusyTimeout = 3000,
                ForeignKeys = true
            }.ToString();
            Migrate();
        }

        public string Path { get; }

        public SQLiteConnection Open()
        {
            var c = new SQLiteConnection(_connectionString);
            c.Open();
            return c;
        }

        private void Migrate()
        {
            using var c = Open();
            long version;
            using (var cmd = new SQLiteCommand("PRAGMA user_version;", c)) version = (long)cmd.ExecuteScalar();
            for (int v = (int)version + 1; v <= SchemaVersion; v++)
            {
                using var tx = c.BeginTransaction();
                using (var cmd = new SQLiteCommand(ReadScript($"schema_v{v}.sql"), c, tx)) cmd.ExecuteNonQuery();
                using (var cmd = new SQLiteCommand($"PRAGMA user_version = {v};", c, tx)) cmd.ExecuteNonQuery();
                tx.Commit();
                _log.Info($"Database schema upgraded to version {v} at {Path}.");
            }
        }

        private static string ReadScript(string name)
        {
            var asm = typeof(SqliteDatabase).Assembly;
            var res = asm.GetManifestResourceNames().First(n => n.EndsWith(name, StringComparison.OrdinalIgnoreCase));
            using var s = asm.GetManifestResourceStream(res);
            using var r = new StreamReader(s);
            return r.ReadToEnd();
        }

        internal static string Now() => DateTime.Now.ToString("o", CultureInfo.InvariantCulture);
        internal static DateTime ParseTs(string s) => DateTime.Parse(s, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind);
    }

    public sealed class SqliteSettingsStore : ISettingsStore
    {
        private readonly SqliteDatabase _db;
        private readonly Dictionary<string, string> _cache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly object _gate = new object();

        public SqliteSettingsStore(SqliteDatabase db)
        {
            _db = db;
            using var c = _db.Open();
            using var cmd = new SQLiteCommand("SELECT key, value FROM settings", c);
            using var r = cmd.ExecuteReader();
            while (r.Read()) _cache[r.GetString(0)] = r.IsDBNull(1) ? null : r.GetString(1);
        }

        public string Get(string key, string defaultValue = null)
        {
            lock (_gate) return _cache.TryGetValue(key, out var v) && v != null ? v : defaultValue;
        }

        public void Set(string key, string value)
        {
            using (var c = _db.Open())
            using (var cmd = new SQLiteCommand("INSERT INTO settings(key, value, updated_at) VALUES(@k, @v, @t) ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at", c))
            {
                cmd.Parameters.AddWithValue("@k", key);
                cmd.Parameters.AddWithValue("@v", (object)value ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@t", SqliteDatabase.Now());
                cmd.ExecuteNonQuery();
            }
            lock (_gate) _cache[key] = value;
        }

        public IReadOnlyDictionary<string, string> GetAll(string prefix)
        {
            lock (_gate)
                return _cache.Where(kv => kv.Key.StartsWith(prefix ?? string.Empty, StringComparison.OrdinalIgnoreCase))
                             .ToDictionary(kv => kv.Key, kv => kv.Value, StringComparer.OrdinalIgnoreCase);
        }
    }

    public sealed class SqliteHistoryStore : IHistoryStore
    {
        private const int MaxRows = 2000;
        private readonly SqliteDatabase _db;

        public SqliteHistoryStore(SqliteDatabase db) => _db = db;

        public void Add(HistoryEntry e)
        {
            using var c = _db.Open();
            using (var cmd = new SQLiteCommand("INSERT INTO history(ts, kind, title, detail, workbook, sheet, success) VALUES(@ts,@k,@t,@d,@w,@s,@ok)", c))
            {
                cmd.Parameters.AddWithValue("@ts", (e.Timestamp == default ? DateTime.Now : e.Timestamp).ToString("o", CultureInfo.InvariantCulture));
                cmd.Parameters.AddWithValue("@k", e.Kind ?? "general");
                cmd.Parameters.AddWithValue("@t", e.Title ?? string.Empty);
                cmd.Parameters.AddWithValue("@d", (object)e.Detail ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@w", (object)e.Workbook ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@s", (object)e.Sheet ?? DBNull.Value);
                cmd.Parameters.AddWithValue("@ok", e.Success ? 1 : 0);
                cmd.ExecuteNonQuery();
            }
            using (var trim = new SQLiteCommand($"DELETE FROM history WHERE id NOT IN (SELECT id FROM history ORDER BY id DESC LIMIT {MaxRows})", c))
                trim.ExecuteNonQuery();
        }

        public IReadOnlyList<HistoryEntry> GetRecent(int count, string kind = null)
        {
            var list = new List<HistoryEntry>();
            using var c = _db.Open();
            using var cmd = new SQLiteCommand(
                "SELECT id, ts, kind, title, detail, workbook, sheet, success FROM history " +
                (kind == null ? string.Empty : "WHERE kind = @k ") + "ORDER BY id DESC LIMIT @n", c);
            if (kind != null) cmd.Parameters.AddWithValue("@k", kind);
            cmd.Parameters.AddWithValue("@n", Math.Max(1, count));
            using var r = cmd.ExecuteReader();
            while (r.Read())
                list.Add(new HistoryEntry
                {
                    Id = r.GetInt64(0),
                    Timestamp = SqliteDatabase.ParseTs(r.GetString(1)),
                    Kind = r.GetString(2),
                    Title = r.GetString(3),
                    Detail = r.IsDBNull(4) ? null : r.GetString(4),
                    Workbook = r.IsDBNull(5) ? null : r.GetString(5),
                    Sheet = r.IsDBNull(6) ? null : r.GetString(6),
                    Success = r.GetInt64(7) != 0
                });
            return list;
        }

        public void Clear()
        {
            using var c = _db.Open();
            using var cmd = new SQLiteCommand("DELETE FROM history", c);
            cmd.ExecuteNonQuery();
        }
    }

    public sealed class SqliteFormulaLibraryStore : IFormulaLibraryStore
    {
        private readonly SqliteDatabase _db;

        public SqliteFormulaLibraryStore(SqliteDatabase db) => _db = db;

        /// <summary>Inserts or refreshes the built-in functions. User-added rows are left untouched.</summary>
        public void SeedBuiltIn(IEnumerable<FunctionInfo> functions, string libraryVersion, ISettingsStore settings)
        {
            const string key = "formulaLibrary.version";
            if (settings != null && settings.Get(key) == libraryVersion) return;
            using var c = _db.Open();
            using var tx = c.BeginTransaction();
            using (var del = new SQLiteCommand("DELETE FROM formula_library WHERE source = 'builtin'", c, tx)) del.ExecuteNonQuery();
            using (var cmd = new SQLiteCommand(
                "INSERT OR REPLACE INTO formula_library(name, category, min_level, volatile, arguments, description, example, source) " +
                "VALUES(@n,@c,@l,@v,@a,@d,@e,'builtin')", c, tx))
            {
                var pn = cmd.Parameters.Add("@n", System.Data.DbType.String);
                var pc = cmd.Parameters.Add("@c", System.Data.DbType.String);
                var pl = cmd.Parameters.Add("@l", System.Data.DbType.Int32);
                var pv = cmd.Parameters.Add("@v", System.Data.DbType.Int32);
                var pa = cmd.Parameters.Add("@a", System.Data.DbType.String);
                var pd = cmd.Parameters.Add("@d", System.Data.DbType.String);
                var pe = cmd.Parameters.Add("@e", System.Data.DbType.String);
                foreach (var f in functions)
                {
                    pn.Value = f.Name; pc.Value = f.Category; pl.Value = (int)f.MinLevel; pv.Value = f.Volatile ? 1 : 0;
                    pa.Value = f.Arguments ?? string.Empty; pd.Value = f.Description; pe.Value = (object)f.Example ?? DBNull.Value;
                    cmd.ExecuteNonQuery();
                }
            }
            tx.Commit();
            settings?.Set(key, libraryVersion);
        }

        public IReadOnlyList<FunctionInfo> GetFunctions()
        {
            var list = new List<FunctionInfo>();
            using var c = _db.Open();
            using var cmd = new SQLiteCommand("SELECT name, category, min_level, volatile, arguments, description, example FROM formula_library ORDER BY name", c);
            using var r = cmd.ExecuteReader();
            while (r.Read())
                list.Add(new FunctionInfo
                {
                    Name = r.GetString(0),
                    Category = r.GetString(1),
                    MinLevel = (ExcelVersionLevel)r.GetInt32(2),
                    Volatile = r.GetInt32(3) != 0,
                    Arguments = r.IsDBNull(4) ? string.Empty : r.GetString(4),
                    Description = r.GetString(5),
                    Example = r.IsDBNull(6) ? null : r.GetString(6)
                });
            return list;
        }

        public void SaveFormula(SavedFormula f)
        {
            using var c = _db.Open();
            using var cmd = new SQLiteCommand("INSERT INTO saved_formulas(ts, request, title, formula) VALUES(@ts,@r,@t,@f)", c);
            cmd.Parameters.AddWithValue("@ts", SqliteDatabase.Now());
            cmd.Parameters.AddWithValue("@r", (object)f.Request ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@t", (object)f.Title ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@f", f.Formula);
            cmd.ExecuteNonQuery();
        }

        public IReadOnlyList<SavedFormula> GetSavedFormulas(int count)
        {
            var list = new List<SavedFormula>();
            using var c = _db.Open();
            using var cmd = new SQLiteCommand("SELECT id, ts, request, title, formula FROM saved_formulas ORDER BY id DESC LIMIT @n", c);
            cmd.Parameters.AddWithValue("@n", count);
            using var r = cmd.ExecuteReader();
            while (r.Read())
                list.Add(new SavedFormula
                {
                    Id = r.GetInt64(0),
                    Timestamp = SqliteDatabase.ParseTs(r.GetString(1)),
                    Request = r.IsDBNull(2) ? null : r.GetString(2),
                    Title = r.IsDBNull(3) ? null : r.GetString(3),
                    Formula = r.GetString(4)
                });
            return list;
        }
    }
}
