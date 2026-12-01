using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Analysis
{
    public sealed class RuleSetting
    {
        public string RuleId { get; set; }
        public string DisplayName { get; set; }
        public string Description { get; set; }
        public bool Enabled { get; set; } = true;
        /// <summary>Multiplier applied to the rule's raw score (0.0 - 2.0).</summary>
        public double Weight { get; set; } = 1.0;
    }

    /// <summary>
    /// Runs every enabled rule, applies user weights, removes duplicates and ranks the result.
    /// Rules are isolated: one failing rule is logged and skipped.
    /// </summary>
    public sealed class RecommendationEngine
    {
        private readonly IReadOnlyList<IRecommendationRule> _rules;
        private readonly ISettingsStore _settings;
        private readonly ILogger _log;

        public RecommendationEngine(IEnumerable<IRecommendationRule> rules, ISettingsStore settings = null, ILogger log = null)
        {
            _rules = rules.ToList();
            _settings = settings;
            _log = log ?? NullLogger.Instance;
        }

        public IReadOnlyList<IRecommendationRule> Rules => _rules;

        public IReadOnlyList<RuleSetting> GetRuleSettings() => _rules.Select(r => new RuleSetting
        {
            RuleId = r.Id,
            DisplayName = r.DisplayName,
            Description = r.Description,
            Enabled = !string.Equals(_settings?.Get(SettingKeys.RuleEnabled(r.Id), "true"), "false", StringComparison.OrdinalIgnoreCase),
            Weight = ParseWeight(_settings?.Get(SettingKeys.RuleWeight(r.Id), "1"))
        }).ToList();

        public void SaveRuleSettings(IEnumerable<RuleSetting> settings)
        {
            if (_settings == null) return;
            foreach (var s in settings)
            {
                _settings.Set(SettingKeys.RuleEnabled(s.RuleId), s.Enabled ? "true" : "false");
                _settings.Set(SettingKeys.RuleWeight(s.RuleId), Math.Max(0, Math.Min(2, s.Weight)).ToString("0.##", CultureInfo.InvariantCulture));
            }
        }

        public int MaxRecommendations
        {
            get
            {
                var raw = _settings?.Get(SettingKeys.MaxRecommendations, "15");
                return int.TryParse(raw, out int n) && n > 0 ? Math.Min(n, 50) : 15;
            }
        }

        public IReadOnlyList<Recommendation> Recommend(DatasetProfile profile, RecommendationContext context)
        {
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            context ??= new RecommendationContext();
            var settings = GetRuleSettings().ToDictionary(s => s.RuleId);
            var all = new List<Recommendation>();

            foreach (var rule in _rules)
            {
                if (settings.TryGetValue(rule.Id, out var s) && !s.Enabled) continue;
                double weight = s?.Weight ?? 1.0;
                try
                {
                    foreach (var rec in rule.Evaluate(profile, context))
                    {
                        rec.RuleId = rule.Id;
                        rec.Score = Math.Max(0, Math.Min(100, rec.Score * weight));
                        all.Add(rec);
                    }
                }
                catch (Exception ex)
                {
                    _log.Error($"Recommendation rule '{rule.Id}' failed and was skipped.", ex);
                }
            }

            var ranked = all
                .Where(r => r.Score > 0)
                .GroupBy(r => r.Kind + "|" + r.Title, StringComparer.OrdinalIgnoreCase)
                .Select(g => g.OrderByDescending(r => r.Score).First())
                .OrderByDescending(r => r.Score)
                .ThenBy(r => r.Title, StringComparer.OrdinalIgnoreCase)
                .ToList();

            // Keep the list varied: the best two of every kind first (so many reports cannot push out
            // all charts, for example), then fill the remaining places by score.
            int max = MaxRecommendations;
            var chosen = new HashSet<Recommendation>(ranked.GroupBy(r => r.Kind).SelectMany(g => g.Take(2)).OrderByDescending(r => r.Score).Take(max));
            foreach (var r in ranked) { if (chosen.Count >= max) break; chosen.Add(r); }
            return ranked.Where(chosen.Contains).ToList();
        }

        private static double ParseWeight(string raw) =>
            double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double w) ? Math.Max(0, Math.Min(2, w)) : 1.0;
    }

    /// <summary>
    /// Caches profiles per data region. Entries are invalidated when the sheet changes (SheetChange event)
    /// so repeated "Analyze" clicks on unchanged data do not re-read Excel.
    /// </summary>
    public sealed class AnalysisCache
    {
        private readonly object _gate = new object();
        private readonly Dictionary<string, DatasetProfile> _profiles = new Dictionary<string, DatasetProfile>();
        private readonly Dictionary<string, DatasetSnapshot> _snapshots = new Dictionary<string, DatasetSnapshot>();
        private const int MaxEntries = 8;
        private readonly LinkedList<string> _order = new LinkedList<string>();

        public bool TryGet(DataRegion region, out DatasetProfile profile, out DatasetSnapshot snapshot)
        {
            lock (_gate)
            {
                _profiles.TryGetValue(region.CacheKey, out profile);
                _snapshots.TryGetValue(region.CacheKey, out snapshot);
                return profile != null && snapshot != null;
            }
        }

        public void Put(DataRegion region, DatasetProfile profile, DatasetSnapshot snapshot)
        {
            lock (_gate)
            {
                string key = region.CacheKey;
                _profiles[key] = profile;
                _snapshots[key] = snapshot;
                _order.Remove(key);
                _order.AddFirst(key);
                while (_order.Count > MaxEntries)
                {
                    var old = _order.Last.Value;
                    _order.RemoveLast();
                    _profiles.Remove(old);
                    _snapshots.Remove(old);
                }
            }
        }

        /// <summary>Drops every entry for the given "workbookFullName|sheetName" prefix.</summary>
        public void InvalidateSheet(string workbookAndSheet)
        {
            lock (_gate)
            {
                var prefix = workbookAndSheet + "|";
                foreach (var key in _profiles.Keys.Where(k => k.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)).ToList())
                {
                    _profiles.Remove(key);
                    _snapshots.Remove(key);
                    _order.Remove(key);
                }
            }
        }

        public void Clear()
        {
            lock (_gate) { _profiles.Clear(); _snapshots.Clear(); _order.Clear(); }
        }
    }
}
