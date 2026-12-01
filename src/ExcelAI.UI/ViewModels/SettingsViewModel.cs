using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Windows.Input;
using ExcelAI.Analysis;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class VersionOption
    {
        public VersionOption(string label, ExcelVersionLevel? level) { Label = label; Level = level; }
        public string Label { get; }
        public ExcelVersionLevel? Level { get; }
        public override string ToString() => Label;
    }

    public sealed class RuleItem : ObservableObject
    {
        private bool _enabled;
        private double _weight;
        public RuleItem(RuleSetting s) { Setting = s; _enabled = s.Enabled; _weight = s.Weight; }
        public RuleSetting Setting { get; }
        public string Name => Setting.DisplayName;
        public string Description => Setting.Description;
        public bool Enabled { get => _enabled; set => Set(ref _enabled, value); }
        public double Weight { get => _weight; set { if (Set(ref _weight, Math.Round(value, 1))) OnPropertyChanged(nameof(WeightText)); } }
        public string WeightText => "Weight " + _weight.ToString("0.0", CultureInfo.CurrentCulture);
        public RuleSetting ToSetting() => new RuleSetting { RuleId = Setting.RuleId, DisplayName = Setting.DisplayName, Description = Setting.Description, Enabled = Enabled, Weight = Weight };
    }

    public sealed class SettingsViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private VersionOption _version;
        private string _maxRows;
        private string _maxRecs;

        public SettingsViewModel(ShellViewModel shell)
        {
            _shell = shell;
            VersionOptions = new List<VersionOption> { new VersionOption("Detect automatically", null) };
            foreach (ExcelVersionLevel l in Enum.GetValues(typeof(ExcelVersionLevel))) VersionOptions.Add(new VersionOption(l.DisplayName(), l));
            SaveCommand = new RelayCommand(Save);
            ClearHistoryCommand = new RelayCommand(ClearHistory, () => History.Count > 0);
            OpenLogsCommand = new RelayCommand(() => OpenFolder(AppPaths.LogDirectory));
            OpenDataFolderCommand = new RelayCommand(() => OpenFolder(AppPaths.DataDirectory));
            Ai = new AiSettingsViewModel(shell);
        }

        /// <summary>Local AI configuration section.</summary>
        public AiSettingsViewModel Ai { get; }

        public List<VersionOption> VersionOptions { get; }
        public VersionOption Version { get => _version; set => Set(ref _version, value); }
        public string MaxRows { get => _maxRows; set => Set(ref _maxRows, value); }
        public string MaxRecommendations { get => _maxRecs; set => Set(ref _maxRecs, value); }
        public ObservableCollection<RuleItem> Rules { get; } = new ObservableCollection<RuleItem>();
        public ObservableCollection<HistoryEntry> History { get; } = new ObservableCollection<HistoryEntry>();
        public string DetectedVersion { get; private set; }
        public string AboutText => $"Excel AI Assistant {typeof(SettingsViewModel).Assembly.GetName().Version}  |  Database: {AppPaths.DatabasePath}  |  " +
                                   "All processing runs on this computer. Workbook data is never sent anywhere and cell values are not stored.";

        public ICommand SaveCommand { get; }
        public ICommand ClearHistoryCommand { get; }
        public ICommand OpenLogsCommand { get; }
        public ICommand OpenDataFolderCommand { get; }

        public void Load()
        {
            var s = _shell.Services;
            var raw = s.Settings.Get(SettingKeys.VersionOverride);
            Version = VersionOptions.FirstOrDefault(v => v.Level?.ToString() == raw) ?? VersionOptions[0];
            MaxRows = s.MaxRowsToAnalyze.ToString(CultureInfo.CurrentCulture);
            MaxRecommendations = s.Recommendations.MaxRecommendations.ToString(CultureInfo.CurrentCulture);
            try { DetectedVersion = "Detected: " + s.Host.GetCapabilities().Description; }
            catch (Exception ex) { DetectedVersion = "Detection failed: " + ex.Message; }
            OnPropertyChanged(nameof(DetectedVersion));
            Rules.Clear();
            foreach (var r in s.Recommendations.GetRuleSettings()) Rules.Add(new RuleItem(r));
            History.Clear();
            try { foreach (var h in s.History.GetRecent(50)) History.Add(h); }
            catch (Exception ex) { s.Log.Warn("History could not be loaded.", ex); }
            Ai.Load();
        }

        private void Save()
        {
            var s = _shell.Services;
            if (!int.TryParse(MaxRows, NumberStyles.Integer, CultureInfo.CurrentCulture, out int rows) || rows < 100 || rows > ExcelAddress.MaxRows)
            {
                _shell.ShowBanner(BannerKind.Warning, $"Maximum rows must be a whole number between 100 and {ExcelAddress.MaxRows:N0}.");
                return;
            }
            if (!int.TryParse(MaxRecommendations, out int recs) || recs < 1 || recs > 50)
            {
                _shell.ShowBanner(BannerKind.Warning, "Number of recommendations must be between 1 and 50.");
                return;
            }
            s.Settings.Set(SettingKeys.MaxRowsToAnalyze, rows.ToString(CultureInfo.InvariantCulture));
            s.Settings.Set(SettingKeys.MaxRecommendations, recs.ToString(CultureInfo.InvariantCulture));
            s.Settings.Set(SettingKeys.VersionOverride, Version?.Level?.ToString() ?? string.Empty);
            s.Recommendations.SaveRuleSettings(Rules.Select(r => r.ToSetting()));
            s.Cache.Clear();
            _shell.ShowBanner(BannerKind.Success, "Settings saved. They apply to the next analysis.");
        }

        private void ClearHistory()
        {
            if (!_shell.Services.Dialogs.Confirm("Clear history", "Delete the list of past analyses and operations? Workbooks are not affected.")) return;
            _shell.Services.History.Clear();
            History.Clear();
            _shell.ShowBanner(BannerKind.Success, "History cleared.");
        }

        private void OpenFolder(string path)
        {
            try
            {
                System.IO.Directory.CreateDirectory(path);
                Process.Start(new ProcessStartInfo("explorer.exe", "\"" + path + "\"") { UseShellExecute = true });
            }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, "Could not open the folder: " + ex.Message); }
        }
    }
}
