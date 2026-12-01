using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Net;
using System.Text;
using System.Windows;
using System.Windows.Input;
using ExcelAI.UI.Help;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class SopItem : ObservableObject
    {
        private bool _expanded;
        public SopItem(Sop sop, SopViewModel owner)
        {
            Sop = sop;
            OpenCommand = new RelayCommand(() => owner.Open(sop));
            CopyCommand = new RelayCommand(() => owner.Copy(sop));
            ToggleCommand = new RelayCommand(() => IsExpanded = !IsExpanded);
            Steps = sop.Steps.Select((s, i) => $"{i + 1}.  {s}").ToList();
        }
        public Sop Sop { get; }
        public string Title => Sop.Title;
        public string Module => Sop.Module;
        public string Ribbon => Sop.Ribbon;
        public string Purpose => Sop.Purpose;
        public IReadOnlyList<string> Before => Sop.Before;
        public IReadOnlyList<string> Steps { get; }
        public string Output => Sop.Output;
        public IReadOnlyList<string> Checks => Sop.Checks;
        public bool HasBefore => Sop.Before.Length > 0;
        public bool HasChecks => Sop.Checks.Length > 0;
        public bool CanOpen => Sop.Start != SopStart.None;
        public string OpenText => Sop.Start == SopStart.Analyze ? "Analyze now" : Sop.Start == SopStart.RefreshPivots ? "Refresh now" : "Open this tool";
        public bool IsExpanded { get => _expanded; set { if (Set(ref _expanded, value)) OnPropertyChanged(nameof(Arrow)); } }
        public string Arrow => _expanded ? "" : "";
        public ICommand OpenCommand { get; }
        public ICommand CopyCommand { get; }
        public ICommand ToggleCommand { get; }
    }

    public sealed class SopModuleChip : ObservableObject
    {
        private bool _selected;
        public SopModuleChip(string name, int count, Action<SopModuleChip> pick) { Name = name; Count = count; PickCommand = new RelayCommand(() => pick(this)); }
        public string Name { get; }
        public int Count { get; }
        public string Label => $"{Name} ({Count})";
        public bool IsSelected { get => _selected; set => Set(ref _selected, value); }
        public ICommand PickCommand { get; }
    }

    /// <summary>Standard operating procedures of every module and tool, searchable, with a button to open each tool.</summary>
    public sealed class SopViewModel : ObservableObject
    {
        public const string AllModules = "All";
        private readonly ShellViewModel _shell;
        private readonly List<SopItem> _all;
        private string _search, _module = AllModules;

        public SopViewModel(ShellViewModel shell)
        {
            _shell = shell;
            _all = SopLibrary.All.Select(s => new SopItem(s, this)).ToList();
            Modules.Add(new SopModuleChip(AllModules, _all.Count, Pick) { IsSelected = true });
            foreach (var m in SopLibrary.Modules) Modules.Add(new SopModuleChip(m, _all.Count(s => s.Module == m), Pick));
            ExpandAllCommand = new RelayCommand(() => { foreach (var i in Items) i.IsExpanded = true; });
            CollapseAllCommand = new RelayCommand(() => { foreach (var i in _all) i.IsExpanded = false; });
            SaveCommand = new RelayCommand(SaveDocument);
            Fill();
        }

        public ObservableCollection<SopModuleChip> Modules { get; } = new ObservableCollection<SopModuleChip>();
        public ObservableCollection<SopItem> Items { get; } = new ObservableCollection<SopItem>();
        public ICommand ExpandAllCommand { get; }
        public ICommand CollapseAllCommand { get; }
        public ICommand SaveCommand { get; }
        public string Search { get => _search; set { if (Set(ref _search, value)) Fill(); } }
        public string CountText => Items.Count == _all.Count ? $"{_all.Count} SOPs in {SopLibrary.Modules.Length} modules" : $"{Items.Count} of {_all.Count} SOPs";
        public bool IsEmpty => Items.Count == 0;
        public string Module => _module;

        private void Pick(SopModuleChip chip)
        {
            _module = chip.Name;
            foreach (var c in Modules) c.IsSelected = c == chip;
            Fill();
        }

        /// <summary>Shows the SOP of a tool, expanded (used from other pages and the preview).</summary>
        public void Show(string id)
        {
            Search = null;
            Pick(Modules[0]);
            foreach (var i in _all) i.IsExpanded = i.Sop.Id == id;
        }

        private bool Matches(SopItem i)
        {
            if (_module != AllModules && i.Module != _module) return false;
            if (string.IsNullOrWhiteSpace(_search)) return true;
            var words = _search.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            string text = string.Join(" ", new[] { i.Title, i.Module, i.Ribbon, i.Purpose, i.Output }.Concat(i.Sop.Steps).Concat(i.Sop.Before).Concat(i.Sop.Checks));
            return words.All(w => text.IndexOf(w, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private void Fill()
        {
            var want = _all.Where(Matches).ToList();
            for (int i = Items.Count - 1; i >= 0; i--) if (!want.Contains(Items[i])) Items.RemoveAt(i);
            for (int i = 0; i < want.Count; i++)
            {
                if (i < Items.Count && Items[i] == want[i]) continue;
                if (Items.Contains(want[i])) Items.Remove(want[i]);
                Items.Insert(i, want[i]);
            }
            if (!string.IsNullOrWhiteSpace(_search) && want.Count <= 2) foreach (var w in want) w.IsExpanded = true;
            OnPropertyChanged(nameof(CountText)); OnPropertyChanged(nameof(IsEmpty));
        }

        internal void Open(Sop sop)
        {
            switch (sop.Start)
            {
                case SopStart.Analyze: _ = _shell.Data.AnalyzeAsync(force: false, navigate: true); break;
                case SopStart.RefreshPivots: _shell.Navigate(Page.PivotTables); _ = _shell.PivotTables.RefreshAllAsync(); break;
                case SopStart.Page: _shell.Navigate(sop.Page); break;
            }
        }

        internal void Copy(Sop sop)
        {
            try
            {
                Clipboard.SetText(sop.ToText());
                _shell.ShowBanner(BannerKind.Success, $"The SOP \"{sop.Title}\" was copied. Paste it into an email, Word or a sheet.");
            }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, "The clipboard is in use by another program: " + ex.Message); }
        }

        /// <summary>All SOPs (or the shown ones) as one HTML document that opens in a browser or Word for printing.</summary>
        public static string ToHtml(IEnumerable<Sop> sops)
        {
            string E(string s) => WebUtility.HtmlEncode(s ?? string.Empty);
            var list = sops.ToList();
            var sb = new StringBuilder();
            sb.Append("<!doctype html><html><head><meta charset=\"utf-8\"><title>Excel AI Assistant - SOPs</title><style>")
              .Append("body{font-family:Segoe UI,Arial,sans-serif;font-size:11pt;color:#1f2933;max-width:820px;margin:24px auto;padding:0 16px}")
              .Append("h1{color:#107c41;font-size:20pt}h2{color:#107c41;border-bottom:2px solid #107c41;padding-bottom:4px;margin-top:28px}")
              .Append("h3{margin:20px 0 4px}.open{color:#555;font-size:10pt}.k{font-weight:600}ol li,ul li{margin:3px 0}")
              .Append(".sop{page-break-inside:avoid;border:1px solid #dde3e8;border-radius:6px;padding:4px 14px 10px;margin:10px 0}")
              .Append("table{border-collapse:collapse}td{padding:2px 10px 2px 0}</style></head><body>");
            sb.Append("<h1>Excel AI Assistant &ndash; Standard Operating Procedures</h1>");
            sb.Append($"<p>{list.Count} SOP(s). Everything runs on this computer; the workbook changes only after you confirm.</p>");
            sb.Append("<h2>Contents</h2><table>");
            foreach (var m in SopLibrary.Modules)
                foreach (var s in list.Where(x => x.Module == m)) sb.Append($"<tr><td>{E(m)}</td><td><a href=\"#{s.Id}\">{E(s.Title)}</a></td></tr>");
            sb.Append("</table>");
            foreach (var m in SopLibrary.Modules)
            {
                var ms = list.Where(x => x.Module == m).ToList();
                if (ms.Count == 0) continue;
                sb.Append($"<h2>{E(m)} module</h2>");
                foreach (var s in ms)
                {
                    sb.Append($"<div class=\"sop\"><h3 id=\"{s.Id}\">{E(s.Title)}</h3><div class=\"open\">Open: {E(s.Ribbon)}</div>");
                    sb.Append($"<p><span class=\"k\">Purpose:</span> {E(s.Purpose)}</p>");
                    if (s.Before.Length > 0) { sb.Append("<p class=\"k\">Before you start</p><ul>"); foreach (var b in s.Before) sb.Append($"<li>{E(b)}</li>"); sb.Append("</ul>"); }
                    sb.Append("<p class=\"k\">Steps</p><ol>"); foreach (var st in s.Steps) sb.Append($"<li>{E(st)}</li>"); sb.Append("</ol>");
                    sb.Append($"<p><span class=\"k\">Result:</span> {E(s.Output)}</p>");
                    if (s.Checks.Length > 0) { sb.Append("<p class=\"k\">Checks and tips</p><ul>"); foreach (var c in s.Checks) sb.Append($"<li>{E(c)}</li>"); sb.Append("</ul>"); }
                    sb.Append("</div>");
                }
            }
            sb.Append("</body></html>");
            return sb.ToString();
        }

        private void SaveDocument()
        {
            var path = _shell.Services.Dialogs.SaveFile("Save the SOPs as a document", "Web page for printing or Word (*.html)|*.html", "Excel AI Assistant SOP.html");
            if (path == null) return;
            try
            {
                System.IO.File.WriteAllText(path, ToHtml(Items.Select(i => i.Sop)), new UTF8Encoding(true));
                _shell.ShowBanner(BannerKind.Success, $"Saved {Items.Count} SOP(s) to {path}. Open it in a browser or Word to print or share.");
                try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true }); } catch (Exception) { }
            }
            catch (Exception ex) when (ex is System.IO.IOException || ex is UnauthorizedAccessException)
            {
                _shell.ShowBanner(BannerKind.Error, "The document could not be saved: " + ex.Message);
            }
        }
    }
}
