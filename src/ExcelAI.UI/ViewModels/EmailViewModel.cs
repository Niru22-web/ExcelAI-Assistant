using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class EmailRow : ObservableObject
    {
        private bool _selected;
        private string _status;
        public EmailRow(EmailItem item) { Item = item; _selected = item.Problem == null; _status = item.Problem ?? "Ready"; }
        public EmailItem Item { get; }
        public string Value => Item.Value;
        public string To => Item.To;
        public string Rows => Item.Rows.Count.ToString("N0", CultureInfo.CurrentCulture);
        public bool CanSend => Item.Problem == null;
        public bool IsSelected { get => _selected; set { if (CanSend) Set(ref _selected, value); } }
        public string Status { get => _status; set => Set(ref _status, value); }
        public bool Bad => Item.Problem != null;
    }

    /// <summary>
    /// Email reports: one email per value of a column (e.g. each Center gets its own rows as an Excel file), to the
    /// addresses in an email column or a recipients sheet. Delivered as Outlook drafts (default), opened, sent after
    /// confirmation, or saved as .eml files. Nothing is sent without the Send choice and a confirmation.
    /// </summary>
    public sealed class EmailViewModel : ObservableObject
    {
        public const string None = "(none)";
        private readonly ShellViewModel _shell;
        private string _sheet, _split, _emailCol = None, _recSheet, _recKey, _recEmail, _recCc = None, _recName = None, _amount = None, _subject, _body, _folder, _from, _loadedText, _resultText;
        private bool _fromSheet, _attach = true, _tableInBody;
        private EmailOutput _output = EmailOutput.OutlookDrafts;
        private SourceTable _table, _recipients;
        private EmailPlan _plan;
        private int _loadVersion;

        public EmailViewModel(ShellViewModel shell)
        {
            _shell = shell;
            var s = shell.Services.Settings;
            _subject = s.Get("email.subject", new EmailSpec().Subject);
            _body = s.Get("email.body", new EmailSpec().Body);
            _folder = s.Get("email.folder", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Email reports"));
            _from = s.Get("email.from", string.Empty);
            if (!Mailer.OutlookInstalled()) _output = EmailOutput.EmlFiles;
            LoadSheetsCommand = new RelayCommand(LoadSheets, () => !shell.IsBusy);
            BrowseCommand = new RelayCommand(() => { var f = _shell.Services.Dialogs.PickFolder("Folder for the .eml files", _folder); if (f != null) Folder = f; });
            PrepareCommand = new AsyncCommand(PrepareAsync, () => !shell.IsBusy && CanPrepare);
            CreateCommand = new AsyncCommand(CreateAsync, () => !shell.IsBusy && _plan != null && Emails.Any(e => e.IsSelected));
        }

        public ObservableCollection<string> Sheets { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Columns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Optional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<string> RecipientColumns { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> RecipientOptional { get; } = new ObservableCollection<string> { None };
        public ObservableCollection<EmailRow> Emails { get; } = new ObservableCollection<EmailRow>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand LoadSheetsCommand { get; }
        public ICommand BrowseCommand { get; }
        public ICommand PrepareCommand { get; }
        public ICommand CreateCommand { get; }

        public bool OutlookAvailable => Mailer.OutlookInstalled();
        public string OutlookNote => OutlookAvailable ? null : "Outlook is not installed on this PC: emails are saved as .eml files, which open in any mail program.";
        public string Sheet { get => _sheet; set { if (value != null && Set(ref _sheet, value)) _ = LoadAsync(); } }
        public bool HasTable => _table != null;
        public string LoadedText { get => _loadedText; private set => Set(ref _loadedText, value); }
        public string SplitColumn { get => _split; set => Field(ref _split, value); }
        public bool FromColumn { get => !_fromSheet; set => FromSheet = !value; }
        public bool FromSheet { get => _fromSheet; set { if (Set(ref _fromSheet, value)) { OnPropertyChanged(nameof(FromColumn)); if (value) _ = LoadRecipientsAsync(); Changed(); } } }
        public string EmailColumn { get => _emailCol; set => Field(ref _emailCol, value); }
        public string RecipientSheet { get => _recSheet; set { if (value != null && Set(ref _recSheet, value)) _ = LoadRecipientsAsync(); } }
        public string RecipientKey { get => _recKey; set => Field(ref _recKey, value); }
        public string RecipientEmail { get => _recEmail; set => Field(ref _recEmail, value); }
        public string RecipientCc { get => _recCc; set => Field(ref _recCc, value); }
        public string RecipientName { get => _recName; set => Field(ref _recName, value); }
        public string AmountColumn { get => _amount; set => Field(ref _amount, value); }
        public string Subject { get => _subject; set { if (Set(ref _subject, value)) { _shell.Services.Settings.Set("email.subject", value ?? string.Empty); Changed(); } } }
        public string Body { get => _body; set { if (Set(ref _body, value)) { _shell.Services.Settings.Set("email.body", value ?? string.Empty); Changed(); } } }
        public bool AttachExcel { get => _attach; set { if (Set(ref _attach, value)) Changed(); } }
        public bool TableInBody { get => _tableInBody; set { if (Set(ref _tableInBody, value)) Changed(); } }
        public bool OutDrafts { get => _output == EmailOutput.OutlookDrafts; set { if (value) SetOutput(EmailOutput.OutlookDrafts); } }
        public bool OutOpen { get => _output == EmailOutput.OutlookOpen; set { if (value) SetOutput(EmailOutput.OutlookOpen); } }
        public bool OutSend { get => _output == EmailOutput.OutlookSend; set { if (value) SetOutput(EmailOutput.OutlookSend); } }
        public bool OutEml { get => _output == EmailOutput.EmlFiles; set { if (value) SetOutput(EmailOutput.EmlFiles); } }
        public string Folder { get => _folder; set { if (Set(ref _folder, value)) { _shell.Services.Settings.Set("email.folder", value ?? string.Empty); Changed(); } } }
        public string From { get => _from; set { if (Set(ref _from, value)) _shell.Services.Settings.Set("email.from", value ?? string.Empty); } }
        public bool CanPrepare => _table != null && !string.IsNullOrEmpty(_split) && (_fromSheet ? _recipients != null && !string.IsNullOrEmpty(_recKey) && !string.IsNullOrEmpty(_recEmail) : _emailCol != None);
        public bool HasPlan => _plan != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string CreateText => _output == EmailOutput.OutlookSend ? "Send emails" : _output == EmailOutput.EmlFiles ? "Save .eml files" : _output == EmailOutput.OutlookOpen ? "Open in Outlook" : "Create Outlook drafts";

        private void SetOutput(EmailOutput o)
        {
            if (_output == o) return;
            _output = o;
            foreach (var p in new[] { nameof(OutDrafts), nameof(OutOpen), nameof(OutSend), nameof(OutEml), nameof(CreateText) }) OnPropertyChanged(p);
            CommandManager.InvalidateRequerySuggested();
        }

        private void Field(ref string field, string value) { if (value != null && Set(ref field, value)) Changed(); }

        private void Changed()
        {
            if (_plan != null) { _plan = null; Emails.Clear(); Warnings.Clear(); ResultText = null; OnPropertyChanged(nameof(HasPlan)); }
            OnPropertyChanged(nameof(CanPrepare));
            CommandManager.InvalidateRequerySuggested();
        }

        private static void Sync(ObservableCollection<string> list, List<string> wanted)
        {
            for (int i = list.Count - 1; i >= 0; i--) if (!wanted.Contains(list[i])) list.RemoveAt(i);
            for (int i = 0; i < wanted.Count; i++)
            {
                if (i < list.Count && list[i] == wanted[i]) continue;
                if (list.Contains(wanted[i])) list.Remove(wanted[i]);
                list.Insert(i, wanted[i]);
            }
        }

        public void LoadSheets()
        {
            List<string> names;
            try { names = _shell.Services.Host.GetSheetNames().Where(n => !n.StartsWith("ExcelAI ", StringComparison.OrdinalIgnoreCase)).ToList(); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            Sync(Sheets, names);
            if (_recSheet == null || !names.Contains(_recSheet))
            {
                _recSheet = names.FirstOrDefault(n => System.Text.RegularExpressions.Regex.IsMatch(n, "recipient|email|contact|mail", System.Text.RegularExpressions.RegexOptions.IgnoreCase));
                OnPropertyChanged(nameof(RecipientSheet));
            }
            if (_sheet == null || !names.Contains(_sheet))
            {
                var active = _shell.Context?.SheetName;
                _sheet = names.Contains(active) && active != _recSheet ? active : names.FirstOrDefault(n => n != _recSheet);
                OnPropertyChanged(nameof(Sheet));
                if (_sheet != null) _ = LoadAsync();
            }
        }

        private async Task LoadAsync()
        {
            int version = ++_loadVersion;
            var sheet = _sheet;
            _table = null;
            Changed();
            await _shell.RunAsync($"Reading {sheet}...", (ct, progress) =>
            {
                var t = _shell.Services.Host.ReadSheetTable(sheet);
                if (version != _loadVersion) return Task.CompletedTask;
                _table = t;
                var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                Sync(Columns, headers);
                Sync(Optional, new[] { None }.Concat(headers).ToList());
                string Pick(string rx) => headers.FirstOrDefault(h => System.Text.RegularExpressions.Regex.IsMatch(h, rx, System.Text.RegularExpressions.RegexOptions.IgnoreCase));
                _split = headers.Contains(_split) ? _split : Pick("center|centre|branch|region|client|customer|party|department|manager|employee") ?? headers.FirstOrDefault();
                _emailCol = Pick("e-?mail|mail id") ?? None;
                _amount = Pick("amount|amt|total|value|balance") ?? None;
                _fromSheet = _emailCol == None && _recSheet != null;
                foreach (var p in new[] { nameof(SplitColumn), nameof(EmailColumn), nameof(AmountColumn), nameof(FromSheet), nameof(FromColumn) }) OnPropertyChanged(p);
                LoadedText = $"{sheet}: {t.RowCount:N0} record(s).";
                return Task.CompletedTask;
            });
            if (_table == null) LoadedText = null;
            if (_fromSheet) await LoadRecipientsAsync();
            OnPropertyChanged(nameof(HasTable));
            Changed();
        }

        private async Task LoadRecipientsAsync()
        {
            if (string.IsNullOrEmpty(_recSheet)) return;
            var sheet = _recSheet;
            await Dispatcher.Yield(DispatcherPriority.Background);
            try
            {
                var t = _shell.Services.Host.ReadSheetTable(sheet);
                _recipients = t;
                var headers = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                Sync(RecipientColumns, headers);
                Sync(RecipientOptional, new[] { None }.Concat(headers).ToList());
                string Pick(string rx) => headers.FirstOrDefault(h => System.Text.RegularExpressions.Regex.IsMatch(h, rx, System.Text.RegularExpressions.RegexOptions.IgnoreCase));
                _recKey = headers.FirstOrDefault(h => string.Equals(h, _split, StringComparison.OrdinalIgnoreCase)) ?? headers.FirstOrDefault(h => !System.Text.RegularExpressions.Regex.IsMatch(h, "mail|cc|name", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) ?? headers.FirstOrDefault();
                _recEmail = Pick(@"^(to|e-?mail|email\s*(id|address)?|mail)$") ?? Pick("mail") ?? headers.FirstOrDefault();
                _recCc = Pick(@"\bcc\b") ?? None;
                _recName = Pick("name|manager|contact|person") ?? None;
                foreach (var p in new[] { nameof(RecipientKey), nameof(RecipientEmail), nameof(RecipientCc), nameof(RecipientName) }) OnPropertyChanged(p);
            }
            catch (UserFacingException ex) { _recipients = null; _shell.ShowBanner(BannerKind.Warning, ex.Message); }
            Changed();
        }

        private EmailSpec BuildSpec() => new EmailSpec
        {
            SplitColumn = _split, EmailColumn = _fromSheet ? null : _emailCol,
            RecipientKeyColumn = _fromSheet ? _recKey : null, RecipientEmailColumn = _fromSheet ? _recEmail : null,
            RecipientCcColumn = _fromSheet && _recCc != None ? _recCc : null, RecipientNameColumn = _fromSheet && _recName != None ? _recName : null,
            AmountColumn = _amount == None ? null : _amount, Subject = _subject, Body = _body, AttachExcel = _attach, TableInBody = _tableInBody,
            Output = _output, Folder = _folder, From = _from
        };

        private async Task PrepareAsync()
        {
            await _shell.RunAsync("Preparing the emails...", async (ct, progress) =>
            {
                await Dispatcher.Yield(DispatcherPriority.Background);
                try { _plan = EmailPlanner.Plan(_table, _fromSheet ? _recipients : null, BuildSpec(), DateTime.Today); }
                catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
                Emails.Clear(); Warnings.Clear();
                foreach (var i in _plan.Items) Emails.Add(new EmailRow(i));
                foreach (var w in _plan.Warnings) Warnings.Add(w);
                var first = _plan.Items.FirstOrDefault(i => i.Problem == null);
                ResultText = $"{_plan.Items.Count:N0} email(s), one per {_split}." + (first != null ? $"\nFirst: to {first.To} - \"{first.Subject}\"" : string.Empty);
                OnPropertyChanged(nameof(HasPlan));
                CommandManager.InvalidateRequerySuggested();
            });
        }

        private async Task CreateAsync()
        {
            var spec = BuildSpec();
            var rows = Emails.Where(e => e.IsSelected).ToList();
            if (spec.Output == EmailOutput.EmlFiles && string.IsNullOrWhiteSpace(spec.Folder)) { _shell.ShowBanner(BannerKind.Warning, "Choose the folder for the .eml files."); return; }
            string what = spec.Output == EmailOutput.OutlookSend ? $"SEND {rows.Count:N0} email(s) now through Outlook" : spec.Output == EmailOutput.OutlookOpen ? $"open {rows.Count:N0} email(s) in Outlook for you to check and send" :
                          spec.Output == EmailOutput.EmlFiles ? $"save {rows.Count:N0} email(s) as .eml files in {spec.Folder}" : $"create {rows.Count:N0} draft email(s) in Outlook (nothing is sent)";
            var to = string.Join("\n", rows.Take(8).Select(r => $"{r.Value}: {r.To}")) + (rows.Count > 8 ? "\n..." : string.Empty);
            if (!_shell.Services.Dialogs.Confirm(spec.Output == EmailOutput.OutlookSend ? "Send the emails?" : "Create the emails?", $"This will {what}:\n\n{to}")) return;
            var plan = _plan;
            string temp = Path.Combine(Path.GetTempPath(), "ExcelAI-mail-" + Guid.NewGuid().ToString("N"));
            int done = 0, failed = 0;
            await _shell.RunAsync("Creating the emails...", async (ct, progress) =>
            {
                var files = new Dictionary<string, string>(StringComparer.Ordinal);
                if (spec.AttachExcel)
                {
                    Directory.CreateDirectory(temp);
                    var split = ColumnSplitter.Plan(plan.Source, new SplitSpec { Column = spec.SplitColumn, IncludeBlanks = false, Values = new HashSet<string>(rows.Select(r => r.Item.Key), StringComparer.Ordinal), Target = SplitTarget.Files, Folder = temp });
                    using (var writer = _shell.Services.Host.BeginSplit(split))
                        foreach (var g in split.Groups)
                        {
                            progress.Report(new OperationProgress($"Making the file for {g.Value}...", 0));
                            await Dispatcher.Yield(DispatcherPriority.Background);
                            files[g.Key] = writer.Write(g, Path.Combine(temp, g.FileName));
                        }
                }
                for (int i = 0; i < rows.Count; i++)
                {
                    if (ct.IsCancellationRequested) break;
                    var row = rows[i];
                    progress.Report(new OperationProgress($"Email {i + 1} of {rows.Count}: {row.Value}", 100.0 * i / rows.Count));
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    try
                    {
                        string html = EmailPlanner.Html(row.Item, plan.Source, spec.TableInBody);
                        files.TryGetValue(row.Item.Key, out var attachment);
                        if (spec.Output == EmailOutput.EmlFiles) row.Status = "Saved " + Path.GetFileName(Mailer.WriteEml(row.Item, html, attachment, spec.Folder, spec.From));
                        else { Mailer.Outlook(row.Item, html, attachment, spec.Output); row.Status = spec.Output == EmailOutput.OutlookSend ? "Sent" : spec.Output == EmailOutput.OutlookOpen ? "Opened" : "Draft saved"; }
                        done++;
                    }
                    catch (Exception ex) when (ex is UserFacingException || ex is IOException || ex is System.Net.Mail.SmtpException || ex is FormatException)
                    {
                        failed++;
                        row.Status = "Failed: " + ex.Message;
                    }
                }
                ResultText = $"{done:N0} email(s) " + (spec.Output == EmailOutput.OutlookSend ? "sent" : spec.Output == EmailOutput.EmlFiles ? $"saved in {spec.Folder}" : spec.Output == EmailOutput.OutlookOpen ? "opened in Outlook" : "saved as Outlook drafts")
                             + (failed > 0 ? $"; {failed:N0} failed (see Status)." : ".");
                _shell.Services.Record("automation", $"Email reports by {spec.SplitColumn}", ResultText, failed == 0, _shell.Context);
                _shell.ShowBanner(failed > 0 ? BannerKind.Warning : BannerKind.Success, ResultText);
            });
            try { if (Directory.Exists(temp)) Directory.Delete(temp, true); } catch (IOException) { }
        }
    }
}
