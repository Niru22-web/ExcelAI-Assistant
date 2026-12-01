using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    public sealed class AuditRow
    {
        public string Time { get; set; }
        public string User { get; set; }
        public string Where { get; set; }
        public string Old { get; set; }
        public string New { get; set; }
        public string Note { get; set; }
    }

    /// <summary>Audit trail: switch change tracking on for the workbook and see who changed what and when.</summary>
    public sealed class AuditViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private AuditStatus _status;
        private string _filter;
        private List<AuditEntry> _all = new List<AuditEntry>();

        public AuditViewModel(ShellViewModel shell)
        {
            _shell = shell;
            RefreshCommand = new RelayCommand(Refresh, () => !shell.IsBusy);
            StartCommand = new RelayCommand(() => Set(true), () => !shell.IsBusy && _status != null && _status.HasWorkbook && !_status.Tracking);
            StopCommand = new RelayCommand(() => Set(false), () => !shell.IsBusy && _status != null && _status.Tracking);
            ReportCommand = new AsyncCommand(ReportAsync, () => !shell.IsBusy && _status != null && _status.Total > 0);
            ClearCommand = new RelayCommand(Clear, () => !shell.IsBusy && _status != null && _status.Total > 0);
        }

        public ObservableCollection<AuditRow> Rows { get; } = new ObservableCollection<AuditRow>();
        public ICommand RefreshCommand { get; }
        public ICommand StartCommand { get; }
        public ICommand StopCommand { get; }
        public ICommand ReportCommand { get; }
        public ICommand ClearCommand { get; }

        public bool Tracking => _status?.Tracking == true;
        public string StatusText => _status == null ? null : !_status.HasWorkbook ? "Open a workbook first."
            : _status.Tracking ? $"Tracking changes in {_status.Workbook}: {_status.Total:N0} change(s) recorded" + (_status.Pending > 0 ? $", {_status.Pending:N0} not yet saved to the log (they are written when you save)." : ".")
            : _status.Total > 0 ? $"Tracking is off for {_status.Workbook}. {_status.Total:N0} change(s) recorded earlier." : $"Tracking is off for {_status.Workbook}.";
        public string Filter { get => _filter; set { if (Set(ref _filter, value)) Fill(); } }
        public bool HasRows => Rows.Count > 0;

        public void Refresh()
        {
            try { _status = _shell.Services.Host.GetAudit(5000); }
            catch (Exception ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            _all = _status.Entries;
            Fill();
            OnPropertyChanged(nameof(Tracking)); OnPropertyChanged(nameof(StatusText));
            CommandManager.InvalidateRequerySuggested();
        }

        private void Fill()
        {
            Rows.Clear();
            var f = _filter?.Trim();
            foreach (var e in _all.Where(e => string.IsNullOrEmpty(f) || (e.User + " " + e.Sheet + " " + e.Cell + " " + e.OldValue + " " + e.NewValue).IndexOf(f, StringComparison.CurrentCultureIgnoreCase) >= 0).Take(300))
                Rows.Add(new AuditRow
                {
                    Time = e.Time.ToString("dd-MMM HH:mm:ss", CultureInfo.InvariantCulture), User = e.User, Where = $"{e.Sheet}!{e.Cell}",
                    Old = e.OldValue, New = e.NewValue, Note = e.Note
                });
            OnPropertyChanged(nameof(HasRows));
        }

        private void Set(bool on)
        {
            if (on && !_shell.Services.Dialogs.Confirm("Track changes?",
                    "From now on every change to a cell of this workbook is recorded: time, user, sheet, cell, old and new value (or formula).\n\n" +
                    "The log is kept in a hidden sheet inside the workbook, so it travels with the file. It is written when you save, so Undo keeps working.\n\n" +
                    "Changes are only recorded on PCs that have this add-in."))
                return;
            var op = _shell.Services.Host.SetAudit(on);
            _shell.ShowBanner(op.Success ? BannerKind.Success : BannerKind.Warning, op.Message);
            Refresh();
        }

        private async Task ReportAsync()
        {
            await _shell.RunAsync("Writing the audit report...", (ct, progress) =>
            {
                var op = _shell.Services.Host.AuditReport();
                _shell.ShowBanner(op.Success ? BannerKind.Success : BannerKind.Warning, op.Message);
                return Task.CompletedTask;
            });
            Refresh();
        }

        private void Clear()
        {
            if (!_shell.Services.Dialogs.Confirm("Delete the audit log?", $"All {_status.Total:N0} recorded change(s) of {_status.Workbook} will be deleted. This cannot be undone.")) return;
            var op = _shell.Services.Host.ClearAudit();
            _shell.ShowBanner(op.Success ? BannerKind.Success : BannerKind.Warning, op.Message);
            Refresh();
        }
    }
}
