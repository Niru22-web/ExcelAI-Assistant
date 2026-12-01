using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    /// <summary>PDF import: the table of a text PDF (bank statement, invoice, ledger) to a new sheet, read offline.</summary>
    public sealed class PdfImportViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private string _path, _pages, _resultText, _headerText;
        private bool _dateRows = true, _join = true;
        private PdfTable _table;

        public PdfImportViewModel(ShellViewModel shell)
        {
            _shell = shell;
            BrowseCommand = new RelayCommand(Browse, () => !shell.IsBusy);
            PreviewCommand = new AsyncCommand(PreviewAsync, () => !shell.IsBusy && File.Exists(_path ?? string.Empty));
            ImportCommand = new AsyncCommand(ImportAsync, () => !shell.IsBusy && _table != null);
        }

        public ObservableCollection<string> SampleRows { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> Warnings { get; } = new ObservableCollection<string>();
        public ICommand BrowseCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand ImportCommand { get; }

        public string FilePath { get => _path; set { if (Set(ref _path, value)) Changed(); } }
        public string Pages { get => _pages; set { if (Set(ref _pages, value)) Changed(); } }
        public bool DateRowsOnly { get => _dateRows; set { if (Set(ref _dateRows, value)) Changed(); } }
        public bool JoinWrapped { get => _join; set { if (Set(ref _join, value)) Changed(); } }
        public bool HasResult => _table != null;
        public string ResultText { get => _resultText; private set => Set(ref _resultText, value); }
        public string HeaderText { get => _headerText; private set => Set(ref _headerText, value); }

        private void Changed()
        {
            if (_table != null || SampleRows.Count > 0) { _table = null; SampleRows.Clear(); Warnings.Clear(); ResultText = HeaderText = null; OnPropertyChanged(nameof(HasResult)); }
            CommandManager.InvalidateRequerySuggested();
        }

        private void Browse()
        {
            var files = _shell.Services.Dialogs.OpenFiles("Choose the PDF (bank statement, invoice...)", "PDF files (*.pdf)|*.pdf");
            if (files != null && files.Length > 0) FilePath = files[0];
        }

        private async Task PreviewAsync()
        {
            var spec = new PdfImportSpec { Path = _path, Pages = _pages, DateRowsOnly = _dateRows, JoinWrappedLines = _join };
            Changed();
            PdfTable t = null;
            await _shell.RunAsync("Reading the PDF...", async (ct, progress) =>
            {
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);   // show the busy indicator
                try { t = PdfTableReader.Read(spec); }
                catch (UserFacingException ex) { _shell.ShowBanner(BannerKind.Warning, ex.Message); return; }
            });
            if (t == null) return;
            _table = t;
            HeaderText = "Columns: " + string.Join(" | ", t.Headers);
            foreach (var row in t.Rows.Take(25))
                SampleRows.Add(string.Join("  |  ", row.Select((v, i) => v == null ? "-" : i == t.DateColumn && v is double d ? DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture) : v is double n ? n.ToString("#,##0.00", CultureInfo.CurrentCulture) : v.ToString())));
            foreach (var w in t.Warnings) Warnings.Add(w);
            ResultText = $"{t.Rows.Count:N0} row(s) in {t.Headers.Count} column(s) from {t.PageCount} page(s) of {Path.GetFileName(_path)}.";
            OnPropertyChanged(nameof(HasResult));
            CommandManager.InvalidateRequerySuggested();
        }

        private async Task ImportAsync()
        {
            var t = _table;
            if (t == null) return;
            await _shell.RunAsync("Writing the table...", (ct, progress) =>
            {
                var op = _shell.Services.Host.WritePdfTable(t);
                _shell.Services.Record("automation", $"PDF import {t.FileName}", op.Message, op.Success, _shell.Context);
                var kind = !op.Success ? BannerKind.Error : op.Warnings.Count > 0 ? BannerKind.Warning : BannerKind.Success;
                _shell.ShowBanner(kind, op.Message + (op.Warnings.Count > 0 ? " " + string.Join(" ", op.Warnings.Take(2)) : string.Empty));
                return Task.CompletedTask;
            });
        }
    }
}
