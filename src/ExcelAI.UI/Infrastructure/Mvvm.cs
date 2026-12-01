using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace ExcelAI.UI.Infrastructure
{
    public abstract class ObservableObject : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;

        protected bool Set<T>(ref T field, T value, [CallerMemberName] string name = null)
        {
            if (EqualityComparer<T>.Default.Equals(field, value)) return false;
            field = value;
            OnPropertyChanged(name);
            return true;
        }

        protected void OnPropertyChanged([CallerMemberName] string name = null) =>
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }

    public sealed class RelayCommand : ICommand
    {
        private readonly Action<object> _execute;
        private readonly Func<object, bool> _canExecute;

        public RelayCommand(Action execute, Func<bool> canExecute = null)
            : this(_ => execute(), canExecute == null ? null : new Func<object, bool>(_ => canExecute())) { }

        public RelayCommand(Action<object> execute, Func<object, bool> canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute;
        }

        public event EventHandler CanExecuteChanged
        {
            add => CommandManager.RequerySuggested += value;
            remove => CommandManager.RequerySuggested -= value;
        }

        public bool CanExecute(object parameter) => _canExecute?.Invoke(parameter) ?? true;
        public void Execute(object parameter) => _execute(parameter);
    }

    /// <summary>Async command that disables itself while running. Exceptions are handled by the shell's operation runner.</summary>
    public sealed class AsyncCommand : ICommand
    {
        private readonly Func<object, Task> _execute;
        private readonly Func<object, bool> _canExecute;
        private bool _running;

        public AsyncCommand(Func<Task> execute, Func<bool> canExecute = null)
            : this(_ => execute(), canExecute == null ? null : new Func<object, bool>(_ => canExecute())) { }

        public AsyncCommand(Func<object, Task> execute, Func<object, bool> canExecute = null)
        {
            _execute = execute;
            _canExecute = canExecute;
        }

        public event EventHandler CanExecuteChanged
        {
            add => CommandManager.RequerySuggested += value;
            remove => CommandManager.RequerySuggested -= value;
        }

        public bool CanExecute(object parameter) => !_running && (_canExecute?.Invoke(parameter) ?? true);

        public async void Execute(object parameter)
        {
            if (!CanExecute(parameter)) return;
            _running = true;
            CommandManager.InvalidateRequerySuggested();
            try { await _execute(parameter); }
            finally
            {
                _running = false;
                CommandManager.InvalidateRequerySuggested();
            }
        }
    }

    public interface IDialogService
    {
        bool Confirm(string title, string message);
        void Info(string title, string message);
        void Error(string title, string message);
        /// <summary>Returns the chosen files, or an empty array when cancelled.</summary>
        string[] OpenFiles(string title, string filter);
        /// <summary>Returns the chosen path, or null when cancelled.</summary>
        string SaveFile(string title, string filter, string defaultName);
        /// <summary>Returns the chosen folder, or null when cancelled.</summary>
        string PickFolder(string title, string initialFolder);
    }

    public sealed class MessageBoxDialogService : IDialogService
    {
        public string[] OpenFiles(string title, string filter)
        {
            var dlg = new Microsoft.Win32.OpenFileDialog { Title = title, Filter = filter, Multiselect = true, CheckFileExists = true };
            return dlg.ShowDialog() == true ? dlg.FileNames : new string[0];
        }

        public string SaveFile(string title, string filter, string defaultName)
        {
            var dlg = new Microsoft.Win32.SaveFileDialog { Title = title, Filter = filter, FileName = defaultName, OverwritePrompt = true, AddExtension = true };
            return dlg.ShowDialog() == true ? dlg.FileName : null;
        }

        public string PickFolder(string title, string initialFolder)
        {
            using var dlg = new System.Windows.Forms.FolderBrowserDialog { Description = title, ShowNewFolderButton = true };
            if (!string.IsNullOrEmpty(initialFolder) && System.IO.Directory.Exists(initialFolder)) dlg.SelectedPath = initialFolder;
            return dlg.ShowDialog() == System.Windows.Forms.DialogResult.OK ? dlg.SelectedPath : null;
        }

        public bool Confirm(string title, string message) =>
            MessageBox.Show(message, title, MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) == MessageBoxResult.Yes;

        public void Info(string title, string message) => MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Information);
        public void Error(string title, string message) => MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    public sealed class BoolToVisibilityConverter : IValueConverter
    {
        public bool Invert { get; set; }
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            bool b = value is bool v && v;
            if (Invert) b = !b;
            return b ? Visibility.Visible : Visibility.Collapsed;
        }
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => value is Visibility v && v == Visibility.Visible ^ Invert;
    }

    /// <summary>Collapses when value is null, an empty string or a zero count.</summary>
    public sealed class EmptyToCollapsedConverter : IValueConverter
    {
        public bool Invert { get; set; }
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            bool empty = value == null || (value is string s && s.Length == 0) || (value is int i && i == 0) ||
                         (value is System.Collections.ICollection c && c.Count == 0);
            if (Invert) empty = !empty;
            return empty ? Visibility.Collapsed : Visibility.Visible;
        }
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => throw new NotSupportedException();
    }

    /// <summary>Maps a severity/kind name to one of the theme brushes ("Brush.{name}").</summary>
    public sealed class KeyToBrushConverter : IValueConverter
    {
        public string Prefix { get; set; } = "Brush.";
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            var key = Prefix + (value?.ToString() ?? "Info");
            return Application.Current?.TryFindResource(key) as Brush ?? ThemeBrushes.Find(key) ?? Brushes.Gray;
        }
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => throw new NotSupportedException();
    }

    /// <summary>True when value.ToString() equals the converter parameter (for tab/segment selection).</summary>
    public sealed class EqualsConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
            string.Equals(value?.ToString(), parameter?.ToString(), StringComparison.Ordinal);
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
    }

    /// <summary>Theme dictionary lookup that works without a WPF Application object (Office hosts have none).</summary>
    public static class ThemeBrushes
    {
        private static ResourceDictionary _theme;
        public static Brush Find(string key)
        {
            try
            {
                _theme ??= new ResourceDictionary { Source = new Uri("pack://application:,,,/ExcelAI.UI;component/Themes/Theme.xaml", UriKind.Absolute) };
                return _theme.Contains(key) ? _theme[key] as Brush : null;
            }
            catch { return null; }
        }
    }
}
