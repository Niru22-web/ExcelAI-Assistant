using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Input;
using ExcelAI.Core.Logging;
using ExcelAI.LocalAI;
using ExcelAI.UI.Infrastructure;

namespace ExcelAI.UI.ViewModels
{
    /// <summary>Local AI options: engine, local endpoint, model and hardware preferences.</summary>
    public sealed class AiSettingsViewModel : ObservableObject
    {
        private readonly ShellViewModel _shell;
        private AiMode _mode;
        private string _endpoint, _model, _timeout, _temperature, _context, _gpu, _threads, _keepAlive, _testResult;
        private bool _testing;

        public AiSettingsViewModel(ShellViewModel shell)
        {
            _shell = shell;
            SaveCommand = new RelayCommand(Save);
            TestCommand = new AsyncCommand(TestAsync, () => !_testing && _mode != AiMode.Rules);
        }

        public ICommand SaveCommand { get; }
        public ICommand TestCommand { get; }
        public IEnumerable<AiMode> Modes => new[] { AiMode.Rules, AiMode.Ollama, AiMode.LlamaCpp };
        public ObservableCollection<string> Models { get; } = new ObservableCollection<string>();

        public AiMode Mode
        {
            get => _mode;
            set
            {
                var old = _mode;
                if (!Set(ref _mode, value)) return;
                if (_endpoint == AiSettings.DefaultEndpoint(old) || string.IsNullOrWhiteSpace(_endpoint)) Endpoint = AiSettings.DefaultEndpoint(value);
                OnPropertyChanged(nameof(UsesModel));
                OnPropertyChanged(nameof(ModeHelp));
            }
        }
        public bool UsesModel => _mode != AiMode.Rules;
        public string ModeHelp => _mode switch
        {
            AiMode.Ollama => "Install Ollama, then in a terminal run:  ollama pull llama3.2:3b  (or qwen2.5:7b for better understanding on a stronger PC). Ollama runs at http://localhost:11434.",
            AiMode.LlamaCpp => "Start llama.cpp's server with a GGUF model, e.g.:  llama-server -m model.gguf --port 8080 -ngl 99  (use -ngl 0 without a GPU).",
            _ => "Built-in rules understand common requests without any AI model. A local model understands freer wording; the rules remain the fallback."
        };

        public string Endpoint { get => _endpoint; set => Set(ref _endpoint, value); }
        public string Model { get => _model; set { if (value != null) Set(ref _model, value); } }
        public string Timeout { get => _timeout; set => Set(ref _timeout, value); }
        public string Temperature { get => _temperature; set => Set(ref _temperature, value); }
        public string ContextSize { get => _context; set => Set(ref _context, value); }
        public string GpuLayers { get => _gpu; set => Set(ref _gpu, value); }
        public string Threads { get => _threads; set => Set(ref _threads, value); }
        public string KeepAlive { get => _keepAlive; set => Set(ref _keepAlive, value); }
        public string TestResult { get => _testResult; private set => Set(ref _testResult, value); }

        public void Load()
        {
            var s = AiSettings.Load(_shell.Services.Settings);
            _mode = s.Mode;
            _endpoint = s.Endpoint;
            _model = s.Model;
            _timeout = s.TimeoutSeconds.ToString(CultureInfo.CurrentCulture);
            _temperature = s.Temperature.ToString("0.##", CultureInfo.CurrentCulture);
            _context = s.ContextSize.ToString(CultureInfo.CurrentCulture);
            _gpu = s.GpuLayers.ToString(CultureInfo.CurrentCulture);
            _threads = s.Threads.ToString(CultureInfo.CurrentCulture);
            _keepAlive = s.KeepAliveMinutes.ToString(CultureInfo.CurrentCulture);
            TestResult = null;
            foreach (var n in new[] { nameof(Mode), nameof(Endpoint), nameof(Model), nameof(Timeout), nameof(Temperature), nameof(ContextSize), nameof(GpuLayers), nameof(Threads), nameof(KeepAlive), nameof(UsesModel), nameof(ModeHelp) })
                OnPropertyChanged(n);
        }

        private bool TryBuild(out AiSettings s, out string error)
        {
            s = new AiSettings { Mode = _mode, Endpoint = (_endpoint ?? string.Empty).Trim(), Model = (_model ?? string.Empty).Trim() };
            error = null;
            string problem = null;
            bool Int(string raw, int min, int max, out int v, string name)
            {
                if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.CurrentCulture, out v) && v >= min && v <= max) return true;
                problem = $"{name} must be a whole number from {min} to {max}.";
                return false;
            }
            if (_mode != AiMode.Rules)
            {
                if (!AiSettings.IsLocalEndpoint(s.Endpoint, out var reason)) { error = reason; return false; }
                if (_mode == AiMode.Ollama && s.Model.Length == 0) { error = "Enter the Ollama model name, e.g. llama3.2:3b."; return false; }
            }
            if (!Int(_timeout, 5, 600, out int t, "Timeout") || !Int(_context, 512, 131072, out int c, "Context size") ||
                !Int(_gpu, -1, 999, out int g, "GPU layers") || !Int(_threads, 0, 256, out int th, "Threads") ||
                !Int(_keepAlive, 0, 1440, out int k, "Keep loaded"))
            {
                error = problem;
                return false;
            }
            if (!double.TryParse(_temperature, NumberStyles.Float, CultureInfo.CurrentCulture, out double temp) || temp < 0 || temp > 1.5) { error = "Temperature must be between 0 and 1.5."; return false; }
            s.TimeoutSeconds = t; s.ContextSize = c; s.GpuLayers = g; s.Threads = th; s.KeepAliveMinutes = k; s.Temperature = temp;
            return true;
        }

        private void Save()
        {
            if (!TryBuild(out var s, out var error)) { _shell.ShowBanner(BannerKind.Warning, error); return; }
            s.Save(_shell.Services.Settings);
            _shell.Chat.RefreshMode();
            _shell.RefreshMode();
            _shell.ShowBanner(BannerKind.Success, s.Mode == AiMode.Rules ? "AI chat uses the built-in rules." : $"AI chat will use {s.Mode} ({s.Model}) at {s.Endpoint}, with the built-in rules as fallback.");
        }

        private async Task TestAsync()
        {
            if (!TryBuild(out var s, out var error)) { TestResult = error; return; }
            _testing = true;
            TestResult = "Connecting...";
            try
            {
                var engine = IntentService.CreateModelEngine(s);
                using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                var models = await engine.ListModelsAsync(cts.Token);
                Models.Clear();
                foreach (var m in models) Models.Add(m);
                TestResult = models.Count == 0
                    ? $"Connected to {s.Endpoint}, but no models are installed. " + (s.Mode == AiMode.Ollama ? "Run: ollama pull llama3.2:3b" : "Start llama-server with -m model.gguf")
                    : $"Connected. {models.Count} model(s) available: {string.Join(", ", models.Take(8))}." +
                      (s.Mode == AiMode.Ollama && !models.Any(m => m.StartsWith(s.Model, StringComparison.OrdinalIgnoreCase)) ? $" \"{s.Model}\" is not installed." : string.Empty);
            }
            catch (Exception ex)
            {
                _shell.Services.Log.Info("AI connection test failed: " + ex.Message);
                TestResult = $"Could not connect to {s.Endpoint}. Is {(s.Mode == AiMode.Ollama ? "Ollama" : "llama-server")} running? ({ex.GetBaseException().Message})";
            }
            finally
            {
                _testing = false;
                CommandManager.InvalidateRequerySuggested();
            }
        }
    }
}
