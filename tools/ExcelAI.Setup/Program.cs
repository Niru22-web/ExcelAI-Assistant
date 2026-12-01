using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Utilities;
using ExcelAI.Formulas;
using ExcelAI.LocalAI;
using ExcelAI.Storage;
using Microsoft.Win32;

namespace ExcelAI.Setup
{
    /// <summary>
    /// Installation helper shipped with the add-in.
    ///   init-db      create/upgrade the local SQLite database and load the formula library (run by the installer)
    ///   check        report prerequisites, registration, database and local AI status
    ///   setup-ai     optional: download a local model with Ollama and switch the assistant to it
    ///   purge        delete the assistant's local data (settings, history, logs) after confirmation
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            string cmd = args.Length > 0 ? args[0].ToLowerInvariant() : "check";
            bool quiet = args.Contains("--quiet");
            try
            {
                switch (cmd)
                {
                    case "init-db": return InitDb(quiet);
                    case "check": return Check();
                    case "setup-ai": return SetupAi(args.Skip(1).FirstOrDefault(a => !a.StartsWith("--")) ?? "llama3.2:3b");
                    case "purge": return Purge();
                    default:
                        Console.WriteLine("Usage: ExcelAI.Setup.exe init-db | check | setup-ai [model] | purge");
                        return 1;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Error: " + ex.Message);
                if (!quiet) Pause();
                return 3;
            }
        }

        private static int InitDb(bool quiet)
        {
            var log = new FileLogger(AppPaths.LogDirectory);
            var db = new SqliteDatabase(AppPaths.DatabasePath, log);
            var settings = new SqliteSettingsStore(db);
            var functions = FunctionLibrary.LoadEmbedded();
            new SqliteFormulaLibraryStore(db).SeedBuiltIn(functions, "setup-" + typeof(Program).Assembly.GetName().Version + "-" + functions.Count, settings);
            log.Info("Database initialized by setup at " + AppPaths.DatabasePath);
            if (!quiet) Console.WriteLine($"Database ready: {AppPaths.DatabasePath} ({functions.Count} functions in the formula library).");
            return 0;
        }

        private static int Check()
        {
            int problems = 0;
            void Line(bool ok, string text) { Console.WriteLine((ok ? "[ OK ] " : "[FAIL] ") + text); if (!ok) problems++; }
            void Info(string text) => Console.WriteLine("[INFO] " + text);

            int release = (int)(Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")?.GetValue("Release") ?? 0);
            Line(release >= 528040, $".NET Framework 4.8 or later (release {release})");

            string excel = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe")?.GetValue(null) as string;
            Line(!string.IsNullOrEmpty(excel) && File.Exists(excel), "Microsoft Excel: " + (excel ?? "not found"));
            var c2r = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration");
            if (c2r != null) Info($"Office {c2r.GetValue("VersionToReport")} ({c2r.GetValue("Platform")}), Click-to-Run");

            string vsto = (Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R")?.GetValue("Version")
                           ?? RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry32).OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R")?.GetValue("Version")) as string;
            if (vsto != null) Line(true, "VSTO runtime " + vsto);
            else Info("VSTO runtime not registered separately (Microsoft 365 / Office 2016+ include it). If the add-in does not load, install the Visual Studio 2010 Tools for Office Runtime.");

            var addin = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\Excel\Addins\ExcelAI.AddIn");
            string manifest = addin?.GetValue("Manifest") as string;
            Line(addin != null, "Registered with Excel for this user" + (manifest != null ? ": " + manifest : string.Empty));
            if (addin != null)
            {
                int behavior = Convert.ToInt32(addin.GetValue("LoadBehavior") ?? 0);
                Line(behavior == 3, $"LoadBehavior = {behavior} (3 = load at startup). " + (behavior == 2 ? "Excel disabled it after an error: re-enable it under File > Options > Add-ins > COM Add-ins." : string.Empty));
                string path = manifest?.Split('|')[0].Replace("file:///", string.Empty);
                if (path != null) Line(File.Exists(path), "Manifest file exists");
            }
            var disabled = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems");
            if (disabled != null && disabled.ValueCount > 0) Info($"Excel has {disabled.ValueCount} disabled item(s); check File > Options > Add-ins > Disabled Items if the tab is missing.");

            try
            {
                var db = new SqliteDatabase(AppPaths.DatabasePath);
                Line(true, "Database " + db.Path);
            }
            catch (Exception ex) { Line(false, "Database: " + ex.Message); }
            Info("Logs: " + AppPaths.LogDirectory);

            var ai = AiSettings.Load(new SqliteSettingsStore(new SqliteDatabase(AppPaths.DatabasePath)));
            Info($"AI chat mode: {ai.Mode}" + (ai.Mode == AiMode.Rules ? " (built-in rules)" : $" ({ai.Model} at {ai.Endpoint})"));
            if (ai.Mode != AiMode.Rules)
            {
                try
                {
                    using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(5));
                    var models = IntentService.CreateModelEngine(ai).ListModelsAsync(cts.Token).GetAwaiter().GetResult();
                    Line(models.Count > 0, $"Local AI server reachable, models: {string.Join(", ", models)}");
                }
                catch (Exception ex) { Line(false, "Local AI server not reachable (" + ex.GetBaseException().Message + "). The assistant falls back to built-in rules."); }
            }
            Console.WriteLine(problems == 0 ? "\nEverything looks fine." : $"\n{problems} problem(s) found.");
            Pause();
            return problems == 0 ? 0 : 2;
        }

        private static int SetupAi(string model)
        {
            Console.WriteLine("Optional local AI for the Excel AI Assistant");
            Console.WriteLine("The assistant works without it. A local model only helps it understand freer wording; no data leaves this computer.\n");
            string ollama = FindOllama();
            if (ollama == null)
            {
                Console.WriteLine("Ollama is not installed. Install it from https://ollama.com (one-time download), then run this shortcut again.");
                Console.WriteLine("Alternatively start llama.cpp's llama-server and choose it under Excel AI > Settings > Local AI.");
                Pause();
                return 2;
            }
            Console.WriteLine($"Ollama found: {ollama}");
            Console.Write($"Download the model \"{model}\" now (needs internet once; about 2 GB for llama3.2:3b)? [y/N] ");
            if (!string.Equals(Console.ReadLine()?.Trim(), "y", StringComparison.OrdinalIgnoreCase)) { Console.WriteLine("Skipped."); return 0; }
            var p = Process.Start(new ProcessStartInfo(ollama, "pull " + model) { UseShellExecute = false });
            p.WaitForExit();
            if (p.ExitCode != 0) { Console.WriteLine("The download did not complete (exit code " + p.ExitCode + ")."); Pause(); return 3; }

            var settings = new SqliteSettingsStore(new SqliteDatabase(AppPaths.DatabasePath));
            var ai = AiSettings.Load(settings);
            ai.Mode = AiMode.Ollama;
            ai.Model = model;
            ai.Endpoint = AiSettings.DefaultEndpoint(AiMode.Ollama);
            ai.Save(settings);
            Console.WriteLine($"\nDone. The AI chat now uses {model} through Ollama (restart Excel or reopen Settings to see it).");
            Pause();
            return 0;
        }

        private static string FindOllama()
        {
            var candidates = new[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Programs\Ollama\ollama.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Ollama\ollama.exe")
            };
            foreach (var c in candidates) if (File.Exists(c)) return c;
            foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? string.Empty).Split(';'))
            {
                try { var f = Path.Combine(dir.Trim(), "ollama.exe"); if (File.Exists(f)) return f; } catch (ArgumentException) { }
            }
            return null;
        }

        private static int Purge()
        {
            Console.Write($"Delete all Excel AI Assistant data in {AppPaths.DataDirectory} (settings, history, logs)? Workbooks are not affected. [y/N] ");
            if (!string.Equals(Console.ReadLine()?.Trim(), "y", StringComparison.OrdinalIgnoreCase)) { Console.WriteLine("Nothing deleted."); return 0; }
            System.Data.SQLite.SQLiteConnection.ClearAllPools();
            Directory.Delete(AppPaths.DataDirectory, recursive: true);
            Console.WriteLine("Deleted.");
            return 0;
        }

        private static void Pause()
        {
            if (Console.IsInputRedirected) return;
            Console.WriteLine("\nPress Enter to close.");
            Console.ReadLine();
        }
    }
}
