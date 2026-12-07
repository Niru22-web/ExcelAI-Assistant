using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Models;
using ExcelAI.UI;
using ExcelAI.UI.Infrastructure;
using ExcelAI.UI.ViewModels;
using ExcelAI.UI.Views;

namespace ExcelAI.UIPreview
{
    /// <summary>
    /// Developer tool. Renders each task-pane page to a PNG using a fake in-memory Excel host,
    /// so the WPF layout can be reviewed without Excel. Not shipped with the add-in.
    /// Usage: ExcelAI.UIPreview.exe [outputFolder]
    /// </summary>
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            string outDir = args.Length > 0 ? args[0] : Path.Combine(Environment.CurrentDirectory, "ui-preview");
            Directory.CreateDirectory(outDir);

            var host = new FakeHost(PreviewData.Sales(1500));
            var services = new AssistantServices(host, new MemSettings(), new MemHistory(), null, null, new SilentDialogs());
            var shell = new ShellViewModel(services);

            var region = host.ResolveDataRegion();
            var snapshot = host.Snapshot;
            var profile = services.Profiler.Profile(snapshot);
            var recs = services.Recommendations.Recommend(profile, new RecommendationContext { Capabilities = services.Capabilities, TargetSheet = "Data" });
            shell.SetAnalysis(profile, recs, snapshot);
            services.Record("analysis", $"Analyzed {region}", "1,500 rows", true);
            services.Record("pivot", "Created Center-wise Amount", "Rows: Center", true);

            Render(shell, Page.Home, Path.Combine(outDir, "1-home.png"));
            Render(shell, Page.Data, Path.Combine(outDir, "2-data.png"));

            shell.Formulas.Request = "total amount for Pune where status is Paid";
            ((System.Windows.Input.ICommand)shell.Formulas.GenerateCommand).Execute(null);
            Pump();
            Render(shell, Page.Formulas, Path.Combine(outDir, "3-formulas.png"));

            shell.Formulas.ExplainText("=IFERROR(VLOOKUP(A2,Data!$A$2:$G$1501,6,FALSE),0)");
            Render(shell, Page.Formulas, Path.Combine(outDir, "4-explain.png"), skipNavigate: true);

            var monthly = shell.Recommendations.First(r => r.Pivot != null && r.Title.StartsWith("Monthly"));
            shell.PivotTables.OpenSpec(monthly.Pivot, monthly.Explanation);
            Render(shell, Page.PivotTables, Path.Combine(outDir, "5-pivot.png"));
            Render(shell, Page.Settings, Path.Combine(outDir, "6-settings.png"));

            // Fresh shell so views rendered above (still bound to the first shell) are not involved.
            var shell2 = new ShellViewModel(services);
            shell2.SetAnalysis(profile, recs, snapshot);
            var report = shell2.Recommendations.First(r => r.Report != null && r.Report.Kind == ReportKind.CategoryPerformance);
            shell2.Navigate(Page.Reports);
            Console.WriteLine("opening report");
            var open = shell2.Reports.OpenAsync(report);
            while (!open.IsCompleted) Pump();
            Console.WriteLine("opened: " + shell2.Reports.HasDocument + " tables=" + shell2.Reports.Tables.Count);
            Render(shell2, Page.Reports, Path.Combine(outDir, "7-reports.png"), skipNavigate: true);

            // Regression: Excel shows one task pane per workbook window, all bound to one view model.
            // The first shell still has six live views from the renders above; opening a report and
            // switching modes must not make them fight over shared state.
            shell.Navigate(Page.Reports);
            var open2 = shell.Reports.OpenAsync(shell.Recommendations.First(r => r.Report != null));
            while (!open2.IsCompleted) Pump();
            shell.Reports.SetModeCommand.Execute("Values");
            Pump();
            shell.Reports.SetModeCommand.Execute("Live");
            shell.Reports.Category = shell.Reports.CategoryOptions.Last();
            var t0 = DateTime.Now;
            while (shell.IsBusy && DateTime.Now - t0 < TimeSpan.FromSeconds(20)) Pump();
            Console.WriteLine("multi-view report check passed");

            var shell3 = new ShellViewModel(services);
            shell3.SetAnalysis(profile, recs, snapshot);
            shell3.Navigate(Page.Dashboard);
            shell3.Dashboard.Open(shell3.Recommendations.First(r => r.Dashboard != null));
            t0 = DateTime.Now;
            while (shell3.Dashboard.Charts.Count == 0 && DateTime.Now - t0 < TimeSpan.FromSeconds(20)) Pump();
            Render(shell3, Page.Dashboard, Path.Combine(outDir, "8-dashboard.png"), skipNavigate: true);

            // Same shared-view-model regression for the dashboard designer.
            shell.Navigate(Page.Dashboard);
            shell.Dashboard.Open(shell.Recommendations.First(r => r.Dashboard != null));
            shell.Dashboard.Slicers[0].IsSelected = !shell.Dashboard.Slicers[0].IsSelected;
            shell.Dashboard.Category = shell.Dashboard.CategoryOptions.Last();
            shell.Dashboard.UseTimeline = false;
            t0 = DateTime.Now;
            while (DateTime.Now - t0 < TimeSpan.FromSeconds(2)) Pump();
            Console.WriteLine("multi-view dashboard check passed");

            var shell4 = new ShellViewModel(services);
            shell4.SetAnalysis(profile, recs, snapshot);
            shell4.Navigate(Page.Clean);
            shell4.Clean.RemoveDuplicates = true;
            shell4.Clean.Case = Core.Models.TextCase.Proper;
            ((System.Windows.Input.ICommand)shell4.Clean.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!shell4.Clean.HasPlan && DateTime.Now - t0 < TimeSpan.FromSeconds(20)) Pump();
            Console.WriteLine("cleaning plan: " + shell4.Clean.PlanSummary);
            Render(shell4, Page.Clean, Path.Combine(outDir, "9-clean.png"), skipNavigate: true);
            Render(shell4, Page.Automate, Path.Combine(outDir, "10-automate.png"));

            // Shared-view-model regression for the cleaning page.
            shell.Navigate(Page.Clean);
            foreach (var o in shell.Clean.Trim) o.IsSelected = !o.IsSelected;
            shell.Clean.RemoveBlankRows = !shell.Clean.RemoveBlankRows;
            shell.Clean.Case = Core.Models.TextCase.Upper;
            t0 = DateTime.Now;
            while (DateTime.Now - t0 < TimeSpan.FromSeconds(1)) Pump();
            Console.WriteLine("multi-view cleaning check passed");

            var shell5 = new ShellViewModel(services);
            shell5.SetAnalysis(profile, recs, snapshot);
            shell5.Navigate(Page.Chat);
            foreach (var q in new[] { "Show me center-wise revenue", "Find Txn ID where Void and Refund both exist", "total amount for Pune where status is Paid" })
            {
                shell5.Chat.Input = q;
                ((System.Windows.Input.ICommand)shell5.Chat.SendCommand).Execute(null);
                t0 = DateTime.Now;
                while ((shell5.IsBusy || shell5.Chat.Messages.Count(m => m.IsUser) > shell5.Chat.Messages.Count(m => !m.IsUser) - 1) && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            }
            foreach (var m in shell5.Chat.Messages.Reverse()) Console.WriteLine((m.IsUser ? "USER: " : "BOT:  ") + m.Text?.Split('\n')[0] + (m.Caption != null ? "  [" + m.Caption + "]" : string.Empty));
            Render(shell5, Page.Chat, Path.Combine(outDir, "11-chat.png"), skipNavigate: true);

            var shell6 = new ShellViewModel(services);
            shell6.Navigate(Page.Reconcile);
            shell6.Reconcile.SheetA = "Jan";
            shell6.Reconcile.SheetB = "Feb";
            t0 = DateTime.Now;
            while (shell6.Reconcile.Columns.Count == 0 && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("reconcile mapping: " + string.Join(", ", shell6.Reconcile.Columns.Select(c => c.ColumnA + "->" + c.ColumnB + (c.IsKey ? "[key]" : c.IsCompare ? "[cmp]" : ""))));
            Render(shell6, Page.Reconcile, Path.Combine(outDir, "13-reconcile-setup.png"), skipNavigate: true);
            shell6.Reconcile.Columns.Single(c => c.ColumnA == "Status").IsCompare = true;
            ((System.Windows.Input.ICommand)shell6.Reconcile.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!shell6.Reconcile.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("reconcile result: " + shell6.Reconcile.ResultText + " " + string.Join(" / ", shell6.Reconcile.SummaryLines));
            Render(shell6, Page.Reconcile, Path.Combine(outDir, "14-reconcile-result.png"), skipNavigate: true);
            // Shared view model: a second pane on the same shell while the mapping changes.
            var second = new MainView { DataContext = shell6 };
            second.Measure(new Size(430, 1500)); second.Arrange(new Rect(0, 0, 430, 1500));
            var status = shell6.Reconcile.Columns.Single(c => c.ColumnA == "Status");
            status.IsKey = true; status.IsKey = false; status.ColumnB = "UTR"; status.ColumnB = "Status";
            shell6.Reconcile.LoadSheets();
            t0 = DateTime.Now;
            while (DateTime.Now - t0 < TimeSpan.FromSeconds(1)) Pump();
            Console.WriteLine("multi-view reconcile check passed: " + shell6.Reconcile.SheetA + " vs " + shell6.Reconcile.SheetB);

            // Columns of both sheets: B-only columns are listed, pairing moves a column between lines, Show works for B-only columns.
            string Map(ReconcileViewModel r) => string.Join(", ", r.Columns.Select(c => c.ColumnA + "->" + c.ColumnB + (c.IsKey ? "[key]" : c.IsCompare ? "[cmp]" : c.IsShow ? "[show]" : "")));
            var rv = shell6.Reconcile;
            Console.WriteLine("both-sheet mapping: " + Map(rv));
            var st = rv.Columns.Single(c => c.ColumnA == "Status");
            st.ColumnB = "UTR";
            Pump();
            Console.WriteLine("after Status->UTR: " + Map(rv));
            if (rv.Columns.Count(c => c.HasB && c.ColumnB == "UTR") != 1 || !rv.Columns.Any(c => !c.HasA && c.ColumnB == "Status")) throw new Exception("remapping did not move the columns");
            st.ColumnB = "Status";
            Pump();
            var utr = rv.Columns.Single(c => !c.HasA && c.ColumnB == "UTR");
            if (rv.Columns.Count(c => c.HasB && c.ColumnB == "Status") != 1) throw new Exception("Status listed twice");
            utr.IsShow = true;
            ((System.Windows.Input.ICommand)rv.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!rv.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("after restore + show UTR (B only): " + Map(rv) + " | " + rv.ResultText + " | show=" + string.Join(",", rv.BuildSpec().Show.Select(x => (x.A ?? "-") + "/" + (x.B ?? "-"))));
            Render(shell6, Page.Reconcile, Path.Combine(outDir, "13b-reconcile-both-columns.png"), skipNavigate: true);

            services.Settings.Set("ai.mode", "Ollama");
            Render(shell5, Page.Settings, Path.Combine(outDir, "12-settings-ai.png"));

            // Rule-based records (one sheet) and Column Split.
            var shell7 = new ShellViewModel(services);
            shell7.Reconcile.UseSheetB = false;
            shell7.Reconcile.UseRules = true;
            shell7.Navigate(Page.Reconcile);
            shell7.Reconcile.SheetA = "FIN 14";
            t0 = DateTime.Now;
            while (!shell7.Reconcile.Rules.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            while (shell7.Reconcile.Rules.Rules.Count > 0) shell7.Reconcile.Rules.RemoveRuleCommand.Execute(shell7.Reconcile.Rules.Rules[0]);
            foreach (var s in shell7.Reconcile.Rules.Suggestions.Where(x => x.Value.StartsWith("Billing Adjustment C", StringComparison.Ordinal) && x.Value.EndsWith("Billing Error", StringComparison.Ordinal)).ToList())
                shell7.Reconcile.Rules.AddSuggestionCommand.Execute(s);
            foreach (var r in shell7.Reconcile.Rules.Rules) r.EntryBy = "ASA";
            Console.WriteLine("rule reco: item=" + shell7.Reconcile.Rules.ItemColumn + " entry=" + shell7.Reconcile.Rules.EntryByColumn + " rules=" + string.Join(" | ", shell7.Reconcile.Rules.Rules.Select(r => r.ToRule().Label)));
            ((System.Windows.Input.ICommand)shell7.Reconcile.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!shell7.Reconcile.Rules.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("rule reco result: " + shell7.Reconcile.Rules.ResultText + " " + string.Join(" / ", shell7.Reconcile.Rules.SummaryLines) + " | " + string.Join(" | ", shell7.Reconcile.Rules.Rules.Select(r => r.Counts)));
            Render(shell7, Page.Reconcile, Path.Combine(outDir, "15-rule-reco.png"), skipNavigate: true);

            // Both criteria: the rules pick the FIN 14 records that are matched with Bank 14.
            shell7.Reconcile.UseSheetB = true;
            shell7.Reconcile.SheetB = "Bank 14";
            t0 = DateTime.Now;
            while (shell7.Reconcile.Columns.Count == 0 && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("combined mapping: " + string.Join(", ", shell7.Reconcile.Columns.Select(c => c.ColumnA + "->" + c.ColumnB + (c.IsKey ? "[key]" : c.IsCompare ? "[cmp]" : ""))) + " | " + shell7.Reconcile.MethodText);
            ((System.Windows.Input.ICommand)shell7.Reconcile.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!shell7.Reconcile.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("combined result: " + shell7.Reconcile.ResultText + " " + string.Join(" / ", shell7.Reconcile.SummaryLines) + " | " + string.Join(" | ", shell7.Reconcile.Warnings) + " | " + string.Join(" | ", shell7.Reconcile.Rules.Rules.Select(r => r.Counts)));
            Render(shell7, Page.Reconcile, Path.Combine(outDir, "18-reconcile-combined.png"), skipNavigate: true);

            shell7.Navigate(Page.Split);
            shell7.Split.Sheet = "FIN 14";
            t0 = DateTime.Now;
            while (!shell7.Split.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            shell7.Split.Column = "Entry By";
            Console.WriteLine("split preview: " + shell7.Split.PreviewText + " values=" + string.Join(", ", shell7.Split.VisibleValues.Select(v => v.Value + " " + v.Count)));
            shell7.Split.ToFiles = true;
            shell7.Split.Zip = true;
            Render(shell7, Page.Split, Path.Combine(outDir, "16-split.png"), skipNavigate: true);
            Render(shell7, Page.Automate, Path.Combine(outDir, "17-automate-format.png"));

            // Aging analysis.
            shell7.Navigate(Page.Aging);
            shell7.Aging.Sheet = "Receivables";
            t0 = DateTime.Now;
            while (!shell7.Aging.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine($"aging setup: date={shell7.Aging.DateColumn} due={shell7.Aging.IsDueDate} amount={shell7.Aging.AmountColumn} group={shell7.Aging.GroupColumn} status={shell7.Aging.StatusColumn} | {shell7.Aging.StatusText} | {shell7.Aging.MethodText}");
            Render(shell7, Page.Aging, Path.Combine(outDir, "19-aging-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)shell7.Aging.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!shell7.Aging.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("aging banner: " + shell7.BannerText + " busy=" + shell7.IsBusy + " text=" + shell7.BusyText);
            Console.WriteLine("aging result: " + shell7.Aging.ResultText + " | " + shell7.Aging.KeyText + " | " + string.Join(", ", shell7.Aging.Lines.Select(l => l.Bucket + " " + l.Records + " " + l.Amount)) + " | groups " + shell7.Aging.GroupLines.Count + " | " + string.Join(" | ", shell7.Aging.Warnings));
            Render(shell7, Page.Aging, Path.Combine(outDir, "20-aging-result.png"), skipNavigate: true);
            shell7.Aging.Buckets = "30, abc";
            ((System.Windows.Input.ICommand)shell7.Aging.PreviewCommand).Execute(null);
            Pump();
            Console.WriteLine("aging bad buckets: " + shell7.BannerText + " hasResult=" + shell7.Aging.HasResult);
            shell7.Aging.Buckets = "30, 60, 90, 180";

            // Text extraction.
            shell7.Navigate(Page.Extract);
            shell7.Extract.Sheet = "Bank Stmt";
            t0 = DateTime.Now;
            while (!shell7.Extract.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            while (shell7.Extract.CustomFields.Count > 0) shell7.Extract.CustomFields[0].RemoveCommand.Execute(null);
            Console.WriteLine("extract all: " + string.Join(", ", shell7.Extract.BuiltIns.Select(b => b.Name + " " + b.Found + (b.IsSelected ? "[x]" : ""))));
            Console.WriteLine("extract setup: column=" + shell7.Extract.Column + " ticked=" + string.Join(", ", shell7.Extract.BuiltIns.Where(b => b.IsSelected).Select(b => b.Name + " " + b.Found)) + " | " + shell7.Extract.SelectionText);
            shell7.Extract.AddCustomCommand.Execute(null);
            var party = shell7.Extract.CustomFields[0];
            party.Type = CustomFieldItem.TypePart; party.Name = "Party"; party.Arg1 = "/"; party.Arg2 = "3";
            Render(shell7, Page.Extract, Path.Combine(outDir, "21-extract-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)shell7.Extract.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!shell7.Extract.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("extract result: " + shell7.Extract.ResultText + " " + string.Join(", ", shell7.Extract.FoundLines) + " | first: " + string.Join(" ; ", shell7.Extract.PreviewRows.First().Values.Select(v => v.Name + "=" + v.Value)) + " | banner=" + shell7.BannerText);
            Render(shell7, Page.Extract, Path.Combine(outDir, "22-extract-preview.png"), skipNavigate: true);
            party.Type = CustomFieldItem.TypePattern; party.Arg1 = "(";
            ((System.Windows.Input.ICommand)shell7.Extract.PreviewCommand).Execute(null);
            Pump();
            Console.WriteLine("extract bad pattern: " + shell7.BannerText);
            shell7.Extract.CustomFields[0].RemoveCommand.Execute(null);

            // Bank reconciliation: amount and date matching on the Reconcile page.
            var shell8 = new ShellViewModel(services);
            shell8.Reconcile.UseRules = false;
            shell8.Reconcile.UseSheetB = true;
            shell8.Reconcile.ByAmount = true;

            // GST reconciliation: purchase register vs GSTR-2B.
            var shell9 = new ShellViewModel(services);
            shell9.Reconcile.UseRules = false;
            shell9.Reconcile.UseSheetB = true;
            shell9.Reconcile.ByGst = true;
            shell9.Navigate(Page.Reconcile);
            shell9.Reconcile.SheetA = "Purchase Register";
            shell9.Reconcile.SheetB = "GSTR-2B";
            t0 = DateTime.Now;
            while ((!shell9.Reconcile.Gst.HasTables || shell9.Reconcile.Gst.NameB != "GSTR-2B") && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            var gv = shell9.Reconcile.Gst;
            Console.WriteLine("gst setup: " + string.Join(", ", gv.Fields.Select(f => f.Label + "=" + f.A + "|" + f.B)) + " | " + gv.SetupText + " | " + shell9.Reconcile.MethodText);
            Render(shell9, Page.Reconcile, Path.Combine(outDir, "25-gst-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)shell9.Reconcile.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!gv.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("gst result: " + gv.ResultText + " | " + string.Join(" / ", gv.SummaryLines) + " | " + string.Join("; ", gv.Problems.Select(p => p.Status + " " + p.Invoice + " " + p.Reason + " " + p.TaxDifference)) + " | suppliers " + gv.Suppliers.Count + " | " + string.Join(" | ", gv.Warnings) + " | banner=" + shell9.BannerText
                + " | create=" + ((System.Windows.Input.ICommand)shell9.Reconcile.CreateCommand).CanExecute(null));
            Render(shell9, Page.Reconcile, Path.Combine(outDir, "26-gst-result.png"), skipNavigate: true);
            shell9.Reconcile.ByKey = true;

            // Budget vs actual.
            var shell10 = new ShellViewModel(services);
            shell10.Navigate(Page.Budget);
            shell10.Budget.ActualSheet = "Expenses";
            shell10.Budget.BudgetSheet = "Budget FY27";
            t0 = DateTime.Now;
            while ((!shell10.Budget.HasTables || shell10.Budget.BudgetSheet != "Budget FY27" || shell10.Budget.ActualSheet != "Expenses") && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            t0 = DateTime.Now;
            while (!shell10.Budget.IsReady && DateTime.Now - t0 < TimeSpan.FromSeconds(5)) Pump();
            var bv = shell10.Budget;
            Console.WriteLine($"budget setup: {bv.Group1A}|{bv.Group1B} amount={bv.ActualAmount} date={bv.ActualDate} months={bv.LayoutMonths} {bv.MonthColumnsText} period={bv.FromMonth}..{bv.ToMonth} expense={bv.IsExpense} ready={bv.IsReady}");
            Render(shell10, Page.Budget, Path.Combine(outDir, "27-budget-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)bv.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!bv.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("budget result: " + bv.ResultText + " | " + bv.TotalsText + " | " + string.Join(" / ", bv.StatusLines) + " | " + string.Join("; ", bv.Lines.Select(l => l.Name + " " + l.Percent + " " + l.Status)) + " | months " + bv.Months.Count + " | " + string.Join(" | ", bv.Warnings) + " | banner=" + shell10.BannerText
                + " | create=" + ((System.Windows.Input.ICommand)bv.CreateCommand).CanExecute(null));
            Render(shell10, Page.Budget, Path.Combine(outDir, "28-budget-result.png"), skipNavigate: true);

            // Forecast: per center, auto method.
            var shellF = new ShellViewModel(services);
            shellF.Navigate(Page.Forecast);
            var fc = shellF.Forecast;
            fc.Sheet = "Sales History";
            t0 = DateTime.Now;
            while ((!fc.HasTable || fc.Sheet != "Sales History") && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine($"forecast setup: date={fc.DateColumn} value={fc.ValueColumn} group={fc.GroupColumn} ready={fc.IsReady} | {fc.LoadedText}");
            fc.GroupColumn = "Center";
            Render(shellF, Page.Forecast, Path.Combine(outDir, "50-forecast-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)fc.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!fc.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("forecast result: " + fc.ResultText + " | series " + string.Join(",", fc.SeriesNames) + " | methods " + string.Join("; ", fc.Methods.Select(m => m.Method + " " + m.Accuracy + " " + m.Result)) + " | rows " + fc.Rows.Count + " | " + string.Join(" | ", fc.Warnings) + " | banner=" + shellF.BannerText);
            Render(shellF, Page.Forecast, Path.Combine(outDir, "51-forecast-result.png"), skipNavigate: true);

            // Chat: trend, follow-up, comparison, which-highest, forecast.
            System.Threading.SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());   // as in Excel: continuations return to the UI thread
            var shellC = new ShellViewModel(services);
            shellC.SetAnalysis(profile, recs, snapshot);
            shellC.Navigate(Page.Chat);
            void AskChat(string q)
            {
                int before = shellC.Chat.Messages.Count;
                shellC.Chat.Input = q;
                ((System.Windows.Input.ICommand)shellC.Chat.SendCommand).Execute(null);
                var t1 = DateTime.Now;
                while ((shellC.IsBusy || shellC.Chat.Messages.Count < before + 2) && DateTime.Now - t1 < TimeSpan.FromSeconds(20)) Pump();
                var r = shellC.Chat.Messages[0];
                Console.WriteLine("CHAT> " + q + "\n" + r.Text + "\n  [" + r.Caption + "] suggestions: " + string.Join(" / ", r.Suggestions) + " | buttons: " + string.Join(" / ", r.Buttons.Select(b => b.Label)) + " | table rows: " + (r.Table?.Count ?? 0));
            }
            AskChat("Monthly trend of amount");
            AskChat("now only for Pune");
            Render(shellC, Page.Chat, Path.Combine(outDir, "52-chat-trend.png"), skipNavigate: true);
            AskChat("Compare amount this month vs last month by center");
            AskChat("which center has the highest amount?");
            Render(shellC, Page.Chat, Path.Combine(outDir, "53-chat-compare.png"), skipNavigate: true);
            AskChat("Forecast amount for the next 6 months");
            Render(shellC, Page.Chat, Path.Combine(outDir, "54-chat-forecast.png"), skipNavigate: true);
            AskChat("same by center");
            AskChat("what about the average?");

            // Filter records.
            var shell11 = new ShellViewModel(services);
            shell11.Navigate(Page.Filter);
            shell11.Filter.Sheet = "Receivables";
            t0 = DateTime.Now;
            while (!shell11.Filter.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            var fv = shell11.Filter;
            var c1 = fv.Conditions[0];
            Console.WriteLine("filter first condition: " + c1.Column + " | hint " + c1.Hint);
            c1.Column = "Status"; c1.Operator = "is one of"; c1.Value = "Pending, Partially Paid";
            fv.AddConditionCommand.Execute(null);
            var c2 = fv.Conditions[1];
            c2.Column = "Balance"; c2.Operator = "greater than / after"; c2.Value = "20000";
            fv.AddConditionCommand.Execute(null);
            var c3 = fv.Conditions[2];
            c3.Column = "Bill Date"; c3.Operator = "between";
            c3.Value = DateTime.Today.AddDays(-200).ToString("dd-MM-yyyy"); c3.Value2 = DateTime.Today.ToString("dd-MM-yyyy");
            Console.WriteLine("filter hints: " + c2.Hint + " | " + c3.Hint + " | " + fv.DescriptionText);
            fv.SaveName = "Big open bills";
            fv.SaveCommand.Execute(null);
            Render(shell11, Page.Filter, Path.Combine(outDir, "29-filter-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)fv.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!fv.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("filter result: " + fv.ResultText + " | " + string.Join(" / ", fv.CountLines) + " | " + fv.SampleRows.FirstOrDefault() + " | saved=" + string.Join(",", fv.SavedFilters) + " | banner=" + shell11.BannerText);
            Render(shell11, Page.Filter, Path.Combine(outDir, "30-filter-result.png"), skipNavigate: true);
            fv.Conditions[2].RemoveCommand.Execute(null);
            fv.SelectedSaved = "Big open bills";
            Console.WriteLine("filter reloaded: " + fv.Conditions.Count + " conditions | " + fv.DescriptionText);
            fv.DeleteSavedCommand.Execute(null);
            Console.WriteLine("filter saved after delete: " + fv.SavedFilters.Count);

            // Format many sheets.
            var shell12 = new ShellViewModel(services);
            shell12.Navigate(Page.Format);
            var fm = shell12.Format;
            fm.SelectNoneCommand.Execute(null);
            foreach (var item in fm.Sheets.Where(x => x.Name == "Expenses" || x.Name == "Receivables" || x.Name == "Bank Stmt")) item.IsSelected = true;
            fm.UseFolder = true;
            var built = fm.BuildFormat();
            Console.WriteLine($"format setup: sheets={fm.Sheets.Count} ticked={fm.Sheets.Count(x => x.IsSelected)} | {fm.SelectionText} | {fm.FilesText} | font={built.FontName} {built.FontSize} fill={built.HeaderFill:X} amount={built.AmountFormat} borders={built.BorderStyle}");
            Render(shell12, Page.Format, Path.Combine(outDir, "31-format-sheets.png"), skipNavigate: true);

            // Payroll.
            var shell13 = new ShellViewModel(services);
            shell13.Navigate(Page.Payroll);
            shell13.Payroll.Sheet = "Salary";
            t0 = DateTime.Now;
            while (!shell13.Payroll.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            var pv = shell13.Payroll;
            Console.WriteLine($"payroll setup: emp={pv.EmployeeColumn} id={pv.IdColumn} basic={pv.BasicColumn} lop={pv.LopColumn} earnings={string.Join(",", pv.Earnings.Where(e => e.IsSelected).Select(e => e.Name))} ded={string.Join(",", pv.Deductions.Where(e => e.IsSelected).Select(e => e.Name))} pt={pv.PtState}");
            Render(shell13, Page.Payroll, Path.Combine(outDir, "32-payroll-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)pv.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!pv.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("payroll result: " + pv.ResultText + " | " + pv.TotalsText + " | " + string.Join("; ", pv.Rows.Select(r => r.Employee + " " + r.Net)) + " | banner=" + shell13.BannerText);
            Render(shell13, Page.Payroll, Path.Combine(outDir, "33-payroll-result.png"), skipNavigate: true);

            // Email reports.
            shell13.Navigate(Page.Email);
            var ev = shell13.Email;
            ev.Sheet = "Receivables";
            t0 = DateTime.Now;
            while (!ev.HasTable && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            ev.SplitColumn = "Customer";
            ev.FromSheet = true;
            ev.RecipientSheet = "Center Contacts";
            t0 = DateTime.Now;
            while (!ev.CanPrepare && DateTime.Now - t0 < TimeSpan.FromSeconds(5)) Pump();
            Console.WriteLine($"email setup: split={ev.SplitColumn} key={ev.RecipientKey} to={ev.RecipientEmail} name={ev.RecipientName} amount={ev.AmountColumn} outlook={ev.OutlookAvailable} create={ev.CreateText}");
            ((System.Windows.Input.ICommand)ev.PrepareCommand).Execute(null);
            t0 = DateTime.Now;
            while (!ev.HasPlan && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("email plan: " + ev.ResultText?.Replace("\n", " / ") + " | " + string.Join("; ", ev.Emails.Select(e => e.Value + "=" + e.To + "(" + e.Status + ")")) + " | " + string.Join(" | ", ev.Warnings));
            Render(shell13, Page.Email, Path.Combine(outDir, "34-email.png"), skipNavigate: true);

            // Lookup, compare, stock, audit.
            var shell14 = new ShellViewModel(services);
            shell14.Navigate(Page.Lookup);
            var lk = shell14.Lookup;
            lk.TargetSheet = "Bills"; lk.SourceSheet = "Rates";
            t0 = DateTime.Now;
            while (!lk.HasTables && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            lk.AsOf = true;
            Console.WriteLine($"lookup setup: keys={string.Join(",", lk.Keys.Select(k => k.A + "=" + k.B))} bring={string.Join(",", lk.Bring.Where(b => b.IsSelected).Select(b => b.Name))} date={lk.DateA}>={lk.DateB} canrun={lk.CanRun}");
            ((System.Windows.Input.ICommand)lk.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!lk.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("lookup result: " + lk.ResultText + " | " + string.Join(" | ", lk.Samples) + " | " + string.Join(" | ", lk.Warnings) + " | banner=" + shell14.BannerText);
            Render(shell14, Page.Lookup, Path.Combine(outDir, "36-lookup.png"), skipNavigate: true);

            shell14.Navigate(Page.Compare);
            var cm = shell14.Compare;
            while (cm.Sources.Count > 0) cm.Sources.RemoveAt(0);
            cm.AddSourceCommand.Execute(null); cm.AddSourceCommand.Execute(null); cm.AddSourceCommand.Execute(null);
            cm.Sources[0].Sheet = "Jan"; cm.Sources[1].Sheet = "Feb"; cm.Sources[2].Sheet = "Mar";
            t0 = DateTime.Now;
            while (!cm.CanRun && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("compare setup: " + string.Join(" | ", cm.Sources.Select(s => s.Sheet + ":" + s.KeyColumn + "/" + s.ValueColumn + " " + s.Info)));
            ((System.Windows.Input.ICommand)cm.CompareCommand).Execute(null);
            t0 = DateTime.Now;
            while (!cm.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("compare result: " + cm.ResultText + " | " + string.Join(" / ", cm.StatusLines) + " | " + string.Join(" | ", cm.Problems.Take(4)) + " | banner=" + shell14.BannerText);
            Render(shell14, Page.Compare, Path.Combine(outDir, "37-compare.png"), skipNavigate: true);

            shell14.Navigate(Page.Stock);
            var stk = shell14.Stock;
            stk.BookSheet = "Stock Book"; stk.CountSheet = "Physical Count";
            t0 = DateTime.Now;
            while (!stk.CanRun && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine($"stock setup: item={stk.BookItem} desc={stk.BookDescription} movements={stk.UseMovements} op={stk.Opening} in={stk.Inward} out={stk.Outward} qty={stk.BookQty} rate={stk.Rate} | count {stk.CountItem}/{stk.CountQty}");
            ((System.Windows.Input.ICommand)stk.CheckCommand).Execute(null);
            t0 = DateTime.Now;
            while (!stk.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("stock result: " + stk.ResultText + " | " + string.Join(" / ", stk.StatusLines) + " | " + string.Join(" | ", stk.Problems) + " | banner=" + shell14.BannerText);
            Render(shell14, Page.Stock, Path.Combine(outDir, "38-stock.png"), skipNavigate: true);

            shell14.Navigate(Page.Audit);
            Console.WriteLine("audit: " + shell14.Audit.StatusText + " | rows=" + shell14.Audit.Rows.Count + " tracking=" + shell14.Audit.Tracking);
            Render(shell14, Page.Audit, Path.Combine(outDir, "39-audit.png"), skipNavigate: true);

            // SOP.
            shell14.Navigate(Page.Sop);
            var sop = shell14.Sop;
            Console.WriteLine("sop: " + sop.CountText + " | modules " + string.Join(", ", sop.Modules.Select(m => m.Label)));
            Render(shell14, Page.Sop, Path.Combine(outDir, "40-sop-list.png"), skipNavigate: true);
            sop.Show("bank");
            Render(shell14, Page.Sop, Path.Combine(outDir, "41-sop-bank.png"), skipNavigate: true);
            sop.Search = "salary";
            Console.WriteLine("sop search salary: " + string.Join(", ", sop.Items.Select(i => i.Title)) + " | " + sop.CountText);
            sop.Search = null;
            sop.Modules.First(m => m.Name == "Tools").PickCommand.Execute(null);
            Console.WriteLine("sop tools: " + string.Join(", ", sop.Items.Select(i => i.Title)));
            File.WriteAllText(Path.Combine(outDir, "sop.html"), SopViewModel.ToHtml(ExcelAI.UI.Help.SopLibrary.All));
            if (args.Length > 1) File.WriteAllText(args[1], ExcelAI.UI.Help.SopLibrary.ToMarkdown());

            // PDF import.
            shell13.Navigate(Page.Pdf);
            Render(shell13, Page.Pdf, Path.Combine(outDir, "35-pdf.png"), skipNavigate: true);
            shell8.Navigate(Page.Reconcile);
            shell8.Reconcile.SheetA = "Bank Stmt";
            shell8.Reconcile.SheetB = "Ledger";
            t0 = DateTime.Now;
            while ((!shell8.Reconcile.Bank.HasTables || shell8.Reconcile.Bank.NameB != "Ledger") && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            var bk = shell8.Reconcile.Bank;
            Console.WriteLine($"bank setup: A date={bk.DateA} amt={bk.AmountA} dr={bk.DebitA} cr={bk.CreditA} ref={bk.RefA} text={bk.TextA} | B date={bk.DateB} amt={bk.AmountB} ref={bk.RefB} text={bk.TextB} | {bk.Sign} | {bk.SignNote} | {bk.SetupText} | {shell8.Reconcile.MethodText}");
            Render(shell8, Page.Reconcile, Path.Combine(outDir, "23-bank-setup.png"), skipNavigate: true);
            ((System.Windows.Input.ICommand)shell8.Reconcile.PreviewCommand).Execute(null);
            t0 = DateTime.Now;
            while (!bk.HasResult && DateTime.Now - t0 < TimeSpan.FromSeconds(10)) Pump();
            Console.WriteLine("bank result: " + bk.ResultText + " | " + string.Join(" / ", bk.SummaryLines) + " | " + string.Join(" | ", bk.StatementLines) + " | unmatched " + bk.Unmatched.Count + " | " + string.Join(" | ", bk.Warnings) + " | banner=" + shell8.BannerText
                + " | create=" + ((System.Windows.Input.ICommand)shell8.Reconcile.CreateCommand).CanExecute(null));
            Render(shell8, Page.Reconcile, Path.Combine(outDir, "24-bank-result.png"), skipNavigate: true);
            shell8.Reconcile.ByKey = true;
            Console.WriteLine("bank cleared on method change: " + !bk.HasResult);
            shell8.Reconcile.ByAmount = true;
            services.Settings.Set("ai.mode", "Rules");
            Console.WriteLine("Rendered previews to " + outDir);
            return 0;
        }

        private static void Pump()
        {
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame);
        }

        private static void Render(ShellViewModel shell, Page page, string path, bool skipNavigate = false)
        {
            if (!skipNavigate) shell.Navigate(page);
            var view = new MainView { DataContext = shell, Width = 430, Height = 1500 };
            view.Measure(new Size(430, 1500));
            view.Arrange(new Rect(0, 0, 430, 1500));
            view.UpdateLayout();
            Pump();
            view.UpdateLayout();
            var bmp = new RenderTargetBitmap(430 * 2, 1500 * 2, 192, 192, PixelFormats.Pbgra32);
            bmp.Render(view);
            var enc = new PngBitmapEncoder();
            enc.Frames.Add(BitmapFrame.Create(bmp));
            using var fs = File.Create(path);
            enc.Save(fs);
        }
    }

    internal sealed class FakeHost : IExcelHost
    {
        public FakeHost(DatasetSnapshot snapshot) { Snapshot = snapshot; }
        public DatasetSnapshot Snapshot { get; }
        public event EventHandler ContextChanged { add { } remove { } }
        public event EventHandler<string> SheetDataChanged { add { } remove { } }
        public WorkbookContext GetContext() => new WorkbookContext { HasWorkbook = true, WorkbookName = "Preview.xlsx", SheetName = "Data", SelectionAddress = "C5", SelectionCellCount = 1 };
        public ExcelCapabilities GetCapabilities() => new ExcelCapabilities { Level = ExcelVersionLevel.Microsoft365, Version = "16.0", Build = "preview", Is64Bit = true };
        public DataRegion ResolveDataRegion() => Snapshot.Region;
        public Task<DatasetSnapshot> ReadDatasetAsync(DataRegion region, int maxRows, IProgress<OperationProgress> progress, CancellationToken ct) => Task.FromResult(Snapshot);
        public CellInfo GetActiveCell() => new CellInfo { SheetName = "Data", Address = "J2", IsEmpty = true };
        public OperationResult InsertFormula(string formula, bool spills) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult CreatePivotTable(DataRegion source, PivotSpec spec) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult CreateReport(DataRegion source, ReportDocument report, bool liveFormulas) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult CreateDashboard(DataRegion source, DashboardSpec spec) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult ApplyCleaning(CleaningPlan plan) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult SelectBlankCells(DataRegion region) => OperationResult.Fail("Preview host is not connected to Excel.");
        public IReadOnlyList<string> GetSheetNames() => new[] { "Data", "Jan", "Feb", "Mar", "FIN 14", "Bank 14", "Rules", "Receivables", "Bank Stmt", "Ledger", "Purchase Register", "GSTR-2B", "Expenses", "Budget FY27", "Salary", "Center Contacts", "Bills", "Rates", "Stock Book", "Physical Count", "Sales History" };
        public SourceTable ReadSheetTable(string sheetName)
        {
            SourceTable Make(string[] h, object[][] rows)
            {
                var t = new SourceTable { Name = sheetName, Headers = h, NumberFormats = h.Select(x => x.Contains("Date") || x.Contains("From") ? "dd-mm-yyyy" : "General").ToArray(), FirstDataRow = 2, Rows = new object[rows.Length, h.Length] };
                for (int i = 0; i < rows.Length; i++) for (int j = 0; j < h.Length; j++) t.Rows[i, j] = rows[i][j];
                return t;
            }
            if (sheetName == "Bills")
                return Make(new[] { "Bill No", "Bill Date", "Center", "Item", "Qty" }, new[] {
                    new object[] { "B1", 46030.0, "Pune", "Cement", 10.0 }, new object[] { "B2", 46070.0, "Pune", "Cement", 5.0 },
                    new object[] { "B3", 46040.0, "Delhi", "Steel", 2.0 }, new object[] { "B4", 46050.0, "Mumbai", "Sand", 8.0 } });
            if (sheetName == "Rates")
                return Make(new[] { "Center", "Item", "Effective From", "Rate", "Unit" }, new[] {
                    new object[] { "Pune", "Cement", 46023.0, 380.0, "Bag" }, new object[] { "Pune", "Cement", 46054.0, 395.0, "Bag" },
                    new object[] { "Delhi", "Steel", 46023.0, 62000.0, "Ton" }, new object[] { "Delhi", "Cement", 46023.0, 400.0, "Bag" } });
            if (sheetName == "Stock Book")
                return Make(new[] { "Item Code", "Item Name", "Opening Qty", "Inward Qty", "Outward Qty", "Rate" }, new[] {
                    new object[] { "C01", "Cement bag", 100.0, 50.0, 40.0, 380.0 }, new object[] { "S01", "Steel rod", 20.0, 0.0, 5.0, 900.0 },
                    new object[] { "P01", "Pipe 2in", 30.0, 10.0, 10.0, 250.0 }, new object[] { "W01", "Wire roll", 5.0, 0.0, 0.0, 1200.0 } });
            if (sheetName == "Physical Count")
                return Make(new[] { "Item Code", "Counted Qty", "Location" }, new[] {
                    new object[] { "C01", 105.0, "Store 1" }, new object[] { "C01", 3.0, "Store 2" }, new object[] { "S01", 15.0, "Yard" },
                    new object[] { "P01", 32.0, "Store 1" }, new object[] { "X99", 4.0, "Yard" } });
            if (sheetName == "Salary")
            {
                string[] names = { "Asha Rao", "Bala K", "Chitra M", "Deepak S", "Esha P", "Farhan A" };
                double[] basic = { 20000, 9000, 7000, 30000, 12000, 45000 };
                var sal = new SourceTable { Name = sheetName, Headers = new[] { "Emp Code", "Employee Name", "Basic", "HRA", "Special Allowance", "LOP Days", "Advance" },
                    NumberFormats = new[] { "General", "General", "#,##0", "#,##0", "#,##0", "0", "#,##0" }, FirstDataRow = 2, Rows = new object[names.Length, 7] };
                for (int i = 0; i < names.Length; i++)
                {
                    sal.Rows[i, 0] = "E0" + (i + 1); sal.Rows[i, 1] = names[i]; sal.Rows[i, 2] = basic[i]; sal.Rows[i, 3] = basic[i] * 0.4; sal.Rows[i, 4] = basic[i] * 0.3;
                    sal.Rows[i, 5] = i == 1 ? 3.0 : 0.0; sal.Rows[i, 6] = i == 2 ? 1000.0 : (object)null;
                }
                return sal;
            }
            if (sheetName == "Center Contacts")
            {
                var cc = new SourceTable { Name = sheetName, Headers = new[] { "Customer", "Email", "CC", "Contact" }, NumberFormats = new[] { "General", "General", "General", "General" }, FirstDataRow = 2, Rows = new object[4, 4] };
                string[] cust = { "Asha Traders", "Bala & Co", "Chitra Stores", "Delta Pharma" };
                for (int i = 0; i < 4; i++) { cc.Rows[i, 0] = cust[i]; cc.Rows[i, 1] = "accounts" + i + "@example.com"; cc.Rows[i, 3] = cust[i].Split(' ')[0]; }
                return cc;
            }
            if (sheetName == "Expenses")
            {
                // Apr-Jul 2026 expenses of six heads; Travel and Marketing run over, Repairs has no budget.
                string[] heads = { "Rent", "Salaries", "Travel", "Electricity", "Marketing", "Repairs" };
                double[] monthly = { 50000, 400000, 32000, 9800, 90000, 6000 };
                var ex = new SourceTable { Name = sheetName, Headers = new[] { "Voucher Date", "Account Head", "Narration", "Amount" },
                    NumberFormats = new[] { "dd-mmm-yyyy", "General", "General", "#,##0.00" }, FirstDataRow = 2, Rows = new object[24, 4] };
                int r = 0;
                for (int m = 0; m < 4; m++)
                    for (int h = 0; h < heads.Length; h++)
                    {
                        ex.Rows[r, 0] = new DateTime(2026, 4 + m, 5 + h).ToOADate();
                        ex.Rows[r, 1] = heads[h];
                        ex.Rows[r, 2] = heads[h] + " " + new DateTime(2026, 4 + m, 1).ToString("MMM");
                        ex.Rows[r, 3] = monthly[h] * (1 + 0.05 * ((m + h) % 3));
                        r++;
                    }
                return ex;
            }
            if (sheetName == "Sales History")
            {
                // 30 months (Apr-2024 to Sep-2026) of a seasonal pattern on a trend, for 3 centers, two bills a month each.
                double[] season = { 0.9, 0.95, 1.0, 1.05, 1.0, 1.1, 1.3, 1.25, 1.0, 0.9, 0.85, 1.2 };
                var hist = new List<object[]>();
                string[] centers = { "Pune", "Mumbai", "Goa" };
                double[] size = { 50000, 80000, 20000 };
                for (int m = 0; m < 30; m++)
                    for (int c = 0; c < 3; c++)
                    {
                        var month = new DateTime(2024, 4, 1).AddMonths(m);
                        double v = size[c] * season[m % 12] * (1 + 0.015 * m) * (1 + 0.03 * Math.Sin(m * 1.7 + c));
                        hist.Add(new object[] { new DateTime(month.Year, month.Month, 6).ToOADate(), centers[c], "Bill " + m + c + "A", Math.Round(v * 0.45, 2) });
                        hist.Add(new object[] { new DateTime(month.Year, month.Month, 27).ToOADate(), centers[c], "Bill " + m + c + "B", Math.Round(v * 0.55, 2) });
                    }
                var sales = Make(new[] { "Bill Date", "Center", "Bill No", "Net Amount" }, hist.ToArray());
                sales.NumberFormats = new[] { "dd-mm-yyyy", "General", "General", "#,##0.00" };
                return sales;
            }
            if (sheetName == "Budget FY27")
            {
                string[] heads = { "Rent", "Salaries", "Travel", "Electricity", "Marketing", "Training" };
                double[] monthly = { 50000, 420000, 20000, 10000, 75000, 15000 };
                var months = new[] { "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar" };
                var bg = new SourceTable { Name = sheetName, Headers = new[] { "Account Head" }.Concat(months).Concat(new[] { "Total" }).ToArray(),
                    NumberFormats = Enumerable.Repeat("#,##0", 14).ToArray(), FirstDataRow = 2, Rows = new object[heads.Length, 14] };
                for (int h = 0; h < heads.Length; h++)
                {
                    bg.Rows[h, 0] = heads[h];
                    for (int m = 0; m < 12; m++) bg.Rows[h, m + 1] = monthly[h];
                    bg.Rows[h, 13] = monthly[h] * 12;
                }
                return bg;
            }
            if (sheetName == "Purchase Register" || sheetName == "GSTR-2B")
            {
                string[] gstins = { "27AAPFU0939F1ZV", "29AABCT1332L1ZA", "33AACCB1234M1ZZ", "07AAACR5055K1Z9", "24AAGFG8888Q1ZD" };
                string[] names = { "Asha Traders", "Bala & Co", "Chitra Stores", "Delta Pharma", "Gamma Ltd" };
                bool isBooks = sheetName == "Purchase Register";
                var data = new List<object[]>();
                for (int i = 0; i < 30; i++)
                {
                    int sup = i % 4;
                    double taxable = 5000 + i * 700;
                    bool inter = sup == 3;
                    string inv = $"INV-{2000 + i}";
                    if (!isBooks && i == 4) continue;                       // not uploaded by the supplier
                    if (!isBooks && i == 7) taxable += 500;                 // value differs
                    if (!isBooks && i == 9) inv = $"{2009}";                 // number typed without prefix
                    double igst = inter ? taxable * 0.18 : 0, half = inter ? 0 : taxable * 0.09;
                    data.Add(new object[] { gstins[sup], isBooks ? names[sup] : names[sup].ToUpperInvariant(), inv, 46296.0 + i, taxable, igst, half, half });
                }
                if (!isBooks) data.Add(new object[] { gstins[4], "GAMMA LTD", "G-1", 46320.0, 7000.0, 1260.0, 0.0, 0.0 });   // not booked
                if (isBooks)
                {
                    var pr = new SourceTable { Name = sheetName, Headers = new[] { "Supplier GSTIN", "Supplier Name", "Invoice No", "Invoice Date", "Taxable Value", "IGST", "CGST", "SGST" },
                        NumberFormats = new[] { "General", "General", "General", "dd-mmm-yyyy", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00" }, FirstDataRow = 2, Rows = new object[data.Count, 8] };
                    for (int r = 0; r < data.Count; r++) for (int c = 0; c < 8; c++) pr.Rows[r, c] = data[r][c];
                    return pr;
                }
                // As read from the GSTR-2B Excel download: a title as the "header", then the two header rows.
                var g2 = new SourceTable { Name = sheetName, Headers = new[] { "Goods and Services Tax - GSTR 2B", "", "", "", "", "", "", "" },
                    NumberFormats = new[] { "General", "General", "General", "dd-mm-yyyy", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00" }, FirstDataRow = 2, Rows = new object[data.Count + 2, 8] };
                object[] h1 = { "GSTIN of supplier", "Trade/Legal name", "Invoice details", null, "Taxable Value (₹)", "Tax Amount", null, null };
                object[] h2 = { null, null, "Invoice number", "Invoice Date", null, "Integrated Tax(₹)", "Central Tax(₹)", "State/UT Tax(₹)" };
                for (int c = 0; c < 8; c++) { g2.Rows[0, c] = h1[c]; g2.Rows[1, c] = h2[c]; }
                for (int r = 0; r < data.Count; r++) for (int c = 0; c < 8; c++) g2.Rows[r + 2, c] = data[r][c];
                return g2;
            }
            if (sheetName == "Ledger")
            {
                // The bank statement's 40 credits as receipts (negative), dated 0-2 days earlier; row 10 split in two,
                // rows 3 and 17 missing, two receipts the bank does not have yet.
                var lrows = new List<object[]>();
                for (int i = 0; i < 40; i++)
                {
                    if (i == 3 || i == 17) continue;
                    double amt = 1000.0 + i * 250;
                    double date = 46300.0 + i - i % 3;
                    if (i == 10) { lrows.Add(new object[] { date, "Receipt part 1", null, -amt / 2 }); lrows.Add(new object[] { date, "Receipt part 2", null, -amt / 2 }); continue; }
                    lrows.Add(new object[] { date, "Receipt " + (i + 1), i == 0 ? "UTIBN52026101512345" : null, -amt });
                }
                lrows.Add(new object[] { 46345.0, "Receipt in transit", null, -5000.0 });
                lrows.Add(new object[] { 46346.0, "Cheque deposited, not cleared", "445566", -7500.0 });
                var lg = new SourceTable { Name = sheetName, Headers = new[] { "Date", "Particulars", "Ref No", "Amount" },
                    NumberFormats = new[] { "dd-mmm-yyyy", "General", "@", "#,##0.00" }, FirstDataRow = 2, Rows = new object[lrows.Count, 4] };
                for (int r = 0; r < lrows.Count; r++) for (int c = 0; c < 4; c++) lg.Rows[r, c] = lrows[r][c];
                return lg;
            }
            if (sheetName == "Bank Stmt")
            {
                string[] narr =
                {
                    "NEFT/UTIBN52026101512345/ASHA TRADERS/INV-2045",
                    "UPI/612345678901/asha@okhdfcbank/Payment for INV-2046",
                    "CHQ DEP 001234 BALA & CO Bill No 77",
                    "IMPS/P2A/612399887766/CHITRA STORES/INV2051",
                    "RTGS HDFCR52026101598765432 FORTUNE MART GSTIN 27AAPFU0939F1ZV",
                    "ATM WDL A/C XXXX1234 PUNE 12.10.2026",
                    "Cash deposit Remarks: Rent for October",
                    "NEFT/SBIN426101234567/DELTA PHARMA/INV-2060 Rs 1,500.50",
                };
                var bs = new SourceTable { Name = sheetName, Headers = new[] { "Txn Date", "Narration", "Debit", "Credit" },
                    NumberFormats = new[] { "dd-mmm-yyyy", "General", "#,##0.00", "#,##0.00" }, FirstDataRow = 2, Rows = new object[40, 4] };
                for (int i = 0; i < 40; i++)
                {
                    bs.Rows[i, 0] = 46300.0 + i;
                    bs.Rows[i, 1] = narr[i % narr.Length];
                    bs.Rows[i, 3] = 1000.0 + i * 250;
                }
                return bs;
            }
            if (sheetName == "Receivables")
            {
                // 120 bills of 6 customers, billed over the last ~300 days, some paid.
                string[] customers = { "Asha Traders", "Bala & Co", "Chitra Stores", "Delta Pharma", "Eshan Labs", "Fortune Mart" };
                string[] status = { "Pending", "Pending", "Partially Paid", "Paid", "Pending", "Disputed" };
                var rv = new SourceTable { Name = sheetName, Headers = new[] { "Bill No", "Customer", "Bill Date", "Bill Amount", "Balance", "Status" },
                    NumberFormats = new[] { "General", "General", "dd-mmm-yyyy", "#,##0.00", "#,##0.00", "General" }, FirstDataRow = 2, Rows = new object[120, 6] };
                double today = DateTime.Today.ToOADate();
                for (int i = 0; i < 120; i++)
                {
                    double amt = 5000 + (i * 7919 % 45000);
                    var st = status[i * 5 % status.Length];
                    rv.Rows[i, 0] = "INV-" + (2000 + i);
                    rv.Rows[i, 1] = customers[i * 7 % customers.Length];
                    rv.Rows[i, 2] = today - (i * 37 % 300) - 1;
                    rv.Rows[i, 3] = amt;
                    rv.Rows[i, 4] = st == "Paid" ? 0 : st == "Partially Paid" ? Math.Round(amt / 2, 2) : amt;
                    rv.Rows[i, 5] = st;
                }
                return rv;
            }
            if (sheetName == "FIN 14" || sheetName == "Bank 14")
            {
                bool bank = sheetName == "Bank 14";
                string[] items = { "Billing Adjustment Credit - Billing Error", "Billing Adjustment Charge - Billing Error", "billing adjustment credit -billing error (Oct)", "Service Fee", "Refund - Customer", "Billing Adjustment Credit - Goodwill" };
                string[] who = { "ASA", "ASA", "asa ", "KRN", "ASA", "MLS" };
                // Bank 14: the same transactions without Entry By, two missing, one amount different.
                int n = bank ? 58 : 60;
                var fin = new SourceTable { Name = sheetName, Headers = bank ? new[] { "Txn ID", "Posting Date", "Item", "Amount" } : new[] { "Txn ID", "Posting Date", "Item", "Amount", "Entry By" },
                    NumberFormats = new[] { "General", "dd-mm-yyyy", "General", "#,##0.00", "General" }, FirstDataRow = 2, Rows = new object[n, bank ? 4 : 5] };
                for (int i = 0, r = 0; i < 60 && r < n; i++)
                {
                    if (bank && (i == 6 || i == 13)) continue;
                    fin.Rows[r, 0] = "T" + (1000 + i);
                    fin.Rows[r, 1] = 45962.0 + i % 28;
                    fin.Rows[r, 2] = items[i % items.Length];
                    fin.Rows[r, 3] = (i % 2 == 0 ? -1 : 1) * (100 + i * 3.5) + (bank && i == 12 ? 50 : 0);
                    if (!bank) fin.Rows[r, 4] = who[i % who.Length];
                    r++;
                }
                return fin;
            }
            // Two small ledgers for the reconciliation page: "Jan" (books) and "Feb" (bank), with one amount difference,
            // one status difference, one record missing on each side and a differently named key column.
            bool books = sheetName != "Feb";
            var headers = books ? new[] { "Invoice No", "Center", "Bill Date", "Amount", "Status" } : new[] { "Inv No", "Center", "Bill Date", "Amount", "Status", "UTR" };
            var rows = new List<object[]>();
            for (int i = 1; i <= 40; i++)
            {
                if (books && i == 7 || !books && i == 12) continue;
                double amount = 1000 + i * 37.5;
                if (!books && i == 3) amount += 250;
                string status = !books && i == 5 ? "Pending" : "Paid";
                var r = new List<object> { "INV" + i.ToString("000"), new[] { "Pune", "Delhi", "Mumbai" }[i % 3], 45658.0 + i, amount, status };
                if (!books) r.Add("UTR" + (9000 + i));
                rows.Add(r.ToArray());
            }
            var t = new SourceTable { Name = sheetName, Headers = headers, Rows = new object[rows.Count, headers.Length], NumberFormats = new string[headers.Length], FirstDataRow = 2 };
            for (int r = 0; r < rows.Count; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            t.NumberFormats[2] = "dd-mm-yyyy"; t.NumberFormats[3] = "#,##0.00";
            return t;
        }
        public SourceTable ReadFileTable(string path) => throw new NotSupportedException();
        public OperationResult WriteCombined(CombinedTable table, string sheetTitle) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteReconciliation(ReconResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public RecoTargetState ReadRecoTarget(string sheetName) => new RecoTargetState();
        public OperationResult WriteRuleReco(RuleRecoResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public HashSet<int> GetHiddenRows(string sheetName, int firstRow, int lastRow) => new HashSet<int>();
        public OperationResult WriteAging(AgingResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteExtraction(ExtractResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteBankReco(BankMatchResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteGstReco(GstResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteBudget(BudgetResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteForecast(ForecastResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteFilter(FilterResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WritePayroll(PayrollResult result) => OperationResult.Fail("Preview host is not connected to Excel.");
        private bool _audit;
        public AuditStatus GetAudit(int max)
        {
            var s = new AuditStatus { HasWorkbook = true, Workbook = "Preview.xlsx", Tracking = _audit, Total = _audit ? 3 : 0, Pending = _audit ? 1 : 0 };
            if (_audit)
            {
                s.Entries.Add(new AuditEntry { Time = DateTime.Now, User = "Asha", Sheet = "Receivables", Cell = "E14", OldValue = "20838", NewValue = "18500" });
                s.Entries.Add(new AuditEntry { Time = DateTime.Now.AddMinutes(-5), User = "Asha", Sheet = "Receivables", Cell = "F14", OldValue = "Pending", NewValue = "Partially Paid" });
                s.Entries.Add(new AuditEntry { Time = DateTime.Now.AddHours(-2), User = "Bala", Sheet = "Expenses", Cell = "D7", OldValue = "=D5*2", NewValue = "=D5*3" });
            }
            return s;
        }
        public OperationResult SetAudit(bool on) { _audit = on; return OperationResult.Ok(on ? "Tracking changes." : "Tracking is off."); }
        public OperationResult AuditReport() => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteLookup(object lookupResult) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteCompare(object compareResult) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult WriteStock(object stockResult) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult ClearAudit() => OperationResult.Ok("Cleared.");
        public OperationResult WritePdfTable(PdfTable table) => OperationResult.Fail("Preview host is not connected to Excel.");
        public List<SheetFormatLine> FormatSheets(IList<string> sheetNames, StandardFormat format) => sheetNames.Select(n => new SheetFormatLine { Workbook = "Preview.xlsx", Sheet = n, Range = "A1:F121", Amounts = 2, Dates = 1, Ok = true }).ToList();
        public List<SheetFormatLine> FormatFile(string path, string outputPath, StandardFormat format) => new List<SheetFormatLine> { new SheetFormatLine { Workbook = System.IO.Path.GetFileName(path), Sheet = "Sheet1", Range = "A1:D10", Amounts = 1, Ok = true } };
        public ISplitWriter BeginSplit(SplitPlan plan) => throw new NotSupportedException("Preview host is not connected to Excel.");
        public string DescribeFormatTarget(FormatScope scope) => scope == FormatScope.Sheet ? "Data!A1:G1501 (1,501 rows x 7 columns)" : "Data!A1:G1501 (1,501 rows x 7 columns)";
        public OperationResult AutoFormat(AutoFormatOptions options) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult FormatAsTable(DataRegion region, IReadOnlyDictionary<int, string> columnFormats) => OperationResult.Fail("Preview host is not connected to Excel.");
        public OperationResult ExportActiveSheet(ExportFormat format, string path) => OperationResult.Fail("Preview host is not connected to Excel.");
        public IReadOnlyList<PivotInfo> GetPivotTables() => new[] { new PivotInfo { Name = "ptCenterwiseAmount", SheetName = "Center-wise Amount", SourceDescription = "Data!R1C1:R1501C7", RefreshDate = DateTime.Now } };
        public OperationResult RefreshPivotTable(PivotInfo pivot) => OperationResult.Ok("Refreshed.");
        public OperationResult RefreshAllPivotTables() => OperationResult.Ok("Refreshed.");
        public void GoTo(string sheetName, string address) { }
    }

    internal static class PreviewData
    {
        public static DatasetSnapshot Sales(int n)
        {
            var rnd = new Random(3);
            string[] centers = { "Pune", "Mumbai", "Delhi", "Chennai", "Kolkata", "Nagpur", "Indore", "Surat", "Jaipur", "Lucknow", "Nashik", "Goa" };
            string[] statuses = { "Paid", "Pending", "Void", "Refund" };
            string[] depts = { "Pathology", "Radiology", "Cardiology" };
            var cols = Enumerable.Range(0, 7).Select(_ => new object[n]).ToArray();
            for (int i = 0; i < n; i++)
            {
                string st = statuses[rnd.Next(4)];
                double amt = Math.Round(500 + rnd.NextDouble() * 9500, 2) * (st == "Refund" ? -1 : 1);
                cols[0][i] = "TXN" + (i % 1490 + 1).ToString("000000");
                cols[1][i] = new DateTime(2025, 1, 1).AddDays(rnd.Next(365)).ToOADate();
                cols[2][i] = centers[rnd.Next(centers.Length)] + (i == 7 ? " " : string.Empty);
                cols[3][i] = depts[rnd.Next(3)];
                cols[4][i] = st;
                cols[5][i] = i == 99 ? 250000.0 : amt;
                cols[6][i] = (double)rnd.Next(1, 6);
            }
            var region = new DataRegion { WorkbookName = "Preview.xlsx", WorkbookFullName = "Preview.xlsx", SheetName = "Data", FirstRow = 1, FirstColumn = 1, TotalRows = n + 1, ColumnCount = 7, HasHeader = true };
            return new DatasetSnapshot(region, new[] { "Txn ID", "Txn Date", "Center", "Department", "Status", "Amount", "Qty" }, cols,
                new[] { "@", "dd-mm-yyyy", "General", "General", "General", "#,##0.00", "0" }, n, false);
        }
    }

    internal sealed class MemSettings : ISettingsStore
    {
        private readonly Dictionary<string, string> _d = new Dictionary<string, string>();
        public string Get(string key, string defaultValue = null) => _d.TryGetValue(key, out var v) ? v : defaultValue;
        public void Set(string key, string value) => _d[key] = value;
        public IReadOnlyDictionary<string, string> GetAll(string prefix) => _d.Where(k => k.Key.StartsWith(prefix)).ToDictionary(k => k.Key, k => k.Value);
    }

    internal sealed class MemHistory : IHistoryStore
    {
        private readonly List<HistoryEntry> _l = new List<HistoryEntry>();
        public void Add(HistoryEntry entry) => _l.Insert(0, entry);
        public IReadOnlyList<HistoryEntry> GetRecent(int count, string kind = null) => _l.Take(count).ToList();
        public void Clear() => _l.Clear();
    }

    internal sealed class SilentDialogs : IDialogService
    {
        public bool Confirm(string title, string message) => false;
        public void Info(string title, string message) { }
        public void Error(string title, string message) { }
        public string[] OpenFiles(string title, string filter) => new string[0];
        public string SaveFile(string title, string filter, string defaultName) => null;
        public string PickFolder(string title, string initialFolder) => null;
    }
}






