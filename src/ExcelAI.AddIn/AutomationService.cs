using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using ExcelAI.Core.Abstractions;
using ExcelAI.Core.Logging;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.UI.ViewModels;

namespace ExcelAI.AddIn
{
    /// <summary>
    /// Script-facing API reachable through Application.COMAddIns("ExcelAI.AddIn").Object.
    /// It drives the same services as the task pane and returns JSON, which lets the
    /// integration tests exercise real Excel end to end. It cannot run arbitrary code.
    /// </summary>
    [ComVisible(true)]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    [Guid("6B0E4D8A-3C51-4F7B-9A44-2B7C9E1D5A10")]
    public interface IExcelAIAutomation
    {
        string Ping();
        string AnalyzeSelection();
        string CreatePivotFromRecommendation(int index);
        string GenerateFormulas(string request);
        string InsertFormula(string formula);
        string CheckFormula(string formula);
        string RefreshAllPivotTables();
        string ShowPane(string page);
        string CreateReport(string title, bool liveFormulas);
        string CreateDashboard();
        string CleanAll(bool backup);
        string CombineSheets(string sheetNamesSeparatedByPipe);
        string FormatAsTable();
        string ExportActiveSheet(string format, string path);
        /// <summary>
        /// Columns are "Name" (same name in both sheets) or "NameInA=NameInB", separated by "|". groupBy may be empty.
        /// options: "key=value" pairs separated by ";": signs=same|opposite|ignore, show=Col|ColA=ColB, details=Mismatched,OnlyInA,OnlyInB,Matched,
        /// summaries=records,columns,groups (empty = all), items=Value1|Value2 (reconcile only these values of the groupBy column).
        /// </summary>
        string Reconcile(string sheetA, string sheetB, string keyColumns, string compareColumns, string groupBy, double tolerance, string options);
        /// <summary>
        /// Rule-based records: rules are separated by newlines, fields by tabs: Pattern, Match (StartsWith|Contains|ExactMatch|EndsWith), Entry By.
        /// options: key=Column; keepIdentical=1; skipRemoved=0; write=0 (preview only).
        /// </summary>
        string RuleReco(string sheet, string itemColumn, string entryByColumn, string rules, string targetSheet, string options);
        /// <summary>target = Sheets or Files. options: values=A|B; blanks=0; visibleOnly=1; prefix=X; zip=1; keepFiles=0; replace=1.</summary>
        string SplitColumn(string sheet, string column, string target, string folder, string options);
        string Aging(string sheet, string dateColumn, string amountColumn, string groupColumn, string options);
        string Extract(string sheet, string column, string fields, string options);
        string BankReconcile(string sheetA, string sheetB, string sideA, string sideB, string options);
        string GstReconcile(string sheetA, string sheetB, string sideA, string sideB, string options);
        string BudgetVsActual(string actualSheet, string budgetSheet, string options);
        string Forecast(string sheet, string options);
        string FilterRecords(string sheet, string conditions, string options);
        string FormatStandard(string sheets, string folder, string options);
        string Payroll(string sheet, string options);
        string EmailReports(string sheet, string splitColumn, string options);
        string PdfImport(string path, string options);
        /// <summary>keys = "TargetCol=SourceCol|..."; bring = "Col|Col". options: asof=TargetDate=SourceDate; multiple=first|last|sum|count|join; notfound=; formulas=1; replace=1; write=0.</summary>
        string Lookup(string targetSheet, string source, string keys, string bring, string options);
        /// <summary>sources = "Sheet or file path>Key>Value|..." (Value optional). options: tolerance=0.01, write=0.</summary>
        string CompareMany(string sources, string options);
        /// <summary>options: item=, desc=, qty= or opening=/inward=/outward=, rate=, citem=, cqty=, tolerance=, write=0.</summary>
        string StockCheck(string book, string count, string options);
        /// <summary>action = on | off | status | report | clear.</summary>
        string Audit(string action);
        /// <summary>scope = Selection or Sheet. options: width=0|1; max=60; wrap=0|1; height=0|1; borders=0|1; style=All|Outside|Inside|Header.</summary>
        string AutoFormat(string scope, string options);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    [Guid("2F9C1B7E-8D34-4E62-B1A5-7C3D9E0F4A21")]
    // StandardOleMarshalObject: calls from other processes are marshaled onto Excel's main (STA) thread,
    // which WPF and the Excel object model require. Without it the .NET object is free-threaded and the
    // calls arrive on RPC worker threads.
    public sealed class AutomationService : StandardOleMarshalObject, IExcelAIAutomation
    {
        private readonly ThisAddIn _addIn;
        private DatasetProfile _profile;
        private IReadOnlyList<Recommendation> _recommendations = Array.Empty<Recommendation>();
        private DatasetSnapshot _snapshot;

        internal AutomationService(ThisAddIn addIn) => _addIn = addIn;

        /// <summary>Applies every detected fix (trim, spellings, numbers, dates, blank rows, duplicates) to the analyzed range.</summary>
        public string CleanAll(bool backup) => Run(() =>
        {
            if (_profile == null || _snapshot == null) return Json.Obj(("ok", false), ("error", "Analyze first."));
            var p = _profile;
            var options = new CleaningOptions
            {
                TrimColumns = p.Columns.Where(c => c.ExtraSpacesCount > 0).Select(c => c.Name).ToList(),
                UnifyColumns = p.Columns.Where(c => c.InconsistentVariants.Count > 0).Select(c => c.Name).ToList(),
                NumberColumns = p.Columns.Where(c => c.NumbersStoredAsText > 0).Select(c => c.Name).ToList(),
                TextDateColumns = p.Columns.Where(c => c.DatesStoredAsText > 0).Select(c => c.Name).ToList(),
                RemoveBlankRows = true,
                RemoveDuplicates = true,
                BackupSheet = backup
            };
            var plan = new Cleaning.CleaningPlanner().Plan(_snapshot, options);
            var result = _addIn.Services.Host.ApplyCleaning(plan);
            return Json.Obj(("ok", result.Success), ("message", result.Message), ("warnings", result.Warnings),
                ("plannedChanges", plan.Changes.Count), ("plannedBlankRows", plan.BlankRows.Count), ("plannedDuplicates", plan.DuplicateRows.Count));
        });

        public string CombineSheets(string sheetNamesSeparatedByPipe) => Run(() =>
        {
            var host = _addIn.Services.Host;
            var tables = sheetNamesSeparatedByPipe.Split('|').Select(n => host.ReadSheetTable(n.Trim())).ToList();
            var combined = Cleaning.CombinePlanner.Combine(tables);
            var r = host.WriteCombined(combined, "Combined data");
            return Json.Obj(("ok", r.Success), ("message", r.Message), ("sheet", r.SheetName), ("rows", combined.RowCount), ("headers", combined.Headers), ("warnings", r.Warnings));
        });

        public string Reconcile(string sheetA, string sheetB, string keyColumns, string compareColumns, string groupBy, double tolerance, string options) => Run(() =>
        {
            List<ColumnPair> Pairs(string s) => (s ?? string.Empty).Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(p => p.Split('=')).Select(p => new ColumnPair(p[0].Trim(), p.Length > 1 ? p[1].Trim() : null)).ToList();
            var opts = (options ?? string.Empty).Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).Select(o => o.Split(new[] { '=' }, 2))
                .Where(o => o.Length == 2).ToDictionary(o => o[0].Trim().ToLowerInvariant(), o => o[1].Trim());
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            string NullIfEmpty(string v) => string.IsNullOrWhiteSpace(v) ? null : v.Trim();
            string Label(string n) => System.IO.File.Exists(n) ? System.IO.Path.GetFileNameWithoutExtension(n) : n;
            var spec = new ReconSpec { NameA = Label(sheetA), NameB = Label(sheetB), Keys = Pairs(keyColumns), Compare = Pairs(compareColumns), GroupBy = Pairs(groupBy).FirstOrDefault(), Tolerance = tolerance };
            spec.Signs = (Opt("signs") ?? "same").ToLowerInvariant() switch { "opposite" => ReconSignMode.Opposite, "ignore" => ReconSignMode.IgnoreSign, _ => ReconSignMode.Same };
            spec.Show = (Opt("show") ?? string.Empty).Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Split(new[] { '=' }, 2)).Select(x => new ColumnPair { A = NullIfEmpty(x[0]), B = x.Length > 1 ? NullIfEmpty(x[1]) : x[0].Trim() }).ToList();   // "=Col" shows a column of sheet B only, "Col=" one of sheet A only
            if (Opt("items") != null && spec.GroupBy != null)
            {
                spec.FilterColumn = spec.GroupBy;
                spec.FilterValues = Opt("items").Split('|').Select(v => v.Trim()).Where(v => v.Length > 0).ToList();
            }
            if (Opt("details") != null)
            {
                spec.Output.DetailStatuses.Clear();
                foreach (var st in Opt("details").Split(',')) if (Enum.TryParse(st.Trim(), true, out ReconStatus status)) spec.Output.DetailStatuses.Add(status);
            }
            if (Opt("summaries") != null)
            {
                var sums = Opt("summaries").ToLowerInvariant();
                spec.Output.RecordSummary = sums.Contains("records");
                spec.Output.ColumnSummary = sums.Contains("columns");
                spec.Output.GroupSummary = sums.Contains("groups");
            }
            var host = _addIn.Services.Host;
            var tableA = ReadAny(sheetA);
            var tableB = ReadAny(sheetB);
            string note = null;
            if (Opt("rules") != null)
            {
                // Item rules combined with the two-sheet match: rules=Pattern~Match~EntryBy|...; ruleitem=ColA[=ColB]; ruleentry=ColA[=ColB]
                var rules = Opt("rules").Split('|').Select(x => x.Split('~'))
                    .Select(f => new MatchRule { Pattern = f[0], Match = MatchRule.ParseMatch(f.Length > 1 ? f[1] : null), EntryBy = f.Length > 2 && f[2].Trim().Length > 0 ? f[2] : null }).ToList();
                var item = Pairs(Opt("ruleitem")).FirstOrDefault() ?? throw new ArgumentException("ruleitem is required with rules.");
                var entry = Pairs(Opt("ruleentry")).FirstOrDefault();
                string itemB = Opt("ruleitem").Contains("=") ? item.B : null, entryB = entry != null && Opt("ruleentry").Contains("=") ? entry.B : null;
                note = Cleaning.RuleMatcher.PickForReconcile(ref tableA, ref tableB, spec, item.A, entry?.A, itemB, entryB, rules);
            }
            var result = Cleaning.Reconciler.Reconcile(tableA, tableB, spec);
            if (note != null) result.Warnings.Insert(0, note);
            var r = host.WriteReconciliation(result);
            return Json.Obj(("ok", r.Success), ("message", r.Message), ("sheet", r.SheetName), ("warnings", r.Warnings),
                ("matched", result.Matched), ("mismatched", result.Mismatched), ("onlyInA", result.OnlyInA), ("onlyInB", result.OnlyInB),
                ("columns", result.Columns.Select(c => c.Column.Label).ToList()),
                ("columnMismatched", result.Columns.Select(c => c.Mismatched).ToList()),
                ("columnTotalA", result.Columns.Select(c => c.TotalA).ToList()),
                ("columnTotalB", result.Columns.Select(c => c.TotalB).ToList()),
                ("columnDifference", result.Columns.Select(c => c.Difference).ToList()),
                ("columnTypes", result.Columns.Select(c => c.TypeName).ToList()),
                ("groups", result.Groups.Select(g => g.Group).ToList()),
                ("groupMismatched", result.Groups.Select(g => g.Mismatched).ToList()),
                ("groupOnlyInA", result.Groups.Select(g => g.OnlyInA).ToList()));
        });

        private static Dictionary<string, string> Options(string options) =>
            (options ?? string.Empty).Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries).Select(o => o.Split(new[] { '=' }, 2))
                .Where(o => o.Length == 2).GroupBy(o => o[0].Trim().ToLowerInvariant()).ToDictionary(g => g.Key, g => g.Last()[1].Trim());

        public string RuleReco(string sheet, string itemColumn, string entryByColumn, string rules, string targetSheet, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var spec = new RuleRecoSpec
            {
                SourceName = sheet, ItemColumn = itemColumn,
                EntryByColumn = string.IsNullOrWhiteSpace(entryByColumn) ? null : entryByColumn,
                TargetSheet = targetSheet,
                KeyColumns = string.IsNullOrWhiteSpace(Opt("key")) ? new List<string>() : Opt("key").Split('|').Select(k => k.Trim()).ToList(),
                KeepIdenticalRows = Opt("keepidentical") == "1",
                SkipRemoved = Opt("skipremoved") != "0"
            };
            foreach (var line in (rules ?? string.Empty).Split('\n'))
            {
                var f = line.TrimEnd('\r').Split('\t');
                if (f[0].Trim().Length == 0) continue;
                spec.Rules.Add(new MatchRule { Pattern = f[0], Match = MatchRule.ParseMatch(f.Length > 1 ? f[1] : null), EntryBy = f.Length > 2 && f[2].Trim().Length > 0 ? f[2] : null });
            }
            var host = _addIn.Services.Host;
            var result = Cleaning.RuleMatcher.Run(host.ReadSheetTable(sheet), spec, host.ReadRecoTarget(targetSheet), DateTime.Now);
            var r = Opt("write") == "0" ? OperationResult.Ok("Preview only.") : host.WriteRuleReco(result);
            return Json.Obj(("ok", r.Success), ("message", r.Message), ("sheet", r.SheetName), ("address", r.Address), ("warnings", r.Warnings),
                ("scanned", result.Scanned), ("matched", result.Matches.Count), ("new", result.NewCount),
                ("already", result.Count(RuleRecoState.AlreadyInTarget)), ("removed", result.Count(RuleRecoState.RemovedBefore)),
                ("duplicates", result.Count(RuleRecoState.DuplicateInSource)),
                ("ruleMatched", result.RuleMatched.ToList()), ("ruleNew", result.RuleNew.ToList()), ("headers", result.OutputHeaders));
        });

        /// <summary>
        /// Aging analysis. Options: basis=due|doc, credit=days, asof=yyyy-MM-dd, buckets=30|60|90|180, status=Column,
        /// include=Open|Pending (statuses to age), skipzero=1, write=0 (analysis only, no sheet).
        /// </summary>
        public string Aging(string sheet, string dateColumn, string amountColumn, string groupColumn, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var table = host.ReadSheetTable(sheet);
            var spec = new AgingSpec
            {
                DateColumn = dateColumn,
                AmountColumn = string.IsNullOrWhiteSpace(amountColumn) ? null : amountColumn,
                GroupColumn = string.IsNullOrWhiteSpace(groupColumn) ? null : groupColumn,
                Basis = string.Equals(Opt("basis"), "doc", StringComparison.OrdinalIgnoreCase) ? AgingBasis.DocumentDate : AgingBasis.DueDate,
                CreditDays = int.TryParse(Opt("credit"), out int cd) ? cd : 0,
                SkipZeroAmounts = Opt("skipzero") == "1"
            };
            if (Opt("asof") != null) spec.AsOf = DateTime.ParseExact(Opt("asof"), "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);
            if (Opt("buckets") != null)
            {
                if (!Cleaning.AgingAnalyzer.TryParseBounds(Opt("buckets").Replace('|', ','), out var bounds, out var error)) return Json.Obj(("ok", false), ("error", error));
                spec.Bounds = bounds;
            }
            if (Opt("status") != null && Opt("include") != null)
            {
                spec.StatusColumn = Opt("status");
                spec.IncludeStatuses = new HashSet<string>(Opt("include").Split('|').Select(v => Cleaning.ColumnSplitter.KeyOf(v, false).Key), StringComparer.Ordinal);
            }
            var r = Cleaning.AgingAnalyzer.Analyze(table, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteAging(r);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("buckets", r.Buckets.Select(b => b.Label).ToList()), ("counts", r.Buckets.Select(b => b.Records).ToList()), ("amounts", r.Buckets.Select(b => Math.Round(b.Amount, 2)).ToList()),
                ("records", r.Records), ("noDate", r.NoDate), ("filteredOut", r.FilteredOut), ("overdue", r.OverdueRecords), ("overdueAmount", Math.Round(r.OverdueAmount, 2)),
                ("total", Math.Round(r.TotalAmount, 2)), ("maxDays", r.MaxDays), ("groups", r.Groups.Select(g => g.Name).ToList()), ("groupTotals", r.Groups.Select(g => Math.Round(g.Total, 2)).ToList()),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// Text extraction. Fields are separated by "|"; each is a kind (Reference, InvoiceNo, ChequeNo, Pan, Gstin, Mobile,
        /// Email, Date, Amount, PaymentMode, UpiId, Ifsc, AccountNo, TextAfter, Part, Pattern) optionally followed by
        /// ~Name~Arg1~Arg2. Options: target=sheet, all=1, replace=1, visibleonly=1, write=0.
        /// </summary>
        public string Extract(string sheet, string column, string fields, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var table = host.ReadSheetTable(sheet);
            var spec = new ExtractSpec
            {
                SourceColumn = column,
                AllMatches = Opt("all") == "1",
                ReplaceExisting = Opt("replace") == "1",
                Target = string.Equals(Opt("target"), "sheet", StringComparison.OrdinalIgnoreCase) ? ExtractTarget.NewSheet : ExtractTarget.Columns
            };
            foreach (var part in (fields ?? string.Empty).Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var p = part.Split('~');
                if (!Enum.TryParse(p[0].Trim(), true, out ExtractKind kind)) return Json.Obj(("ok", false), ("error", "Unknown field " + p[0]));
                spec.Fields.Add(new ExtractField
                {
                    Kind = kind,
                    Name = p.Length > 1 && p[1].Trim().Length > 0 ? p[1].Trim() : Cleaning.TextExtractor.DefaultName(kind),
                    Arg1 = p.Length > 2 ? p[2] : null,
                    Arg2 = p.Length > 3 ? p[3] : null
                });
            }
            if (Opt("visibleonly") == "1")
                spec.ExcludedSheetRows = host.GetHiddenRows(sheet, table.FirstDataRow, table.FirstDataRow + table.RowCount - 1);
            var r = Cleaning.TextExtractor.Extract(table, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteExtraction(r);
            var first = Enumerable.Range(0, Math.Min(5, table.RowCount)).Select(i => string.Join(" ; ", Enumerable.Range(0, r.Fields.Count).Select(k => Cleaning.TextExtractor.Display(r.Values[i, k], r.Fields[k].Kind)))).ToList();
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("fields", r.Fields.Select(f => f.Name).ToList()), ("found", r.Found.ToList()), ("rowsWithText", r.RowsWithText), ("skipped", r.RowsSkipped), ("first", first),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// Amount-and-date (bank) reconciliation. Each side is "date=Col|amount=Col|debit=Col|credit=Col|ref=Col|text=Col"
        /// (amount, or debit and/or credit). Options: signs=same|opposite|ignore|auto, window=days, tol=0.01, group=1..4,
        /// refs=0, write=0.
        /// </summary>
        public string BankReconcile(string sheetA, string sheetB, string sideA, string sideB, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            BankSide Side(string s)
            {
                var d = (s ?? string.Empty).Split('|').Select(x => x.Split(new[] { '=' }, 2)).Where(x => x.Length == 2)
                    .ToDictionary(x => x[0].Trim().ToLowerInvariant(), x => x[1].Trim().Length == 0 ? null : x[1].Trim());
                string G(string k) => d.TryGetValue(k, out var v) ? v : null;
                return new BankSide { DateColumn = G("date"), AmountColumn = G("amount"), DebitColumn = G("debit"), CreditColumn = G("credit"), RefColumn = G("ref"), TextColumn = G("text") };
            }
            var host = _addIn.Services.Host;
            var a = host.ReadSheetTable(sheetA);
            var b = host.ReadSheetTable(sheetB);
            var spec = new BankMatchSpec
            {
                NameA = sheetA, NameB = sheetB, A = Side(sideA), B = Side(sideB),
                DateWindow = int.TryParse(Opt("window"), out int w) ? w : 3,
                Tolerance = double.TryParse(Opt("tol"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double tol) ? tol : 0.01,
                MaxGroup = int.TryParse(Opt("group"), out int g) ? g : 3,
                UseReferences = Opt("refs") != "0"
            };
            spec.Signs = (Opt("signs") ?? "same").ToLowerInvariant() switch { "opposite" => ReconSignMode.Opposite, "ignore" => ReconSignMode.IgnoreSign, _ => ReconSignMode.Same };
            if (string.Equals(Opt("signs"), "auto", StringComparison.OrdinalIgnoreCase))
            {
                spec.Signs = ReconSignMode.Same;
                var probe = Cleaning.BankMatcher.Match(a, b, new BankMatchSpec { NameA = sheetA, NameB = sheetB, A = spec.A, B = spec.B, MaxGroup = 1, UseReferences = false });
                spec.Signs = Cleaning.BankMatcher.SuggestSigns(probe.A.Select(x => x.Amount), probe.B.Select(x => x.Amount));
            }
            var r = Cleaning.BankMatcher.Match(a, b, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteBankReco(r);
            int Count(BankMatchRule rule) => r.A.Where(e => e.Rule == rule).Select(e => e.MatchId).Distinct().Count();
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("signs", spec.Signs.ToString()), ("matches", r.Matches), ("byRef", Count(BankMatchRule.Reference)), ("sameDate", Count(BankMatchRule.SameDate)), ("nearDate", Count(BankMatchRule.NearDate)),
                ("splits", Count(BankMatchRule.Split)), ("amountDiffers", Count(BankMatchRule.AmountDiffers)),
                ("onlyA", r.A.Count(e => !e.Matched)), ("onlyB", r.B.Count(e => !e.Matched)), ("entriesA", r.A.Count), ("entriesB", r.B.Count),
                ("onlyARows", r.A.Where(e => !e.Matched).Select(e => e.SheetRow).ToList()), ("onlyBRows", r.B.Where(e => !e.Matched).Select(e => e.SheetRow).ToList()),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// GST reconciliation (books vs GSTR-2B). A side is "auto" (columns suggested from the headers) or
        /// "gstin=Col|supplier=Col|invoice=Col|date=Col|taxable=Col|igst=Col|cgst=Col|sgst=Col|cess=Col".
        /// Options: tol=1, lenient=0, amount=0, dates=0, write=0.
        /// </summary>
        public string GstReconcile(string sheetA, string sheetB, string sideA, string sideB, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var a = Cleaning.GstReconciler.FixHeaders(host.ReadSheetTable(sheetA));
            var b = Cleaning.GstReconciler.FixHeaders(host.ReadSheetTable(sheetB));
            GstSide Side(string s, SourceTable t)
            {
                if (string.IsNullOrWhiteSpace(s) || s.Trim().Equals("auto", StringComparison.OrdinalIgnoreCase)) return Cleaning.GstReconciler.Suggest(t);
                var d = s.Split('|').Select(x => x.Split(new[] { '=' }, 2)).Where(x => x.Length == 2)
                    .ToDictionary(x => x[0].Trim().ToLowerInvariant(), x => x[1].Trim().Length == 0 ? null : x[1].Trim());
                string G(string k) => d.TryGetValue(k, out var v) ? v : null;
                return new GstSide { Gstin = G("gstin"), Supplier = G("supplier"), InvoiceNo = G("invoice"), InvoiceDate = G("date"), Taxable = G("taxable"), Igst = G("igst"), Cgst = G("cgst"), Sgst = G("sgst"), Cess = G("cess") };
            }
            var spec = new GstSpec
            {
                NameA = sheetA, NameB = sheetB, A = Side(sideA, a), B = Side(sideB, b),
                Tolerance = double.TryParse(Opt("tol"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double tol) ? tol : 1.0,
                LenientInvoiceNo = Opt("lenient") != "0", MatchOnAmount = Opt("amount") != "0", CompareDates = Opt("dates") != "0"
            };
            var r = Cleaning.GstReconciler.Reconcile(a, b, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteGstReco(r);
            int Count(GstStatus st) => r.Records.Count(x => x.Status == st);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("matched", Count(GstStatus.Matched)), ("mismatched", Count(GstStatus.Mismatched)), ("onlyA", Count(GstStatus.OnlyInA)), ("onlyB", Count(GstStatus.OnlyInB)),
                ("compared", r.Compared), ("headersB", b.Headers.ToList()),
                ("reasons", r.Records.Where(x => x.Status == GstStatus.Mismatched).Select(x => (x.A?.InvoiceNo ?? "") + ":" + string.Join("+", x.Reasons)).ToList()),
                ("rules", r.Records.Where(x => x.A != null && x.B != null).Select(x => (x.A.InvoiceNo ?? "") + ":" + x.Rule).ToList()),
                ("suppliers", r.Suppliers.Select(s => s.Gstin + ":" + Math.Round(s.Difference, 2).ToString(System.Globalization.CultureInfo.InvariantCulture)).ToList()),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// Budget vs actual with the suggested columns, overridden by options: groups=ColA=ColB|ColA2=ColB2, amount=, date=,
        /// layout=single|months|rows, budget=, month=, from=yyyy-MM, to=yyyy-MM, nature=income|expense, threshold=5, write=0.
        /// </summary>
        /// <summary>Forecast. Options: date=, value=, group=, period=day|week|month|quarter|year, horizon=6, avg=1, model=auto|ma|linear|ses|holt|seasonal, keeplast=1, write=0.</summary>
        public string Forecast(string sheet, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var t = host.ReadSheetTable(sheet);
            var spec = new ForecastSpec { DateColumn = Opt("date"), ValueColumn = Opt("value"), GroupColumn = Opt("group"), Sum = Opt("avg") != "1", SkipPartialLast = Opt("keeplast") != "1" };
            if (Opt("horizon") != null) spec.Horizon = int.Parse(Opt("horizon"), CultureInfo.InvariantCulture);
            if (Opt("period") != null) spec.Period = (ForecastPeriod)Enum.Parse(typeof(ForecastPeriod), Opt("period"), true);
            spec.Model = (Opt("model") ?? "auto").ToLowerInvariant() switch
            {
                "ma" => ForecastModel.MovingAverage, "linear" => ForecastModel.LinearTrend, "ses" => ForecastModel.ExponentialSmoothing,
                "holt" => ForecastModel.HoltTrend, "seasonal" => ForecastModel.Seasonal, _ => ForecastModel.Auto
            };
            var r = Analysis.Forecaster.Run(t, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteForecast(r);
            string N(double v) => Math.Round(v, 2).ToString(CultureInfo.InvariantCulture);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("period", r.Period.ToString()), ("model", r.Main.Model.ToString()), ("history", r.Main.Actual.Count),
                ("forecast", r.Main.Forecast.Select(N).ToList()), ("low", r.Main.Low.Select(N).ToList()), ("high", r.Main.High.Select(N).ToList()),
                ("series", r.Series.Select(s => $"{s.Name}|{s.Model}|{(s.Error == null ? N(s.ForecastTotal) : "error")}").ToList()), ("warnings", r.Warnings));
        });

        public string BudgetVsActual(string actualSheet, string budgetSheet, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            int Month(string s) => string.IsNullOrWhiteSpace(s) ? 0 : DateTime.ParseExact(s, "yyyy-MM", System.Globalization.CultureInfo.InvariantCulture) is var d ? d.Year * 100 + d.Month : 0;
            var host = _addIn.Services.Host;
            var actual = host.ReadSheetTable(actualSheet);
            var budget = host.ReadSheetTable(budgetSheet);
            var spec = Cleaning.BudgetAnalyzer.Suggest(actual, budget);
            if (Opt("groups") != null)
                spec.Groups = Opt("groups").Split('|').Select(p => p.Split('=')).Select(p => new ColumnPair(p[0].Trim(), p.Length > 1 ? p[1].Trim() : null)).ToList();
            if (Opt("amount") != null) spec.ActualAmount = Opt("amount");
            if (Opt("date") != null) spec.ActualDate = Opt("date").Length == 0 ? null : Opt("date");
            if (Opt("layout") != null) spec.Layout = Opt("layout") == "months" ? BudgetLayout.MonthColumns : Opt("layout") == "rows" ? BudgetLayout.MonthRows : BudgetLayout.SingleColumn;
            if (Opt("budget") != null) spec.BudgetAmount = Opt("budget");
            if (Opt("month") != null) spec.BudgetMonth = Opt("month");
            if (Opt("nature") != null) spec.Nature = Opt("nature") == "income" ? BudgetNature.Income : BudgetNature.Expense;
            if (Opt("threshold") != null) spec.ThresholdPercent = double.Parse(Opt("threshold"), System.Globalization.CultureInfo.InvariantCulture);
            spec.FromMonth = Month(Opt("from"));
            spec.ToMonth = Month(Opt("to"));
            var r = Cleaning.BudgetAnalyzer.Analyze(actual, budget, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteBudget(r);
            string N(double v) => Math.Round(v, 2).ToString(System.Globalization.CultureInfo.InvariantCulture);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("period", r.PeriodText), ("budget", Math.Round(r.TotalBudget, 2)), ("actual", Math.Round(r.TotalActual, 2)), ("variance", Math.Round(r.TotalVariance, 2)),
                ("layout", spec.Layout.ToString()), ("lines", r.Lines.Select(l => $"{l.Label}:{N(l.Budget)}:{N(l.Actual)}:{l.Status}").ToList()),
                ("months", r.Months.Select(m => $"{m.Label}:{N(m.Budget)}:{N(m.Actual)}").ToList()),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// Multi-condition filter. Conditions are "Column~Op~Value~Value2" separated by "|" (Op = Equals, Contains, OneOf,
        /// Greater, Between, IsBlank...; list values in OneOf separated by ","). Options: any=1, target=flag, flag=Name,
        /// replace=1, visibleonly=1, write=0.
        /// </summary>
        public string FilterRecords(string sheet, string conditions, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var table = host.ReadSheetTable(sheet);
            var spec = new FilterSpec
            {
                MatchAll = Opt("any") != "1",
                Target = Opt("target") == "flag" ? FilterTarget.FlagColumn : FilterTarget.NewSheet,
                FlagName = Opt("flag") ?? "Matches filter",
                ReplaceExisting = Opt("replace") == "1"
            };
            foreach (var part in (conditions ?? string.Empty).Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var p = part.Split('~');
                if (p.Length < 2 || !Enum.TryParse(p[1].Trim(), true, out FilterOp op)) return Json.Obj(("ok", false), ("error", "Bad condition " + part));
                spec.Conditions.Add(new FilterCondition { Column = p[0].Trim(), Op = op, Value = p.Length > 2 ? p[2] : null, Value2 = p.Length > 3 ? p[3] : null });
            }
            if (Opt("visibleonly") == "1")
                spec.ExcludedSheetRows = host.GetHiddenRows(sheet, table.FirstDataRow, table.FirstDataRow + table.RowCount - 1);
            var r = Cleaning.RowFilter.Apply(table, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteFilter(r);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("matches", r.Rows.Count), ("checked", r.RowsChecked), ("perCondition", r.PerCondition.ToList()), ("description", r.Description),
                ("rows", r.Rows.Select(i => table.SheetRow(i)).ToList()), ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// Standard format for sheets of the active workbook ("A|B", "*" = all, empty = none) and/or every Excel file in a
        /// folder (copies in a "Formatted" subfolder; overwrite=1 replaces the originals). Options: font=Name, size=10,
        /// header=Green|Blue|Dark grey|Light grey|Light green|None, borders=all|outside|inside|header|none, width=50,
        /// numbers=0, freeze=0, filter=0, gridlines=1, replace=1 (existing copies).
        /// </summary>
        public string FormatStandard(string sheets, string folder, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var f = new StandardFormat();
            if (Opt("font") != null) f.FontName = Opt("font").Length == 0 ? null : Opt("font");
            if (Opt("size") != null) f.FontSize = double.Parse(Opt("size"), System.Globalization.CultureInfo.InvariantCulture);
            if (Opt("header") != null)
            {
                var h = Cleaning.SheetStandardizer.HeaderColours.FirstOrDefault(x => x.Name.StartsWith(Opt("header"), StringComparison.OrdinalIgnoreCase));
                if (h.Name != null) { f.HeaderFill = h.Fill; f.HeaderFontColor = h.Font; } else f.HeaderFill = -1;
            }
            if (Opt("borders") != null)
            {
                f.Borders = Opt("borders") != "none";
                if (f.Borders) f.BorderStyle = (BorderOption)Enum.Parse(typeof(BorderOption), Opt("borders"), true);
            }
            if (Opt("width") != null) f.MaxWidth = double.Parse(Opt("width"), System.Globalization.CultureInfo.InvariantCulture);
            f.NumberFormats = Opt("numbers") != "0";
            f.FreezeHeader = Opt("freeze") != "0";
            f.AutoFilter = Opt("filter") != "0";
            f.HideGridlines = Opt("gridlines") == "1";
            var host = _addIn.Services.Host;
            var lines = new List<SheetFormatLine>();
            if (!string.IsNullOrWhiteSpace(sheets))
            {
                var names = sheets.Trim() == "*" ? host.GetSheetNames().ToList() : sheets.Split('|').Select(x => x.Trim()).ToList();
                lines.AddRange(host.FormatSheets(names, f));
            }
            if (!string.IsNullOrWhiteSpace(folder))
            {
                bool overwrite = Opt("overwrite") == "1";
                string outDir = System.IO.Path.Combine(folder, "Formatted");
                foreach (var path in System.IO.Directory.GetFiles(folder).Where(p => new[] { ".xlsx", ".xlsm", ".xls" }.Contains(System.IO.Path.GetExtension(p).ToLowerInvariant()) && !System.IO.Path.GetFileName(p).StartsWith("~$", StringComparison.Ordinal)).OrderBy(p => p))
                {
                    string output = overwrite ? null : System.IO.Path.Combine(outDir, System.IO.Path.GetFileName(path));
                    if (output != null && System.IO.File.Exists(output) && Opt("replace") != "1") return Json.Obj(("ok", false), ("error", "Exists: " + output));
                    lines.AddRange(host.FormatFile(path, output, f));
                }
            }
            return Json.Obj(("ok", lines.Count > 0 && lines.All(l => l.Ok || l.Note != null && l.Note.Contains("skipped"))), ("lines", lines.Select(l => $"{l.Workbook}|{l.Sheet}|{l.Range}|{l.Amounts}|{l.Dates}|{(l.Ok ? "ok" : "no")}|{l.Note}").ToList()));
        });

        /// <summary>A sheet of the active workbook, or an Excel / CSV file when the name is an existing file path.</summary>
        private SourceTable ReadAny(string name)
        {
            var host = _addIn.Services.Host;
            return System.IO.File.Exists(name) ? host.ReadFileTable(name) : host.ReadSheetTable(name);
        }

        private static string Inv(object v) => v is double d ? Math.Round(d, 4).ToString("R", System.Globalization.CultureInfo.InvariantCulture) : v?.ToString() ?? "";

        public string Lookup(string targetSheet, string source, string keys, string bring, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var t = host.ReadSheetTable(targetSheet);
            var s = ReadAny(source);
            var spec = new Cleaning.LookupSpec
            {
                TargetName = targetSheet, SourceName = System.IO.File.Exists(source) ? System.IO.Path.GetFileName(source) : source,
                Keys = keys.Split('|').Select(p => p.Split('=')).Select(p => new ColumnPair(p[0].Trim(), (p.Length > 1 ? p[1] : p[0]).Trim())).ToList(),
                Bring = bring.Split('|').Select(x => x.Trim()).ToList(),
                NotFound = Opt("notfound"), Formulas = Opt("formulas") == "1", ReplaceExisting = Opt("replace") == "1",
                Multiple = (Opt("multiple") ?? "first") switch { "last" => Cleaning.LookupMultiple.Last, "sum" => Cleaning.LookupMultiple.Sum, "count" => Cleaning.LookupMultiple.Count, "join" => Cleaning.LookupMultiple.Join, _ => Cleaning.LookupMultiple.First }
            };
            if (Opt("asof") != null) { var p = Opt("asof").Split('='); spec.AsOfDate = new ColumnPair(p[0].Trim(), p[1].Trim()); }
            var r = Cleaning.LookupMerger.Lookup(t, s, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WriteLookup(r);
            var rows = new List<string>();
            for (int i = 0; i < t.RowCount; i++) rows.Add(string.Join("|", Enumerable.Range(0, r.Fields.Count).Select(j => Inv(r.Values[i, j]))));
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("error", written != null && !written.Success ? written.Message : null), ("address", written?.Address),
                ("fields", r.Fields.Select(f => f.Name).ToList()), ("matched", r.Matched), ("notMatched", r.NotMatched), ("several", r.SeveralMatches), ("rows", rows),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        public string CompareMany(string sources, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var list = new List<Cleaning.CompareSource>();
            foreach (var part in sources.Split('|'))
            {
                var bits = part.Split('>');
                string name = bits[0].Trim(), key = bits.Length > 1 ? bits[1].Trim() : null, value = bits.Length > 2 ? bits[2].Trim() : null;
                list.Add(new Cleaning.CompareSource { Name = System.IO.File.Exists(name) ? System.IO.Path.GetFileNameWithoutExtension(name) : name, Table = ReadAny(name), KeyColumn = key, ValueColumn = string.IsNullOrWhiteSpace(value) ? null : value });
            }
            var r = Cleaning.MultiCompare.Compare(list, double.Parse(Opt("tolerance") ?? "0.01", System.Globalization.CultureInfo.InvariantCulture));
            OperationResult written = null;
            if (Opt("write") != "0") written = _addIn.Services.Host.WriteCompare(r);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("lines", r.Lines.Select(l => $"{l.Key}|{l.Status}|{string.Join(";", l.Values.Select(Inv))}").ToList()), ("warnings", r.Warnings));
        });

        public string StockCheck(string book, string count, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var spec = new Cleaning.StockSpec
            {
                BookName = book, CountName = count, BookItem = Opt("item"), BookDescription = Opt("desc"), BookQty = Opt("qty"),
                Opening = Opt("opening"), Inward = Opt("inward"), Outward = Opt("outward"), Rate = Opt("rate"),
                CountItem = Opt("citem") ?? Opt("item"), CountQty = Opt("cqty"),
                Tolerance = double.Parse(Opt("tolerance") ?? "0", System.Globalization.CultureInfo.InvariantCulture)
            };
            var r = Cleaning.StockReconciler.Reconcile(ReadAny(book), ReadAny(count), spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = _addIn.Services.Host.WriteStock(r);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("lines", r.Lines.Select(l => $"{l.Item}|{l.Status}|{Inv(l.BookQty)}|{Inv(l.CountQty)}|{Inv(l.Difference)}|{Inv(l.DifferenceValue)}").ToList()), ("warnings", r.Warnings));
        });

        public string Audit(string action) => Run(() =>
        {
            var host = _addIn.Services.Host;
            OperationResult op = null;
            switch ((action ?? "status").ToLowerInvariant())
            {
                case "on": op = host.SetAudit(true); break;
                case "off": op = host.SetAudit(false); break;
                case "report": op = host.AuditReport(); break;
                case "clear": op = host.ClearAudit(); break;
            }
            var st = host.GetAudit(1000);
            return Json.Obj(("ok", op?.Success ?? true), ("message", op?.Message), ("sheet", op?.SheetName), ("error", op != null && !op.Success ? op.Message : null),
                ("tracking", st.Tracking), ("total", st.Total), ("pending", st.Pending),
                ("entries", st.Entries.Select(e => $"{e.User}|{e.Sheet}|{e.Cell}|{e.OldValue}|{e.NewValue}|{e.Note}").ToList()));
        });

        /// <summary>Payroll with the suggested columns. Options: month=yyyy-MM, pt=State, tds=none|column|estimate, pf=0, esic=0, cap=0, write=0.</summary>
        public string Payroll(string sheet, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var t = host.ReadSheetTable(sheet);
            var spec = Cleaning.PayrollCalculator.Suggest(t);
            if (Opt("month") != null) spec.Month = DateTime.ParseExact(Opt("month"), "yyyy-MM", System.Globalization.CultureInfo.InvariantCulture);
            spec.PtSlabs = Cleaning.PayrollCalculator.PtPresets.FirstOrDefault(p => string.Equals(p.State, Opt("pt") ?? "Maharashtra", StringComparison.OrdinalIgnoreCase)).Slabs;
            if (Opt("tds") != null) spec.Tds = Opt("tds") == "estimate" ? TdsMode.EstimateNewRegime : Opt("tds") == "column" ? TdsMode.FromColumn : TdsMode.None;
            if (Opt("pf") == "0") spec.Pf = false;
            if (Opt("esic") == "0") spec.Esic = false;
            if (Opt("cap") == "0") spec.PfCap = false;
            var r = Cleaning.PayrollCalculator.Calculate(t, spec);
            OperationResult written = null;
            if (Opt("write") != "0") written = host.WritePayroll(r);
            string N(double v) => Math.Round(v, 2).ToString(System.Globalization.CultureInfo.InvariantCulture);
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("earnings", spec.EarningColumns), ("lines", r.Lines.Select(l => $"{l.Employee}:{N(l.Gross)}:{N(l.PfEmployee)}:{N(l.EsicEmployee)}:{N(l.ProfessionalTax)}:{N(l.Tds)}:{N(l.NetPay)}:{N(l.CostToCompany)}").ToList()),
                ("warnings", r.Warnings.Concat(written?.Warnings ?? new List<string>()).ToList()));
        });

        /// <summary>
        /// Email reports as .eml files (the only mode used by tests: nothing is sent). Options: email=Column, or
        /// recipients=Sheet;key=;to=;cc=;name=, amount=Column, folder=Path, attach=0, table=1, subject=, body=.
        /// </summary>
        public string EmailReports(string sheet, string splitColumn, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var t = host.ReadSheetTable(sheet);
            var recipients = Opt("recipients") != null ? host.ReadSheetTable(Opt("recipients")) : null;
            var spec = new EmailSpec
            {
                SplitColumn = splitColumn, EmailColumn = Opt("email"), RecipientKeyColumn = Opt("key"), RecipientEmailColumn = Opt("to"), RecipientCcColumn = Opt("cc"), RecipientNameColumn = Opt("name"),
                AmountColumn = Opt("amount"), AttachExcel = Opt("attach") != "0", TableInBody = Opt("table") == "1", Output = EmailOutput.EmlFiles, Folder = Opt("folder")
            };
            if (Opt("subject") != null) spec.Subject = Opt("subject");
            if (Opt("body") != null) spec.Body = Opt("body").Replace("\\n", "\n");
            var plan = Cleaning.EmailPlanner.Plan(t, recipients, spec, DateTime.Today);
            var ready = plan.Items.Where(i => i.Problem == null).ToList();
            string temp = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ExcelAI-mail-" + Guid.NewGuid().ToString("N"));
            var written = new List<string>();
            try
            {
                var files = new Dictionary<string, string>(StringComparer.Ordinal);
                if (spec.AttachExcel && ready.Count > 0)
                {
                    System.IO.Directory.CreateDirectory(temp);
                    var split = Cleaning.ColumnSplitter.Plan(t, new SplitSpec { Column = splitColumn, IncludeBlanks = false, Values = new HashSet<string>(ready.Select(i => i.Key), StringComparer.Ordinal), Target = SplitTarget.Files, Folder = temp });
                    using (var writer = host.BeginSplit(split))
                        foreach (var g in split.Groups) files[g.Key] = writer.Write(g, System.IO.Path.Combine(temp, g.FileName));
                }
                foreach (var item in ready)
                {
                    files.TryGetValue(item.Key, out var att);
                    written.Add(Cleaning.Mailer.WriteEml(item, Cleaning.EmailPlanner.Html(item, t, spec.TableInBody), att, spec.Folder, null));
                }
            }
            finally { if (System.IO.Directory.Exists(temp)) System.IO.Directory.Delete(temp, true); }
            return Json.Obj(("ok", true), ("emails", plan.Items.Select(i => $"{i.Value}|{i.To}|{i.Subject}|{i.Rows.Count}|{i.Problem}").ToList()), ("files", written.Select(System.IO.Path.GetFileName).ToList()), ("warnings", plan.Warnings));
        });

        /// <summary>PDF import. Options: pages=1-3, daterows=0, join=0, write=0.</summary>
        public string PdfImport(string path, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var table = Cleaning.PdfTableReader.Read(new PdfImportSpec { Path = path, Pages = Opt("pages"), DateRowsOnly = Opt("daterows") != "0", JoinWrappedLines = Opt("join") != "0" });
            OperationResult written = null;
            if (Opt("write") != "0") written = _addIn.Services.Host.WritePdfTable(table);
            string V(object v) => v is double d ? d.ToString("R", System.Globalization.CultureInfo.InvariantCulture) : v?.ToString() ?? "";
            return Json.Obj(("ok", written?.Success ?? true), ("message", written?.Message), ("sheet", written?.SheetName), ("error", written != null && !written.Success ? written.Message : null),
                ("headers", table.Headers), ("rows", table.Rows.Select(r => string.Join("|", r.Select(V))).ToList()), ("pages", table.PageCount), ("warnings", table.Warnings));
        });

        public string SplitColumn(string sheet, string column, string target, string folder, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var host = _addIn.Services.Host;
            var table = host.ReadSheetTable(sheet);
            var spec = new SplitSpec
            {
                Column = column,
                IncludeBlanks = Opt("blanks") != "0",
                Target = string.Equals(target, "Files", StringComparison.OrdinalIgnoreCase) ? SplitTarget.Files : SplitTarget.Sheets,
                Folder = folder,
                NamePrefix = Opt("prefix"),
                Zip = Opt("zip") == "1",
                KeepFilesAfterZip = Opt("keepfiles") != "0"
            };
            if (Opt("values") != null)
                spec.Values = new HashSet<string>(Opt("values").Split('|').Select(v => Cleaning.ColumnSplitter.KeyOf(v, false).Key), StringComparer.Ordinal);
            if (Opt("visibleonly") == "1")
                spec.ExcludedSheetRows = host.GetHiddenRows(sheet, table.FirstDataRow, table.FirstDataRow + table.RowCount - 1);
            var plan = Cleaning.ColumnSplitter.Plan(table, spec);
            bool replace = Opt("replace") == "1";
            var existing = new HashSet<string>(host.GetSheetNames(), StringComparer.OrdinalIgnoreCase);
            string dir = folder;
            if (spec.Target == SplitTarget.Sheets && !replace && plan.Groups.Any(g => existing.Contains(g.SheetName)))
                return Json.Obj(("ok", false), ("error", "Sheets exist: " + string.Join(", ", plan.Groups.Where(g => existing.Contains(g.SheetName)).Select(g => g.SheetName))));
            if (spec.Target == SplitTarget.Files)
            {
                System.IO.Directory.CreateDirectory(folder);
                if (!replace && plan.Groups.Any(g => System.IO.File.Exists(System.IO.Path.Combine(folder, g.FileName))))
                    return Json.Obj(("ok", false), ("error", "Files exist in " + folder));
                if (!spec.KeepFilesAfterZip) { dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ExcelAI-split-" + Guid.NewGuid().ToString("N")); System.IO.Directory.CreateDirectory(dir); }
            }
            var outputs = new List<string>();
            List<string> warnings;
            using (var writer = host.BeginSplit(plan))
            {
                foreach (var g in plan.Groups) outputs.Add(writer.Write(g, spec.Target == SplitTarget.Files ? System.IO.Path.Combine(dir, g.FileName) : null));
                warnings = writer.Warnings;
            }
            string zip = null;
            if (spec.Target == SplitTarget.Files && spec.Zip)
            {
                zip = System.IO.Path.Combine(folder, Cleaning.ColumnSplitter.FileName($"{sheet} by {column}") + ".zip");
                if (System.IO.File.Exists(zip)) System.IO.File.Delete(zip);
                using (var archive = System.IO.Compression.ZipFile.Open(zip, System.IO.Compression.ZipArchiveMode.Create))
                    foreach (var f in outputs) System.IO.Compression.ZipFileExtensions.CreateEntryFromFile(archive, f, System.IO.Path.GetFileName(f));
                if (!spec.KeepFilesAfterZip) System.IO.Directory.Delete(dir, true);
            }
            return Json.Obj(("ok", true), ("groups", plan.Groups.Select(g => g.Value).ToList()), ("names", plan.Groups.Select(g => spec.Target == SplitTarget.Files ? g.FileName : g.SheetName).ToList()),
                ("rows", plan.Groups.Select(g => g.Rows.Count).ToList()), ("records", plan.RecordCount), ("blankRows", plan.BlankRows), ("filteredOut", plan.FilteredOut),
                ("zip", zip), ("warnings", plan.Warnings.Concat(warnings).ToList()));
        });

        public string AutoFormat(string scope, string options) => Run(() =>
        {
            var opts = Options(options);
            string Opt(string k) => opts.TryGetValue(k, out var v) ? v : null;
            var o = new AutoFormatOptions
            {
                Scope = string.Equals(scope, "Sheet", StringComparison.OrdinalIgnoreCase) ? FormatScope.Sheet : FormatScope.Selection,
                ColumnWidth = Opt("width") != "0",
                MaxColumnWidth = double.TryParse(Opt("max"), NumberStyles.Float, CultureInfo.InvariantCulture, out double m) ? m : 60,
                WrapCappedColumns = Opt("wrap") != "0",
                RowHeight = Opt("height") != "0",
                Borders = Opt("borders") != "0",
                BorderStyle = Enum.TryParse(Opt("style") ?? "All", true, out BorderOption b) ? b : BorderOption.All
            };
            var host = _addIn.Services.Host;
            string target = host.DescribeFormatTarget(o.Scope);
            var r = host.AutoFormat(o);
            return Json.Obj(("ok", r.Success), ("message", r.Message), ("target", target), ("warnings", r.Warnings));
        });

        public string FormatAsTable() => Run(() =>
        {
            if (_profile == null) return Json.Obj(("ok", false), ("error", "Analyze first."));
            var formats = _profile.Columns.Where(c => c.Role == ColumnRole.Date).ToDictionary(c => c.Index, c => "dd-mmm-yyyy");
            var r = _addIn.Services.Host.FormatAsTable(_profile.Region, formats);
            return Json.Obj(("ok", r.Success), ("message", r.Message));
        });

        public string ExportActiveSheet(string format, string path) => Run(() =>
        {
            if (!Enum.TryParse(format, true, out ExportFormat f)) return Json.Obj(("ok", false), ("error", "Format must be Pdf, Workbook or Csv."));
            var r = _addIn.Services.Host.ExportActiveSheet(f, path);
            return Json.Obj(("ok", r.Success), ("message", r.Message), ("exists", System.IO.File.Exists(path)));
        });

        /// <summary>Creates the recommended dashboard and returns its preview numbers for comparison.</summary>
        public string CreateDashboard() => Run(() =>
        {
            var rec = _recommendations.FirstOrDefault(r => r.Dashboard != null);
            if (rec == null || _snapshot == null) return Json.Obj(("ok", false), ("error", "Analyze first; no dashboard was recommended for this data."));
            var preview = Dashboard.DashboardPlanner.Preview(rec.Dashboard, _snapshot, _profile);
            var result = _addIn.Services.Host.CreateDashboard(_profile.Region, rec.Dashboard);
            return Json.Obj(("ok", result.Success), ("message", result.Message), ("sheet", result.SheetName), ("warnings", result.Warnings),
                ("slicers", rec.Dashboard.SlicerFields), ("category", rec.Dashboard.Category),
                ("kpis", preview.Kpis.Select(k => k.Label + "=" + Convert.ToString(k.Value, System.Globalization.CultureInfo.InvariantCulture)).ToList()));
        });

        /// <summary>Builds the recommended report with the given title and writes it to a new sheet.</summary>
        public string CreateReport(string title, bool liveFormulas) => Run(() =>
        {
            var rec = _recommendations.FirstOrDefault(r => r.Report != null && string.Equals(r.Title, title, StringComparison.OrdinalIgnoreCase));
            if (rec == null || _snapshot == null) return Json.Obj(("ok", false), ("error", "Analyze first and pass the title of a recommended report."));
            var s = _addIn.Services;
            var doc = s.Reports.Build(rec.Report, _snapshot, _profile, s.Capabilities);
            var result = s.Host.CreateReport(_profile.Region, doc, liveFormulas);
            return Json.Obj(("ok", result.Success), ("message", result.Message), ("sheet", result.SheetName), ("formulas", doc.FormulaCount),
                ("tables", doc.Tables.Select(t => t.Title).ToList()));
        });

        public string Ping() => Json.Obj(("ok", true), ("version", GetType().Assembly.GetName().Version.ToString()),
            ("capabilities", _addIn.Services?.Capabilities.Description));

        public string AnalyzeSelection() => Run(() =>
        {
            var s = _addIn.Services;
            var region = s.Host.ResolveDataRegion();
            var snapshot = _addIn.Host.ReadDataset(region, s.MaxRowsToAnalyze);
            _profile = s.Profiler.Profile(snapshot);
            _recommendations = s.Recommendations.Recommend(_profile, new RecommendationContext { Capabilities = s.Capabilities, TargetSheet = region.SheetName });
            _snapshot = snapshot;
            _addIn.Panes?.Shell.SetAnalysis(_profile, _recommendations, snapshot);
            return Json.Obj(("ok", true), ("region", region.ToString()), ("rows", _profile.RowCount), ("columns", _profile.ColumnCount),
                ("hasHeader", region.HasHeader), ("duplicateRows", _profile.DuplicateRowCount), ("blankRows", _profile.BlankRowCount),
                ("elapsedMs", (long)_profile.Elapsed.TotalMilliseconds),
                ("columnRoles", _profile.Columns.Select(c => $"{c.Name}:{c.Role}:{c.DataType}:{c.Tag}").ToList()),
                ("insights", _profile.Insights.Select(i => i.Title).ToList()),
                ("recommendations", _recommendations.Select(r => $"{r.Kind}:{r.Title}").ToList()));
        });

        public string CreatePivotFromRecommendation(int index) => Run(() =>
        {
            var withPivot = _recommendations.Where(r => r.Pivot != null).ToList();
            if (_profile == null || index < 0 || index >= withPivot.Count) return Json.Obj(("ok", false), ("error", "Analyze first and pass a valid PivotTable recommendation index."));
            var spec = withPivot[index].Pivot;
            var errors = Pivot.PivotSpecValidator.Validate(spec, _profile);
            if (errors.Count > 0) return Json.Obj(("ok", false), ("error", string.Join(" ", errors)));
            var result = _addIn.Services.Host.CreatePivotTable(_profile.Region, spec);
            return Json.Obj(("ok", result.Success), ("title", spec.Name), ("message", result.Message), ("sheet", result.SheetName), ("warnings", result.Warnings));
        });

        public string GenerateFormulas(string request) => Run(() =>
        {
            if (_profile == null) return Json.Obj(("ok", false), ("error", "Analyze first."));
            var s = _addIn.Services;
            var r = s.Generator.Generate(request, FormulaContext.From(_profile, s.Capabilities, s.Host.GetContext().SheetName));
            return Json.Obj(("ok", r.Success), ("interpretation", r.Interpretation), ("formulas", r.Suggestions.Select(x => x.Formula).ToList()), ("warnings", r.Warnings));
        });

        public string InsertFormula(string formula) => Run(() =>
        {
            var s = _addIn.Services;
            var check = s.Validator.Check(formula, s.Capabilities);
            if (!check.IsValid) return Json.Obj(("ok", false), ("error", string.Join("; ", check.Issues.Select(i => i.Title))));
            var cell = s.Host.GetActiveCell();
            if (!cell.IsEmpty) return Json.Obj(("ok", false), ("error", "Active cell is not empty; the task pane asks for confirmation, automation refuses."));
            var result = s.Host.InsertFormula(formula, false);
            var after = s.Host.GetActiveCell();
            return Json.Obj(("ok", result.Success), ("message", result.Message), ("value", after.DisplayText), ("warnings", result.Warnings));
        });

        public string CheckFormula(string formula) => Run(() =>
        {
            var s = _addIn.Services;
            var check = s.Validator.Check(formula, s.Capabilities);
            return Json.Obj(("ok", true), ("valid", check.IsValid), ("issues", check.Issues.Select(i => $"{i.Severity}:{i.Title}").ToList()),
                ("steps", check.Explanation?.Steps.Select(x => x.FunctionName).ToList() ?? new List<string>()),
                ("suggestions", check.Issues.Where(i => i.HasSuggestion).Select(i => i.SuggestedFormula).ToList()));
        });

        public string RefreshAllPivotTables() => Run(() =>
        {
            var r = _addIn.Services.Host.RefreshAllPivotTables();
            return Json.Obj(("ok", r.Success), ("message", r.Message), ("warnings", r.Warnings));
        });

        public string ShowPane(string page) => Run(() =>
        {
            _addIn.Panes.Show(Enum.TryParse(page, true, out Page p) ? p : Page.Home);
            return Json.Obj(("ok", true), ("visible", _addIn.Panes.IsVisible));
        });

        private string Run(Func<string> action)
        {
            if (_addIn.Services == null) return Json.Obj(("ok", false), ("error", "The add-in did not start correctly; see the log file."));
            try { return action(); }
            catch (Exception ex)
            {
                _addIn.Services.Log.Error("Automation call failed.", ex);
                var at = new System.Diagnostics.StackTrace(ex, true).GetFrames()?.FirstOrDefault(f => f.GetFileLineNumber() > 0);
                string where = at == null ? string.Empty : $" (at {at.GetMethod()?.DeclaringType?.Name}.{at.GetMethod()?.Name}, {System.IO.Path.GetFileName(at.GetFileName())}:{at.GetFileLineNumber()})";
                return Json.Obj(("ok", false), ("error", ex.GetType().Name + ": " + ex.Message + where));
            }
        }
    }

    /// <summary>Minimal JSON writer for the automation results (no external dependency).</summary>
    internal static class Json
    {
        public static string Obj(params (string Key, object Value)[] props)
        {
            var sb = new StringBuilder("{");
            for (int i = 0; i < props.Length; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append(Str(props[i].Key)).Append(':').Append(Value(props[i].Value));
            }
            return sb.Append('}').ToString();
        }

        private static string Value(object v) => v switch
        {
            null => "null",
            bool b => b ? "true" : "false",
            int n => n.ToString(CultureInfo.InvariantCulture),
            long n => n.ToString(CultureInfo.InvariantCulture),
            double d => d.ToString("R", CultureInfo.InvariantCulture),
            string s => Str(s),
            System.Collections.IEnumerable e => "[" + string.Join(",", e.Cast<object>().Select(Value)) + "]",
            _ => Str(v.ToString())
        };

        private static string Str(string s)
        {
            var sb = new StringBuilder("\"");
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < 0x20) sb.Append("\\u").Append(((int)c).ToString("x4"));
                        else sb.Append(c);
                        break;
                }
            }
            return sb.Append('"').ToString();
        }
    }
}

