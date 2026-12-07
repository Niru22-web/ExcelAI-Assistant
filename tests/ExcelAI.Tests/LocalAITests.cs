using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using ExcelAI.Analysis;
using ExcelAI.Core.Models;
using ExcelAI.Formulas;
using ExcelAI.LocalAI;
using Xunit;

namespace ExcelAI.Tests
{
    public class LocalAITests
    {
        private static readonly DatasetSnapshot Snap = BuildData();
        private static readonly DatasetProfile Profile = new DatasetProfiler().Profile(Snap);
        private static IntentContext Ctx() => new IntentContext { Profile = Profile, Capabilities = ExcelCapabilities.ForLevel(ExcelVersionLevel.Microsoft365) };

        private static DatasetSnapshot BuildData()
        {
            var s = TestData.Sales(1200, 31);
            // Give TXN000001 both a Void and a Refund row.
            s.Columns[0][1] = s.Columns[0][0];
            s.Columns[4][0] = "Void";
            s.Columns[4][1] = "Refund";
            return s;
        }

        private static ValidatedAction Rules(string text)
        {
            var a = new RuleBasedIntentEngine().Interpret(text, Ctx());
            var (v, errors) = ActionValidator.Validate(a, Profile);
            Assert.True(v != null, $"'{text}' -> {a.Action}: {string.Join("; ", errors)}");
            return v;
        }

        [Fact]
        public void RulesUnderstandTheExampleRequests()
        {
            var cw = Rules("Show me center-wise revenue");
            Assert.Equal(ActionType.Summarize, cw.Type);
            Assert.Equal("Center", cw.GroupBy.Name);
            Assert.Equal("Amount", cw.Measure.Name);

            var dup = Rules("Find duplicate txn ids");
            Assert.Equal(ActionType.FindDuplicates, dup.Type);
            Assert.Equal("Txn ID", dup.Column.Name);

            var both = Rules("Find transactions where Void and Refund both exist");
            Assert.Equal(ActionType.FindIdsWithValues, both.Type);
            Assert.Equal("Txn ID", both.Column.Name);
            Assert.Equal("Status", both.Columns2.Name);
            Assert.Equal(new[] { "Refund", "Void" }, both.Values.OrderBy(x => x).ToArray());

            Assert.Equal(ReportKind.MonthlyMis, Rules("Create a monthly summary report").Report);
            Assert.Equal(ActionType.CreateDashboard, Rules("Create a dashboard using this dataset").Type);
            var ex = Rules("Explain this formula =SUMIFS(F:F,C:C,\"Pune\")");
            Assert.Equal(ActionType.ExplainFormula, ex.Type);
            Assert.Equal("=SUMIFS(F:F,C:C,\"Pune\")", ex.Formula);
            const string let = "=LET(ids,UNIQUE(FILTER(Table4[master_id],Table4[trans_type]=\"Void\")),FILTER(ids,COUNTIFS(Table4[master_id],ids,Table4[trans_type],\"REFUND\")>0,\"\"))";
            Assert.Equal(let, Rules(let + "  explain this formula").Formula);
            Assert.Equal(let, Rules("Explain " + let + " please?").Formula);
            Assert.Equal(let, Rules(let).Formula);
            Assert.Equal(ActionType.ExplainFormula, Rules(let).Type);
            Assert.Equal("=A1 + B1", RuleBasedIntentEngine.ExtractFormula("what does =A1 + B1 do"));
            // A formula with a real error is kept whole so the error is reported, not hidden.
            Assert.Equal("=SUM(A1,", RuleBasedIntentEngine.ExtractFormula("explain =SUM(A1,"));
            Assert.Equal(ActionType.CleanData, Rules("clean the data").Type);
            Assert.Equal(ActionType.CreatePivot, Rules("make a pivot of amount by department").Type);
        }

        [Fact]
        public void CalculationsComeFromTheQueryEngine()
        {
            var v = Rules("total amount for Pune where status is Paid");
            Assert.Equal(ActionType.Calculate, v.Type);
            var (value, rows) = new QueryEngine(Snap).Calculate(v.Measure, v.Aggregation, v.Conditions);
            var direct = Enumerable.Range(0, Snap.RowCount).Where(r => (string)Snap.Columns[2][r] == "Pune" && (string)Snap.Columns[4][r] == "Paid").ToList();
            Assert.Equal(direct.Count, rows);
            Assert.Equal(direct.Sum(r => (double)Snap.Columns[5][r]), value, 6);

            var both = Rules("Find transactions where Void and Refund both exist");
            var ids = new QueryEngine(Snap).IdsWithAllValues(both.Column, both.Columns2, both.Values);
            Assert.Contains(ids, m => m.Id == "TXN000001" && m.WorksheetRows.SequenceEqual(new[] { 2, 3 }));

            var dups = new QueryEngine(Snap).Duplicates(Profile.Column("Txn ID"));
            Assert.Equal("TXN000001", dups.Single().Label);
        }

        [Fact]
        public void ValidatorRejectsAnythingOutsideTheSchema()
        {
            Assert.Null(ActionValidator.Validate(new AssistantAction { Action = "DeleteSheet" }, Profile).action);
            Assert.Null(ActionValidator.Validate(new AssistantAction { Action = "RunMacro", Request = "Kill all" }, Profile).action);
            var unknownColumn = ActionValidator.Validate(new AssistantAction { Action = "Summarize", GroupBy = "Salary Band", Measure = "Amount" }, Profile);
            Assert.Null(unknownColumn.action);
            Assert.Contains(unknownColumn.errors, e => e.Contains("no column called \"Salary Band\""));
            var badNumber = new AssistantAction { Action = "Calculate", Measure = "Amount" };
            badNumber.Conditions.Add(new ActionCondition { Column = "Amount", Op = ">", Value = "lots" });
            Assert.Null(ActionValidator.Validate(badNumber, Profile).action);
            var badOp = new AssistantAction { Action = "FilterRows" };
            badOp.Conditions.Add(new ActionCondition { Column = "Center", Op = "; DROP TABLE", Value = "x" });
            Assert.Null(ActionValidator.Validate(badOp, Profile).action);

            var month = new AssistantAction { Action = "Calculate", Measure = "amount", Aggregation = "SUM" };
            month.Conditions.Add(new ActionCondition { Column = "txn date", Op = "=", Value = "2025-03" });
            var (ok, _) = ActionValidator.Validate(month, Profile);
            Assert.Equal(2, ok.Conditions.Count);
            Assert.Equal(new DateTime(2025, 4, 1), ok.Conditions[1].Value);
            var year = new AssistantAction { Action = "Calculate", Measure = "Amount" };
            year.Conditions.Add(new ActionCondition { Column = "Txn Date", Op = "=", Value = "2025" });
            Assert.Equal(new DateTime(2026, 1, 1), ActionValidator.Validate(year, Profile).action.Conditions[1].Value);
        }

        [Theory]
        [InlineData("http://localhost:11434", true)]
        [InlineData("http://127.0.0.1:8080", true)]
        [InlineData("http://[::1]:8080", true)]
        [InlineData("http://192.168.1.20:11434", false)]
        [InlineData("https://api.openai.com/v1", false)]
        [InlineData("ftp://localhost/", false)]
        [InlineData("localhost:11434", false)]
        public void OnlyLocalEndpointsAreAllowed(string url, bool allowed) => Assert.Equal(allowed, AiSettings.IsLocalEndpoint(url, out _));

        [Fact]
        public void ParsesModelOutputTolerantly()
        {
            var a = LocalModelEngine.ParseAction("Sure!\n```json\n{\"action\":\"FilterRows\",\"conditions\":[{\"column\":\"Status\",\"op\":\"=\",\"value\":\"Paid\"}],\"top_n\":5}\n```");
            Assert.Equal("FilterRows", a.Action);
            Assert.Equal("Paid", a.Conditions.Single().Value);
            Assert.Equal(5, a.TopN);
            Assert.Throws<FormatException>(() => LocalModelEngine.ParseAction("I cannot help with that."));
            Assert.Throws<FormatException>(() => LocalModelEngine.ParseAction("{\"action\": }"));
        }

        [Fact]
        public void PromptDescribesColumnsAndSchema()
        {
            var prompt = LocalModelEngine.SystemPrompt(Ctx());
            Assert.Contains("- Center | Text | Category |", prompt);
            Assert.Contains("\"enum\":[\"Help\"", prompt);
            Assert.Contains("Never calculate numbers yourself", prompt);
        }

        [Fact]
        public async Task UsesOllamaAndKeepsTheModelLoaded()
        {
            using var server = new FakeServer(_ => Reply("{\"message\":{\"role\":\"assistant\",\"content\":\"{\\\"action\\\":\\\"Summarize\\\",\\\"group_by\\\":\\\"Center\\\",\\\"measure\\\":\\\"Amount\\\",\\\"aggregation\\\":\\\"sum\\\"}\"}}"));
            var settings = new AiSettings { Mode = AiMode.Ollama, Endpoint = server.Url, Model = "llama3.2:3b", GpuLayers = 0, Threads = 4 };
            var outcome = await new IntentService().ResolveAsync("center wise amount please", Ctx(), settings, CancellationToken.None);
            Assert.Null(outcome.FallbackReason);
            Assert.Equal("Ollama llama3.2:3b", outcome.Source);
            Assert.Equal(ActionType.Summarize, outcome.Action.Type);
            Assert.Equal("Center", outcome.Action.GroupBy.Name);
            var request = server.Requests.Single();
            Assert.StartsWith("POST /api/chat", request);
            Assert.Contains("\"keep_alive\":\"30m\"", request);
            Assert.Contains("\"format\":{\"type\":\"object\"", request);
            Assert.Contains("\"num_gpu\":0", request);
            Assert.Contains("\"num_thread\":4", request);
        }

        [Fact]
        public async Task UsesLlamaCppServer()
        {
            using var server = new FakeServer(_ => Reply("{\"choices\":[{\"message\":{\"role\":\"assistant\",\"content\":\"{\\\"action\\\":\\\"FindDuplicates\\\",\\\"column\\\":\\\"Txn ID\\\"}\"}}]}"));
            var settings = new AiSettings { Mode = AiMode.LlamaCpp, Endpoint = server.Url };
            var outcome = await new IntentService().ResolveAsync("dupes?", Ctx(), settings, CancellationToken.None);
            Assert.Equal(ActionType.FindDuplicates, outcome.Action.Type);
            Assert.StartsWith("POST /v1/chat/completions", server.Requests.Single());
            Assert.Contains("\"response_format\":{\"type\":\"json_object\"", server.Requests.Single());
        }

        [Fact]
        public async Task FallsBackToRulesWhenTheModelMisbehavesOrIsMissing()
        {
            using (var server = new FakeServer(_ => Reply("{\"message\":{\"content\":\"{\\\"action\\\":\\\"FormatHardDrive\\\"}\"}}")))
            {
                var bad = await new IntentService().ResolveAsync("show me center-wise revenue", Ctx(), new AiSettings { Mode = AiMode.Ollama, Endpoint = server.Url }, CancellationToken.None);
                Assert.Contains("rejected", bad.FallbackReason);
                Assert.Equal("built-in rules", bad.Source);
                Assert.Equal(ActionType.Summarize, bad.Action.Type);
            }
            int freePort = FakeServer.FreePort();
            var missing = await new IntentService().ResolveAsync("show me center-wise revenue", Ctx(),
                new AiSettings { Mode = AiMode.Ollama, Endpoint = $"http://127.0.0.1:{freePort}" }, CancellationToken.None);
            Assert.Contains("not reachable", missing.FallbackReason);
            Assert.Equal(ActionType.Summarize, missing.Action.Type);
            await Assert.ThrowsAsync<ExcelAI.Core.Models.UserFacingException>(() =>
                new IntentService().ResolveAsync("x", Ctx(), new AiSettings { Mode = AiMode.Ollama, Endpoint = "http://10.0.0.5:11434" }, CancellationToken.None)
                    .ContinueWith(t => { if (t.Result.FallbackReason?.Contains("not this computer") == true) throw new ExcelAI.Core.Models.UserFacingException(t.Result.FallbackReason); }));
        }

        private static string Reply(string json) =>
            "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nConnection: close\r\nContent-Length: " + Encoding.UTF8.GetByteCount(json) + "\r\n\r\n" + json;

        /// <summary>Minimal one-request-at-a-time HTTP server on 127.0.0.1 for testing the local model clients.</summary>
        private sealed class FakeServer : IDisposable
        {
            private readonly TcpListener _listener = new TcpListener(IPAddress.Loopback, 0);
            private readonly Func<string, string> _respond;
            private readonly CancellationTokenSource _cts = new CancellationTokenSource();
            public List<string> Requests { get; } = new List<string>();
            public string Url => "http://127.0.0.1:" + ((IPEndPoint)_listener.LocalEndpoint).Port;

            public FakeServer(Func<string, string> respond)
            {
                _respond = respond;
                _listener.Start();
                Task.Run(Loop);
            }

            public static int FreePort()
            {
                var l = new TcpListener(IPAddress.Loopback, 0);
                l.Start();
                int port = ((IPEndPoint)l.LocalEndpoint).Port;
                l.Stop();
                return port;
            }

            private async Task Loop()
            {
                while (!_cts.IsCancellationRequested)
                {
                    TcpClient client;
                    try { client = await _listener.AcceptTcpClientAsync(); } catch { return; }
                    using (client)
                    using (var stream = client.GetStream())
                    {
                        var buffer = new MemoryStream();
                        var chunk = new byte[8192];
                        int contentLength = -1, headerEnd = -1;
                        while (true)
                        {
                            int n = await stream.ReadAsync(chunk, 0, chunk.Length);
                            if (n <= 0) break;
                            buffer.Write(chunk, 0, n);
                            string sofar = Encoding.UTF8.GetString(buffer.ToArray());
                            if (headerEnd < 0 && (headerEnd = sofar.IndexOf("\r\n\r\n", StringComparison.Ordinal)) >= 0)
                            {
                                var m = System.Text.RegularExpressions.Regex.Match(sofar, @"Content-Length:\s*(\d+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                contentLength = m.Success ? int.Parse(m.Groups[1].Value) : 0;
                            }
                            if (headerEnd >= 0 && buffer.Length >= headerEnd + 4 + contentLength) break;
                        }
                        string request = Encoding.UTF8.GetString(buffer.ToArray());
                        lock (Requests) Requests.Add(request.Substring(0, request.IndexOf(' ') + request.Substring(request.IndexOf(' ') + 1).IndexOf(' ') + 1) + " " + request.Substring(Math.Max(0, headerEnd + 4)));
                        var bytes = Encoding.UTF8.GetBytes(_respond(request));
                        await stream.WriteAsync(bytes, 0, bytes.Length);
                    }
                }
            }

            public void Dispose()
            {
                _cts.Cancel();
                _listener.Stop();
            }
        }
    }
}
