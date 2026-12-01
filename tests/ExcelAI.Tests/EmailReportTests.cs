using System;
using System.IO;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class EmailReportTests
    {
        private static SourceTable Table(string name, string[] headers, params object[][] rows)
        {
            var t = new SourceTable { Name = name, Headers = headers, FirstDataRow = 2, NumberFormats = headers.Select(h => "General").ToArray(), Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static SourceTable Sales() => Table("Sales", new[] { "Center", "Bill No", "Amount", "Manager Email" },
            new object[] { "Pune", "B1", 1000.0, "pune@example.com" },
            new object[] { "pune ", "B2", 500.5, "pune@example.com" },
            new object[] { "Delhi", "B3", 2000.0, "delhi.head@example.com; delhi.acc@example.com" },
            new object[] { "Mumbai", "B4", 300.0, "not-an-address" },
            new object[] { "Chennai", "B5", 100.0, null });

        private static SourceTable Book() => Table("Recipients", new[] { "Center", "Email", "CC", "Manager" },
            new object[] { "PUNE", "pune@example.com", "boss@example.com", "Asha" },
            new object[] { "Delhi", "delhi@example.com", null, "Bala" },
            new object[] { "Delhi", "delhi2@example.com", null, null });

        [Fact]
        public void PlansFromAnEmailColumn()
        {
            var spec = new EmailSpec { SplitColumn = "Center", EmailColumn = "Manager Email", AmountColumn = "Amount", Subject = "{Value} - {Month}", Body = "Hi {Name}: {Rows} bills, {Total}" };
            var p = EmailPlanner.Plan(Sales(), null, spec, new DateTime(2026, 11, 5));
            Assert.Equal(new[] { "Pune", "Delhi", "Mumbai", "Chennai" }, p.Items.Select(i => i.Value));
            var pune = p.Items[0];
            Assert.Equal(2, pune.Rows.Count);                             // "pune " joins "Pune"
            Assert.Equal("pune@example.com", pune.To);                    // duplicates removed
            Assert.Equal("Pune - October 2026", pune.Subject);
            Assert.Equal($"Hi Pune: 2 bills, {1500.5.ToString("N2")}", pune.Body);
            Assert.Equal("delhi.head@example.com; delhi.acc@example.com", p.Items[1].To);
            Assert.Contains("not an email", p.Items[2].Problem);
            Assert.Contains("no email", p.Items[3].Problem);
            Assert.Contains(p.Warnings, w => w.Contains("2 of 4"));
        }

        [Fact]
        public void PlansFromARecipientsSheet()
        {
            var spec = new EmailSpec { SplitColumn = "Center", RecipientKeyColumn = "Center", RecipientEmailColumn = "Email", RecipientCcColumn = "CC", RecipientNameColumn = "Manager", Values = new System.Collections.Generic.HashSet<string> { "PUNE", "DELHI", "MUMBAI" } };
            var p = EmailPlanner.Plan(Sales(), Book(), spec, new DateTime(2026, 11, 5));
            Assert.Equal(3, p.Items.Count);                               // Chennai not ticked
            Assert.Equal("boss@example.com", p.Items[0].Cc);
            Assert.Equal("Asha", p.Items[0].Name);
            Assert.StartsWith("Dear Asha,", p.Items[0].Body);
            Assert.Equal("delhi@example.com; delhi2@example.com", p.Items[1].To);   // two rows for Delhi: both receive it
            Assert.Contains("no row for Mumbai", p.Items[2].Problem);
        }

        [Fact]
        public void WritesEmlDraftsWithAttachmentAndTable()
        {
            var spec = new EmailSpec { SplitColumn = "Center", EmailColumn = "Manager Email", TableInBody = true };
            var data = Sales();
            var p = EmailPlanner.Plan(data, null, spec, new DateTime(2026, 11, 5));
            var dir = Path.Combine(Path.GetTempPath(), "ExcelAI-eml-test-" + Guid.NewGuid().ToString("N"));
            var att = Path.Combine(dir, "Pune.xlsx");
            Directory.CreateDirectory(dir);
            File.WriteAllText(att, "fake workbook");
            try
            {
                var html = EmailPlanner.Html(p.Items[0], data, true);
                Assert.Contains("<table", html);
                Assert.Contains("B2", html);
                var path = Mailer.WriteEml(p.Items[0], html, att, dir, null);
                Assert.Equal("Pune.eml", Path.GetFileName(path));
                var eml = File.ReadAllText(path);
                Assert.Contains("X-Unsent: 1", eml);
                Assert.Contains("To: pune@example.com", eml);
                Assert.Contains("Pune.xlsx", eml);
            }
            finally { Directory.Delete(dir, true); }
        }

        [Fact]
        public void Templates()
        {
            Assert.Equal("A Pune {Unknown}", EmailPlanner.Render("A {VALUE} {Unknown}", new System.Collections.Generic.Dictionary<string, string> { ["value"] = "Pune" }));
            Assert.True(EmailPlanner.IsAddress("a.b@c.co.in"));
            Assert.False(EmailPlanner.IsAddress("a@b"));
            Assert.Equal(new[] { "a@x.com", "b@y.com" }, EmailPlanner.SplitAddresses("a@x.com; <b@y.com>,"));
        }
    }
}
