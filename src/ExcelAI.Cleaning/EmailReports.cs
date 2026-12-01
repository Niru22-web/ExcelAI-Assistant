using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>Plans one email per value of a column: recipients, subject and body from templates, rows and total.</summary>
    public static class EmailPlanner
    {
        private static readonly Regex Address = new Regex(@"^[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+$", RegexOptions.Compiled);

        public static List<string> SplitAddresses(string s) =>
            (s ?? string.Empty).Split(new[] { ';', ',', '\n', ' ' }, StringSplitOptions.RemoveEmptyEntries).Select(a => a.Trim().Trim('<', '>')).Where(a => a.Length > 0).ToList();

        public static bool IsAddress(string s) => s != null && Address.IsMatch(s);

        /// <summary>Fills {Value} {Name} {Rows} {Total} {Month} {Date} {Sheet} {Column} (case-insensitive).</summary>
        public static string Render(string template, IDictionary<string, string> tokens) =>
            Regex.Replace(template ?? string.Empty, @"\{(\w+)\}", m => tokens.TryGetValue(m.Groups[1].Value.ToLowerInvariant(), out var v) ? v : m.Value);

        public static EmailPlan Plan(SourceTable data, SourceTable recipients, EmailSpec spec, DateTime today)
        {
            if (data == null || data.RowCount == 0) throw new UserFacingException("The sheet has no data rows.");
            int Col(SourceTable t, string name, string what, bool required = true)
            {
                if (string.IsNullOrWhiteSpace(name)) { if (required) throw new UserFacingException($"Choose the {what} column."); return -1; }
                int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
                if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {t.Name}.");
                return c;
            }
            int split = Col(data, spec.SplitColumn, "split-by");
            int amount = Col(data, spec.AmountColumn, "amount", false);
            int emailCol = recipients == null ? Col(data, spec.EmailColumn, "email") : -1;
            Dictionary<string, (string To, string Cc, string Name)> book = null;
            if (recipients != null)
            {
                int k = Col(recipients, spec.RecipientKeyColumn, "recipient key"), e = Col(recipients, spec.RecipientEmailColumn, "recipient email");
                int cc = Col(recipients, spec.RecipientCcColumn, "CC", false), nm = Col(recipients, spec.RecipientNameColumn, "name", false);
                book = new Dictionary<string, (string, string, string)>(StringComparer.Ordinal);
                for (int r = 0; r < recipients.RowCount; r++)
                {
                    var key = ColumnSplitter.KeyOf(recipients.Rows[r, k], false).Key;
                    if (key.Length == 0) continue;
                    string to = TextExtractor.CellText(recipients.Rows[r, e]), c2 = cc >= 0 ? TextExtractor.CellText(recipients.Rows[r, cc]) : null, n = nm >= 0 ? TextExtractor.CellText(recipients.Rows[r, nm])?.Trim() : null;
                    if (book.TryGetValue(key, out var have)) book[key] = (Join(have.To, to), Join(have.Cc, c2), have.Name ?? n);   // several rows: everyone gets it
                    else book[key] = (to, c2, n);
                }
            }
            var plan = new EmailPlan { Spec = spec, Source = data };
            var byKey = new Dictionary<string, EmailItem>(StringComparer.Ordinal);
            bool date = Reconciler.IsDateColumn(data, data.Headers[split]);
            for (int r = 0; r < data.RowCount; r++)
            {
                var (key, value) = ColumnSplitter.KeyOf(data.Rows[r, split], date);
                if (key.Length == 0) continue;
                if (spec.Values != null && !spec.Values.Contains(key)) continue;
                if (!byKey.TryGetValue(key, out var item)) { item = new EmailItem { Key = key, Value = value }; byKey[key] = item; plan.Items.Add(item); }
                item.Rows.Add(r);
                if (emailCol >= 0) item.To = Join(item.To, TextExtractor.CellText(data.Rows[r, emailCol]));
                if (amount >= 0) item.Total = (item.Total ?? 0) + (Reconciler.NumberValue(data.Rows[r, amount]) ?? 0);
            }
            if (plan.Items.Count == 0) throw new UserFacingException($"{data.Headers[split]} has no values to send.");
            string month = today.AddMonths(-1).ToString("MMMM yyyy", CultureInfo.InvariantCulture);
            foreach (var item in plan.Items)
            {
                if (book != null && book.TryGetValue(item.Key, out var who)) { item.To = who.To; item.Cc = who.Cc; item.Name = who.Name; }
                var to = SplitAddresses(item.To).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                var cc = SplitAddresses(item.Cc).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                item.To = string.Join("; ", to);
                item.Cc = cc.Count == 0 ? null : string.Join("; ", cc);
                var bad = to.Concat(cc).Where(a => !IsAddress(a)).ToList();
                if (to.Count == 0) item.Problem = book != null ? $"no row for {item.Value} in the recipients sheet" : "no email address in the rows";
                else if (bad.Count > 0) item.Problem = "not an email address: " + string.Join(", ", bad);
                var tokens = new Dictionary<string, string>
                {
                    ["value"] = item.Value, ["name"] = string.IsNullOrWhiteSpace(item.Name) ? item.Value : item.Name,
                    ["rows"] = item.Rows.Count.ToString("N0", CultureInfo.CurrentCulture),
                    ["total"] = item.Total.HasValue ? item.Total.Value.ToString("N2", CultureInfo.CurrentCulture) : "-",
                    ["month"] = month, ["date"] = today.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture),
                    ["sheet"] = data.Name, ["column"] = data.Headers[split]
                };
                item.Subject = Render(spec.Subject, tokens).Replace("\r", " ").Replace("\n", " ").Trim();
                item.Body = Render(spec.Body, tokens);
            }
            int problems = plan.Items.Count(i => i.Problem != null);
            if (problems > 0) plan.Warnings.Add($"{problems:N0} of {plan.Items.Count:N0} email(s) have no valid recipient and will be skipped.");
            if (amount < 0 && (spec.Subject + spec.Body).IndexOf("{total}", StringComparison.OrdinalIgnoreCase) >= 0) plan.Warnings.Add("{Total} is used but no amount column is chosen; it shows as -.");
            return plan;
        }

        private static string Join(string a, string b) => string.IsNullOrWhiteSpace(a) ? b : string.IsNullOrWhiteSpace(b) ? a : a + "; " + b;

        /// <summary>The body as HTML (text with line breaks), optionally followed by the group's rows as a table (first 50).</summary>
        public static string Html(EmailItem item, SourceTable data, bool table)
        {
            var sb = new StringBuilder("<div style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt\">");
            sb.Append(WebUtility.HtmlEncode(item.Body ?? string.Empty).Replace("\r\n", "\n").Replace("\n", "<br>"));
            if (table)
            {
                sb.Append("<br><br><table style=\"border-collapse:collapse;font-size:10pt\"><tr>");
                foreach (var h in data.Headers) sb.Append("<th style=\"border:1px solid #bfbfbf;background:#107c41;color:#fff;padding:3px 6px\">").Append(WebUtility.HtmlEncode(h ?? string.Empty)).Append("</th>");
                sb.Append("</tr>");
                foreach (int r in item.Rows.Take(50))
                {
                    sb.Append("<tr>");
                    for (int c = 0; c < data.Headers.Length; c++)
                    {
                        var v = data.Rows[r, c];
                        string text = v is double d && Reconciler.IsDateColumn(data, data.Headers[c]) ? DateTime.FromOADate(d).ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture)
                                    : v is double n ? n.ToString("#,##0.##", CultureInfo.CurrentCulture) : TextExtractor.CellText(v) ?? string.Empty;
                        sb.Append("<td style=\"border:1px solid #bfbfbf;padding:3px 6px").Append(v is double && !Reconciler.IsDateColumn(data, data.Headers[c]) ? ";text-align:right" : string.Empty).Append("\">")
                          .Append(WebUtility.HtmlEncode(text)).Append("</td>");
                    }
                    sb.Append("</tr>");
                }
                sb.Append("</table>");
                if (item.Rows.Count > 50) sb.Append($"<p>The first 50 of {item.Rows.Count:N0} records are shown.</p>");
            }
            return sb.Append("</div>").ToString();
        }
    }

    /// <summary>
    /// Delivers planned emails without any mail server of its own: as .eml files (open in Outlook or any mail program,
    /// marked unsent so they open as drafts), or through the Outlook installed on this PC (drafts, opened, or sent).
    /// </summary>
    public static class Mailer
    {
        /// <summary>Writes one .eml file (a draft) and returns its path.</summary>
        public static string WriteEml(EmailItem item, string html, string attachment, string folder, string from)
        {
            Directory.CreateDirectory(folder);
            string pickup = Path.Combine(Path.GetTempPath(), "ExcelAI-eml-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(pickup);
            try
            {
                using (var msg = new MailMessage())
                {
                    msg.From = new MailAddress(string.IsNullOrWhiteSpace(from) ? "reports@localhost" : from.Trim());
                    foreach (var a in EmailPlanner.SplitAddresses(item.To)) msg.To.Add(a);
                    foreach (var a in EmailPlanner.SplitAddresses(item.Cc)) msg.CC.Add(a);
                    msg.Subject = item.Subject;
                    msg.Body = html;
                    msg.IsBodyHtml = true;
                    msg.BodyEncoding = Encoding.UTF8;
                    msg.SubjectEncoding = Encoding.UTF8;
                    msg.Headers.Add("X-Unsent", "1");
                    if (attachment != null) msg.Attachments.Add(new Attachment(attachment));
                    using (var client = new SmtpClient("localhost") { DeliveryMethod = SmtpDeliveryMethod.SpecifiedPickupDirectory, PickupDirectoryLocation = pickup })
                        client.Send(msg);
                }
                var written = Directory.GetFiles(pickup, "*.eml").Single();
                var target = Path.Combine(folder, ColumnSplitter.FileName(item.Value) + ".eml");
                if (File.Exists(target)) File.Delete(target);
                File.Move(written, target);
                return target;
            }
            finally { try { Directory.Delete(pickup, true); } catch (IOException) { } }
        }

        public static bool OutlookInstalled() => Type.GetTypeFromProgID("Outlook.Application") != null;

        private static object Get(object o, string name) => o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null);
        private static void Put(object o, string name, object value) => o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, new[] { value });
        private static object Call(object o, string name, params object[] args) => o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args);

        /// <summary>Creates the email in Outlook and saves it as a draft, opens it, or sends it.</summary>
        public static void Outlook(EmailItem item, string html, string attachment, EmailOutput output)
        {
            var type = Type.GetTypeFromProgID("Outlook.Application") ?? throw new UserFacingException("Outlook is not installed on this PC. Choose \"Save .eml files\" instead.");
            object app = null, mail = null, attachments = null;
            try
            {
                app = Activator.CreateInstance(type);
                mail = Call(app, "CreateItem", 0);   // olMailItem
                Put(mail, "To", item.To);
                if (!string.IsNullOrWhiteSpace(item.Cc)) Put(mail, "CC", item.Cc);
                Put(mail, "Subject", item.Subject);
                Put(mail, "HTMLBody", html);
                if (attachment != null)
                {
                    attachments = Get(mail, "Attachments");
                    Call(attachments, "Add", attachment);
                }
                switch (output)
                {
                    case EmailOutput.OutlookSend: Call(mail, "Send"); break;
                    case EmailOutput.OutlookOpen: Call(mail, "Display", false); break;
                    default: Call(mail, "Save"); break;
                }
            }
            catch (TargetInvocationException ex) when (ex.InnerException is COMException com)
            {
                throw new UserFacingException("Outlook could not create the email: " + com.Message);
            }
            finally
            {
                foreach (var o in new[] { attachments, mail, app }) if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o);
            }
        }
    }
}
