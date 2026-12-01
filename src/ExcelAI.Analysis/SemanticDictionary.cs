using System;
using System.Collections.Generic;
using System.Linq;
using ExcelAI.Core.Models;
using ExcelAI.Core.Utilities;

namespace ExcelAI.Analysis
{
    /// <summary>
    /// Header vocabulary for common business datasets (billing, MIS, HR, finance, operations).
    /// Matching is word based on the normalized header; the right-most match wins because the
    /// head noun of an English header is usually last ("Center Name" = location, "Bill Status" = status),
    /// except identifier suffixes ("Master ID", "Invoice No") which always win.
    /// </summary>
    public static class SemanticDictionary
    {
        private static readonly (SemanticTag Tag, string[] Words)[] Vocabulary =
        {
            (SemanticTag.Identifier, new[] { "id", "code", "no", "num", "number", "ref", "reference", "uid", "key", "invoice", "receipt", "voucher", "serial", "sr", "sl", "uhid", "mrn", "pan", "gstin" }),
            (SemanticTag.Location, new[] { "center", "centre", "branch", "location", "region", "zone", "city", "state", "area", "site", "store", "outlet", "office", "country", "territory", "hub", "district", "lab", "clinic", "hospital" }),
            (SemanticTag.Department, new[] { "department", "dept", "division", "team", "unit", "function", "designation", "role", "grade" }),
            (SemanticTag.Employee, new[] { "employee", "emp", "staff", "agent", "executive", "user", "operator", "cashier", "salesperson", "rep", "manager", "doctor", "technician", "consultant", "officer", "handler", "owner", "createdby", "approver" }),
            (SemanticTag.Customer, new[] { "customer", "client", "patient", "member", "party", "vendor", "supplier", "payer", "beneficiary", "account holder" }),
            (SemanticTag.Product, new[] { "product", "item", "service", "sku", "test", "package", "plan", "model", "brand", "scheme", "procedure" }),
            (SemanticTag.Category, new[] { "category", "type", "group", "class", "segment", "family", "head", "ledger", "channel", "source", "nature", "classification", "sub category", "subcategory" }),
            (SemanticTag.Status, new[] { "status", "stage", "result", "approval", "outcome", "flag", "void", "refund", "cancelled", "settled" }),
            (SemanticTag.Mode, new[] { "mode", "method", "medium", "gateway", "instrument", "tender" }),
            (SemanticTag.Period, new[] { "month", "year", "quarter", "week", "period", "fy", "yr", "qtr" }),
            (SemanticTag.Date, new[] { "date", "dt", "time", "timestamp", "datetime", "created", "updated", "dob", "doj" }),
            (SemanticTag.Revenue, new[] { "revenue", "sales", "income", "turnover", "collection", "collections", "billing", "billed", "earning", "earnings" }),
            (SemanticTag.Amount, new[] { "amount", "amt", "value", "total", "net", "gross", "balance", "paid", "due", "pending", "outstanding", "payment", "charges", "charge", "fee", "fees", "bill", "receivable", "payable", "debit", "credit", "inr", "usd" }),
            (SemanticTag.Expense, new[] { "expense", "expenses", "cost", "spend", "spent", "expenditure", "purchase", "purchases", "overhead" }),
            (SemanticTag.Salary, new[] { "salary", "wage", "wages", "ctc", "pay", "payroll", "compensation", "stipend", "incentive", "bonus" }),
            (SemanticTag.Quantity, new[] { "qty", "quantity", "units", "volume", "nos", "pieces", "pcs", "hours", "visits", "transactions", "count", "tests", "samples" }),
            (SemanticTag.Price, new[] { "price", "rate", "mrp", "tariff", "discount", "tax", "gst", "vat", "margin", "percent", "percentage", "pct" }),
            (SemanticTag.Description, new[] { "description", "desc", "remarks", "remark", "narration", "comment", "comments", "notes", "note", "details", "address", "email", "phone", "mobile", "contact", "particulars", "reason" })
        };

        private static readonly Dictionary<string, SemanticTag> WordToTag = BuildIndex();

        private static Dictionary<string, SemanticTag> BuildIndex()
        {
            var map = new Dictionary<string, SemanticTag>(StringComparer.OrdinalIgnoreCase);
            foreach (var (tag, words) in Vocabulary)
                foreach (var w in words)
                    if (!map.ContainsKey(w)) map[w] = tag;
            return map;
        }

        public static bool IsMeasureTag(SemanticTag t) =>
            t == SemanticTag.Revenue || t == SemanticTag.Amount || t == SemanticTag.Expense ||
            t == SemanticTag.Salary || t == SemanticTag.Quantity || t == SemanticTag.Price;

        public static bool IsCategoryTag(SemanticTag t) =>
            t == SemanticTag.Location || t == SemanticTag.Department || t == SemanticTag.Employee ||
            t == SemanticTag.Customer || t == SemanticTag.Product || t == SemanticTag.Category ||
            t == SemanticTag.Status || t == SemanticTag.Mode || t == SemanticTag.Period;

        /// <summary>Infers the semantic tag of a header. Returns None when nothing matches.</summary>
        public static SemanticTag TagForHeader(string header)
        {
            var norm = TextUtil.Normalize(SplitCamelCase(header ?? string.Empty));
            if (norm.Length == 0) return SemanticTag.None;
            var words = norm.Split(' ');

            // Identifier suffix wins: "Master ID", "Invoice No", "Txn Ref".
            var last = words[words.Length - 1];
            if (WordToTag.TryGetValue(last, out var lastTag) && lastTag == SemanticTag.Identifier) return SemanticTag.Identifier;
            if (norm.EndsWith("created by") || norm.EndsWith("handled by") || norm.EndsWith("done by") || norm.EndsWith("entered by"))
                return SemanticTag.Employee;

            for (int i = words.Length - 1; i >= 0; i--)
            {
                if (WordToTag.TryGetValue(words[i], out var tag))
                {
                    // "No" / "Number" in the middle ("No of Visits") is not an identifier.
                    if (tag == SemanticTag.Identifier && (words[i] == "no" || words[i] == "number" || words[i] == "num") && i < words.Length - 1) continue;
                    return tag;
                }
                // Simple plural handling: "Centers", "Amounts".
                if (words[i].Length > 3 && words[i].EndsWith("s") && WordToTag.TryGetValue(words[i].Substring(0, words[i].Length - 1), out tag))
                    return tag;
            }
            return SemanticTag.None;
        }

        private static string SplitCamelCase(string s)
        {
            if (s.Length < 2) return s;
            var chars = new List<char>(s.Length + 8) { s[0] };
            for (int i = 1; i < s.Length; i++)
            {
                if (char.IsUpper(s[i]) && char.IsLower(s[i - 1])) chars.Add(' ');
                chars.Add(s[i]);
            }
            return new string(chars.ToArray());
        }

        /// <summary>Friendly business noun for titles, e.g. Location -> "Center" when the header says center.</summary>
        public static string Noun(ColumnProfile c) => c.Name.Trim();

        /// <summary>Ranks measures: revenue first, then amounts, then other monetary, then quantities.</summary>
        public static int MeasurePriority(SemanticTag tag) => tag switch
        {
            SemanticTag.Revenue => 6,
            SemanticTag.Amount => 5,
            SemanticTag.Salary => 4,
            SemanticTag.Expense => 4,
            SemanticTag.Quantity => 3,
            SemanticTag.Price => 1,
            _ => 2
        };

        /// <summary>Ranks categories by how useful they usually are as PivotTable rows.</summary>
        public static int CategoryPriority(SemanticTag tag) => tag switch
        {
            SemanticTag.Location => 6,
            SemanticTag.Department => 5,
            SemanticTag.Employee => 5,
            SemanticTag.Category => 5,
            SemanticTag.Product => 4,
            SemanticTag.Status => 4,
            SemanticTag.Customer => 3,
            SemanticTag.Mode => 3,
            SemanticTag.Period => 3,
            _ => 2
        };

        public static IEnumerable<string> AllKeywords() => Vocabulary.SelectMany(v => v.Words);
    }
}
