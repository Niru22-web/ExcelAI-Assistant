using System;
using System.Linq;
using ExcelAI.Core.Models;

namespace ExcelAI.Tests
{
    /// <summary>Builds synthetic in-memory datasets shaped like Excel Value2 output. Test-only.</summary>
    internal static class TestData
    {
        public static readonly string[] Centers = { "Pune", "Mumbai", "Delhi", "Chennai", "Kolkata", "Nagpur" };
        public static readonly string[] Statuses = { "Paid", "Pending", "Void", "Refund" };
        public static readonly string[] Departments = { "Pathology", "Radiology", "Cardiology" };

        public static DatasetSnapshot Build(string[] headers, object[][] rows, string[] formats = null, string table = null)
        {
            int cols = headers.Length;
            var columns = Enumerable.Range(0, cols).Select(c => rows.Select(r => r[c]).ToArray()).ToArray();
            var region = new DataRegion
            {
                WorkbookName = "Test.xlsx", WorkbookFullName = @"C:\Test.xlsx", SheetName = "Data",
                FirstRow = 1, FirstColumn = 1, TotalRows = rows.Length + 1, ColumnCount = cols, HasHeader = true, TableName = table
            };
            return new DatasetSnapshot(region, headers, columns, formats ?? new string[cols], rows.Length, false);
        }

        /// <summary>Transactions: Txn ID, Txn Date, Center, Department, Status, Amount, Qty.</summary>
        public static DatasetSnapshot Sales(int n, int seed = 42)
        {
            var rnd = new Random(seed);
            var start = new DateTime(2025, 1, 1);
            var rows = new object[n][];
            for (int i = 0; i < n; i++)
            {
                var date = start.AddDays(rnd.Next(0, 365));
                string status = Statuses[rnd.Next(Statuses.Length)];
                double amount = Math.Round(500 + rnd.NextDouble() * 9500, 2);
                if (status == "Refund") amount = -amount;
                rows[i] = new object[]
                {
                    "TXN" + (i + 1).ToString("000000"),
                    date.ToOADate(),
                    Centers[rnd.Next(Centers.Length)],
                    Departments[rnd.Next(Departments.Length)],
                    status,
                    amount,
                    (double)rnd.Next(1, 6)
                };
            }
            return Build(new[] { "Txn ID", "Txn Date", "Center", "Department", "Status", "Amount", "Qty" }, rows,
                new[] { "@", "dd-mm-yyyy", "General", "General", "General", "#,##0.00", "0" });
        }
    }
}
