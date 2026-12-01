using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAI.Core.Models;

namespace ExcelAI.Cleaning
{
    /// <summary>
    /// Monthly payroll from a salary sheet: earnings prorated for paid days, gross, PF (employee and employer, wage
    /// ceiling), ESIC (below the gross limit), professional tax by state slabs, TDS (from a column, or an estimate under
    /// the new tax regime), other deductions, net pay and cost to company. All rates are settings; the results are
    /// a calculation aid and should be checked against the current rules.
    /// </summary>
    public static class PayrollCalculator
    {
        /// <summary>Professional tax presets (monthly gross slabs). Rules change: the slabs stay editable.</summary>
        public static readonly IReadOnlyList<(string State, string Slabs)> PtPresets = new[]
        {
            ("None", string.Empty),
            ("Maharashtra", "0-7500:0, 7501-10000:175, 10001+:200; Feb:300"),
            ("Karnataka", "0-24999:0, 25000+:200"),
            ("West Bengal", "0-10000:0, 10001-15000:110, 15001-25000:130, 25001-40000:150, 40001+:200"),
            ("Telangana", "0-15000:0, 15001-20000:150, 20001+:200"),
            ("Andhra Pradesh", "0-15000:0, 15001-20000:150, 20001+:200"),
            ("Gujarat", "0-11999:0, 12000+:200"),
            ("Custom", "0-10000:0, 10001+:200")
        };


        /// <summary>Parses "0-7500:0, 7501-10000:175, 10001+:200; Feb:300".</summary>
        public static bool TryParseSlabs(string text, out List<(double From, double To, double Amount)> slabs, out double? february, out string error)
        {
            slabs = new List<(double, double, double)>();
            february = null;
            error = null;
            if (string.IsNullOrWhiteSpace(text)) return true;
            foreach (var raw in text.Split(new[] { ',', ';', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(p => p.Trim()).Where(p => p.Length > 0))
            {
                var feb = Regex.Match(raw, @"^feb\w*\s*:\s*([\d.]+)$", RegexOptions.IgnoreCase);
                if (feb.Success) { february = double.Parse(feb.Groups[1].Value, CultureInfo.InvariantCulture); continue; }
                var m = Regex.Match(raw.Replace(" ", string.Empty), @"^([\d.]+)(?:-([\d.]+)|\+):([\d.]+)$");
                if (!m.Success) { error = $"\"{raw}\" is not a slab. Write slabs like 0-7500:0, 7501-10000:175, 10001+:200."; return false; }
                double from = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                double to = m.Groups[2].Success ? double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) : double.MaxValue;
                slabs.Add((from, to, double.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture)));
            }
            slabs = slabs.OrderBy(s => s.From).ToList();
            return true;
        }

        public static double ProfessionalTax(double gross, List<(double From, double To, double Amount)> slabs, double? february, int month)
        {
            if (slabs.Count == 0 || gross <= 0) return 0;
            // Gross with paise falls into the slab whose range holds its rupee value.
            double g = Math.Floor(gross);
            int i = slabs.FindIndex(s => g >= s.From && g <= s.To);
            if (i < 0) i = slabs.FindLastIndex(s => g >= s.From);
            if (i < 0) return 0;
            var hit = slabs[i];
            double amount = hit.Amount;
            if (month == 2 && february.HasValue && amount > 0 && hit.To == double.MaxValue) amount = february.Value;
            return amount;
        }

        /// <summary>
        /// Yearly income tax under the new regime (FY 2025-26 slabs): standard deduction 75,000; 0-4L nil, 4-8L 5%,
        /// 8-12L 10%, 12-16L 15%, 16-20L 20%, 20-24L 25%, above 30%; rebate makes tax nil up to 12L taxable income
        /// (with marginal relief just above); 4% cess. No surcharge (income above 50L is flagged).
        /// </summary>
        public static double AnnualTaxNewRegime(double annualSalary)
        {
            double taxable = Math.Max(0, annualSalary - 75000);
            double[] bounds = { 400000, 800000, 1200000, 1600000, 2000000, 2400000 };
            double[] rates = { 0, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30 };
            double tax = 0, lower = 0;
            for (int i = 0; i < rates.Length; i++)
            {
                double upper = i < bounds.Length ? bounds[i] : double.MaxValue;
                if (taxable > lower) tax += (Math.Min(taxable, upper) - lower) * rates[i];
                lower = upper;
            }
            if (taxable <= 1200000) tax = 0;
            else tax = Math.Min(tax, taxable - 1200000);   // marginal relief: tax never more than the income above 12L
            return Math.Round(tax * 1.04, 0, MidpointRounding.AwayFromZero);
        }

        private static int Col(SourceTable t, string name, bool required, string what)
        {
            if (string.IsNullOrWhiteSpace(name)) { if (required) throw new UserFacingException($"Choose the {what} column."); return -1; }
            int c = Array.FindIndex(t.Headers, h => string.Equals(h?.Trim(), name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (c < 0) throw new UserFacingException($"The column \"{name}\" was not found in {t.Name}.");
            return c;
        }

        private static double R(double v) => Math.Round(v, 0, MidpointRounding.AwayFromZero);

        public static PayrollResult Calculate(SourceTable t, PayrollSpec spec)
        {
            if (t == null || t.RowCount == 0) throw new UserFacingException("The salary sheet has no rows.");
            if (spec.EarningColumns == null || spec.EarningColumns.Count == 0) throw new UserFacingException("Tick the earning columns (Basic, HRA, allowances...).");
            if (!TryParseSlabs(spec.PtSlabs, out var slabs, out var feb, out var slabError)) throw new UserFacingException(slabError);
            int emp = Col(t, spec.EmployeeColumn, true, "employee name");
            int id = Col(t, spec.IdColumn, false, "employee ID");
            var earn = spec.EarningColumns.Select(c => Col(t, c, true, c)).ToArray();
            int basic = Col(t, spec.BasicColumn, spec.Pf, "Basic");
            int da = Col(t, spec.DaColumn, false, "DA");
            int paid = Col(t, spec.PaidDaysColumn, false, "paid days");
            int lop = Col(t, spec.LopDaysColumn, false, "loss-of-pay days");
            var ded = (spec.DeductionColumns ?? new List<string>()).Select(c => Col(t, c, true, c)).ToArray();
            int tdsCol = spec.Tds == TdsMode.FromColumn ? Col(t, spec.TdsColumn, true, "TDS") : -1;
            if (basic >= 0 && !earn.Contains(basic)) throw new UserFacingException($"{t.Headers[basic]} (Basic) must be one of the earning columns.");
            double daysInMonth = DateTime.DaysInMonth(spec.Month.Year, spec.Month.Month);
            double Num(int r, int c) => c < 0 ? 0 : Reconciler.NumberValue(t.Rows[r, c]) ?? 0;

            var result = new PayrollResult { Spec = spec };
            int noBasic = 0, overflowDays = 0, highIncome = 0;
            for (int r = 0; r < t.RowCount; r++)
            {
                var name = TextExtractor.CellText(t.Rows[r, emp])?.Trim();
                if (string.IsNullOrEmpty(name) || Regex.IsMatch(name, @"^(total|grand total)$", RegexOptions.IgnoreCase)) continue;
                var line = new PayrollLine { Index = r, Employee = name, Id = id >= 0 ? t.Rows[r, id] : null, DaysInMonth = daysInMonth };
                // Paid days: the column, or days in month - LOP; full month otherwise.
                double paidDays = paid >= 0 && Reconciler.NumberValue(t.Rows[r, paid]) is double p ? p : lop >= 0 ? daysInMonth - Num(r, lop) : daysInMonth;
                if (paidDays > daysInMonth) { overflowDays++; line.Notes.Add($"{paidDays:0.#} paid days in a {daysInMonth:0}-day month: counted as {daysInMonth:0}"); paidDays = daysInMonth; }
                if (paidDays < 0) paidDays = 0;
                line.PaidDays = paidDays;
                double factor = paidDays / daysInMonth;
                line.Earnings = earn.Select(c => R(Num(r, c) * factor)).ToArray();
                line.Gross = line.Earnings.Sum();

                if (spec.Pf)
                {
                    double wages = R((Num(r, basic) + Num(r, da)) * factor);
                    if (Num(r, basic) == 0) noBasic++;
                    double pfWages = spec.PfCap ? Math.Min(wages, spec.PfCeiling) : wages;
                    line.PfWages = pfWages;
                    line.PfEmployee = R(pfWages * spec.PfRate / 100);
                    // Employer: pension (EPS) on wages up to the ceiling, the rest of 12% to EPF.
                    line.EmployerEps = R(Math.Min(pfWages, spec.PfCeiling) * spec.EpsRate / 100);
                    line.EmployerEpf = R(pfWages * spec.PfRate / 100) - line.EmployerEps;
                }
                if (spec.Esic && line.Gross > 0 && line.Gross <= spec.EsicCeiling)
                {
                    line.EsicEmployee = Math.Ceiling(Math.Round(line.Gross * spec.EsicEmployeeRate / 100, 4));
                    line.EmployerEsic = Math.Ceiling(Math.Round(line.Gross * spec.EsicEmployerRate / 100, 4));
                }
                line.ProfessionalTax = ProfessionalTax(line.Gross, slabs, feb, spec.Month.Month);
                if (spec.Tds == TdsMode.FromColumn) line.Tds = R(Num(r, tdsCol));
                else if (spec.Tds == TdsMode.EstimateNewRegime)
                {
                    double annual = earn.Sum(c => Num(r, c)) * 12;
                    if (annual > 5000000) { highIncome++; line.Notes.Add("income above 50 lakh: surcharge not included"); }
                    line.Tds = R(AnnualTaxNewRegime(annual) / 12);
                }
                line.OtherDeductions = ded.Select(c => R(Num(r, c))).ToArray();
                line.TotalDeductions = line.PfEmployee + line.EsicEmployee + line.ProfessionalTax + line.Tds + line.OtherDeductions.Sum();
                if (line.NetPay < 0) line.Notes.Add("deductions are more than the gross");
                result.Lines.Add(line);
            }
            if (result.Lines.Count == 0) throw new UserFacingException("No employees found (the employee column is empty).");
            if (spec.Pf && noBasic > 0) result.Warnings.Add($"{noBasic:N0} employee(s) have no Basic: no PF for them.");
            if (overflowDays > 0) result.Warnings.Add($"{overflowDays:N0} employee(s) have more paid days than days in the month; counted as a full month.");
            if (highIncome > 0) result.Warnings.Add($"{highIncome:N0} employee(s) earn above 50 lakh a year: the TDS estimate does not include surcharge.");
            if (spec.Tds == TdsMode.EstimateNewRegime) result.Warnings.Add("TDS is an estimate under the new tax regime on this month's salary x 12 (no other income, deductions or past months). Check it before paying.");
            int negative = result.Lines.Count(l => l.NetPay < 0);
            if (negative > 0) result.Warnings.Add($"{negative:N0} employee(s) have deductions above their gross pay.");
            return result;
        }

        // ---- Suggestions ------------------------------------------------------------------------------------

        private static readonly Regex Earning = new Regex(@"basic|\bhra\b|house\s*rent|\bda\b|dearness|allowance|conveyance|special|medical|bonus|incentive|overtime|\bot\b|arrear|commission|\blta\b|uniform|washing|education|city\s*comp|\bcca\b|gross\s*(fixed)?\s*salary|fixed", RegexOptions.IgnoreCase);
        private static readonly Regex Deduction = new Regex(@"advance|loan|recovery|canteen|deduction|fine|penalty|insurance|lwf|welfare|mess|other\s*ded", RegexOptions.IgnoreCase);

        public static PayrollSpec Suggest(SourceTable t)
        {
            bool Numeric(string h)
            {
                int c = Array.IndexOf(t.Headers, h), seen = 0, n = 0;
                for (int r = 0; r < t.RowCount && seen < 200; r++) { var v = t.Rows[r, c]; if (v == null || v is string s && s.Trim().Length == 0) continue; seen++; if (Reconciler.NumberValue(v).HasValue) n++; }
                return seen > 0 && n * 10 >= seen * 8;
            }
            string Pick(Func<string, bool> ok, params string[] patterns)
            {
                foreach (var p in patterns)
                {
                    var rx = new Regex(p, RegexOptions.IgnoreCase);
                    var h = t.Headers.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x) && rx.IsMatch(x) && ok(x));
                    if (h != null) return h;
                }
                return null;
            }
            var spec = new PayrollSpec
            {
                EmployeeColumn = Pick(h => !Numeric(h), @"employee\s*name|emp\.?\s*name|staff\s*name", @"\bname\b", @"employee|staff"),
                IdColumn = Pick(h => true, @"emp\.?\s*(id|code|no)|employee\s*(id|code|no)|staff\s*(id|code)|\bid\b|\bcode\b"),
                BasicColumn = Pick(Numeric, @"basic"),
                DaColumn = Pick(Numeric, @"\bda\b|dearness"),
                PaidDaysColumn = Pick(Numeric, @"paid\s*days|days\s*paid|present\s*days|days\s*worked|working\s*days\s*present|payable\s*days"),
                LopDaysColumn = Pick(Numeric, @"\blop\b|loss\s*of\s*pay|absent|leave\s*without"),
                TdsColumn = Pick(Numeric, @"\btds\b|income\s*tax|\bit\b")
            };
            if (spec.EmployeeColumn == spec.IdColumn) spec.IdColumn = null;
            var skip = new HashSet<string>(new[] { spec.IdColumn, spec.PaidDaysColumn, spec.LopDaysColumn, spec.TdsColumn }.Where(x => x != null), StringComparer.OrdinalIgnoreCase);
            spec.EarningColumns = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h) && !skip.Contains(h) && Earning.IsMatch(h) && !Deduction.IsMatch(h) && Numeric(h)
                                                       && !Regex.IsMatch(h, @"gross|total|net|ctc", RegexOptions.IgnoreCase)).ToList();
            if (spec.EarningColumns.Count == 0)
            {
                var gross = Pick(Numeric, @"gross|monthly\s*salary|salary|ctc");
                if (gross != null) spec.EarningColumns.Add(gross);
            }
            spec.DeductionColumns = t.Headers.Where(h => !string.IsNullOrWhiteSpace(h) && !skip.Contains(h) && Deduction.IsMatch(h) && Numeric(h)).ToList();
            if (spec.TdsColumn != null) spec.Tds = TdsMode.FromColumn;
            spec.Pf = spec.BasicColumn != null;
            return spec;
        }
    }
}
