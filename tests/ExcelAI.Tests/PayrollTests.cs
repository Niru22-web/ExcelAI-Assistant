using System;
using System.Linq;
using ExcelAI.Cleaning;
using ExcelAI.Core.Models;
using Xunit;

namespace ExcelAI.Tests
{
    public class PayrollTests
    {
        private static SourceTable Salaries()
        {
            var headers = new[] { "Emp Code", "Employee Name", "Basic", "HRA", "Special Allowance", "LOP Days", "Advance", "Gross Salary" };
            var rows = new[]
            {
                new object[] { "E01", "Asha", 20000.0, 8000.0, 7000.0, null, null, 35000.0 },
                new object[] { "E02", "Bala", 9000.0, 3600.0, 2400.0, 3.0, 1000.0, 15000.0 },
                new object[] { "E03", "Chitra", 7000.0, 1000.0, null, 0.0, null, 8000.0 },
                new object[] { null, "Total", 36000.0, 12600.0, 9400.0, null, null, 58000.0 },
            };
            var t = new SourceTable { Name = "Salary", Headers = headers, FirstDataRow = 2, Rows = new object[rows.Length, headers.Length] };
            for (int r = 0; r < rows.Length; r++) for (int c = 0; c < headers.Length; c++) t.Rows[r, c] = rows[r][c];
            return t;
        }

        private static PayrollSpec Spec(int month = 4)
        {
            var spec = PayrollCalculator.Suggest(Salaries());
            spec.Month = new DateTime(2026, month, 1);
            spec.PtSlabs = PayrollCalculator.PtPresets.First(p => p.State == "Maharashtra").Slabs;
            return spec;
        }

        [Fact]
        public void SuggestsColumns()
        {
            var s = PayrollCalculator.Suggest(Salaries());
            Assert.Equal("Employee Name", s.EmployeeColumn);
            Assert.Equal("Emp Code", s.IdColumn);
            Assert.Equal(new[] { "Basic", "HRA", "Special Allowance" }, s.EarningColumns);   // not Gross Salary
            Assert.Equal("Basic", s.BasicColumn);
            Assert.Equal("LOP Days", s.LopDaysColumn);
            Assert.Equal(new[] { "Advance" }, s.DeductionColumns);
            Assert.True(s.Pf);
        }

        [Fact]
        public void CalculatesStatutoryDeductions()
        {
            var r = PayrollCalculator.Calculate(Salaries(), Spec());
            Assert.Equal(3, r.Lines.Count);                                    // the Total row is skipped
            var asha = r.Lines[0];
            Assert.Equal(35000, asha.Gross);
            Assert.Equal(15000, asha.PfWages);                                 // capped at the wage ceiling
            Assert.Equal(1800, asha.PfEmployee);
            Assert.Equal(1250, asha.EmployerEps);
            Assert.Equal(550, asha.EmployerEpf);
            Assert.Equal(0, asha.EsicEmployee);                                // gross above 21,000
            Assert.Equal(200, asha.ProfessionalTax);
            Assert.Equal(33000, asha.NetPay);
            Assert.Equal(36800, asha.CostToCompany);

            var bala = r.Lines[1];                                             // 3 days loss of pay in a 30-day month
            Assert.Equal(27, bala.PaidDays);
            Assert.Equal(new double[] { 8100, 3240, 2160 }, bala.Earnings);
            Assert.Equal(13500, bala.Gross);
            Assert.Equal(972, bala.PfEmployee);
            Assert.Equal(675, bala.EmployerEps);
            Assert.Equal(297, bala.EmployerEpf);
            Assert.Equal(102, bala.EsicEmployee);                              // 0.75% rounded up
            Assert.Equal(439, bala.EmployerEsic);
            Assert.Equal(200, bala.ProfessionalTax);
            Assert.Equal(1000, bala.OtherDeductions[0]);
            Assert.Equal(11226, bala.NetPay);

            var chitra = r.Lines[2];
            Assert.Equal(175, chitra.ProfessionalTax);                         // 7,501 - 10,000 slab
            Assert.Equal(60, chitra.EsicEmployee);
        }

        [Fact]
        public void FebruaryProfessionalTaxAndNoCap()
        {
            var spec = Spec(2);
            spec.PfCap = false;
            var r = PayrollCalculator.Calculate(Salaries(), spec);
            Assert.Equal(300, r.Lines[0].ProfessionalTax);                     // Maharashtra: 300 in February
            Assert.Equal(2400, r.Lines[0].PfEmployee);                         // 12% of 20,000 without the ceiling
            Assert.Equal(1250, r.Lines[0].EmployerEps);                        // pension still on 15,000
            Assert.Equal(1150, r.Lines[0].EmployerEpf);
            Assert.Equal(28, r.Lines[0].DaysInMonth);
        }

        [Fact]
        public void TdsNewRegimeEstimate()
        {
            Assert.Equal(0, PayrollCalculator.AnnualTaxNewRegime(1275000));     // taxable 12 lakh: rebate
            Assert.Equal(26000, PayrollCalculator.AnnualTaxNewRegime(1300000)); // marginal relief: 25,000 + cess
            Assert.Equal(319800, PayrollCalculator.AnnualTaxNewRegime(2500000));
            var spec = Spec();
            spec.Tds = TdsMode.EstimateNewRegime;
            var r = PayrollCalculator.Calculate(Salaries(), spec);
            Assert.Equal(0, r.Lines[0].Tds);                                   // 4.2 lakh a year
            Assert.Contains(r.Warnings, w => w.Contains("estimate"));
        }

        [Fact]
        public void SlabsAreValidated()
        {
            Assert.True(PayrollCalculator.TryParseSlabs("0-7500:0, 7501-10000:175, 10001+:200; Feb:300", out var s, out var feb, out _));
            Assert.Equal(3, s.Count);
            Assert.Equal(300, feb);
            Assert.False(PayrollCalculator.TryParseSlabs("cheap:0", out _, out _, out var error));
            Assert.Contains("cheap", error);
            var spec = Spec();
            spec.EarningColumns.Clear();
            Assert.Throws<UserFacingException>(() => PayrollCalculator.Calculate(Salaries(), spec));
        }
    }
}
