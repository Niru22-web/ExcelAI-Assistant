using System;
using System.Collections.Generic;

namespace ExcelAI.Core.Models
{
    public enum TdsMode { None, FromColumn, EstimateNewRegime }

    /// <summary>Monthly payroll settings: salary columns, attendance and the statutory rules (all editable).</summary>
    public sealed class PayrollSpec
    {
        public DateTime Month { get; set; } = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);
        public string EmployeeColumn { get; set; }
        public string IdColumn { get; set; }
        /// <summary>Monthly (full-month) earnings: Basic, HRA, DA, allowances...</summary>
        public List<string> EarningColumns { get; set; } = new List<string>();
        public string BasicColumn { get; set; }
        public string DaColumn { get; set; }
        /// <summary>Optional attendance: paid days, or loss-of-pay days (days in month - LOP = paid days).</summary>
        public string PaidDaysColumn { get; set; }
        public string LopDaysColumn { get; set; }
        /// <summary>Other deductions per employee: advance, loan, canteen...</summary>
        public List<string> DeductionColumns { get; set; } = new List<string>();

        public bool Pf { get; set; } = true;
        public double PfRate { get; set; } = 12;
        /// <summary>PF wages limited to the wage ceiling (15,000).</summary>
        public bool PfCap { get; set; } = true;
        public double PfCeiling { get; set; } = 15000;
        public double EpsRate { get; set; } = 8.33;

        public bool Esic { get; set; } = true;
        /// <summary>ESIC applies when the month's gross is at most this.</summary>
        public double EsicCeiling { get; set; } = 21000;
        public double EsicEmployeeRate { get; set; } = 0.75;
        public double EsicEmployerRate { get; set; } = 3.25;

        /// <summary>Professional tax slabs, e.g. "0-7500:0, 7501-10000:175, 10001+:200; Feb:300" (Feb = amount of the top slab in February).</summary>
        public string PtSlabs { get; set; }

        public TdsMode Tds { get; set; } = TdsMode.None;
        public string TdsColumn { get; set; }
    }

    public sealed class PayrollLine
    {
        public int Index { get; set; }
        public string Employee { get; set; }
        public object Id { get; set; }
        public double DaysInMonth { get; set; }
        public double PaidDays { get; set; }
        public double[] Earnings { get; set; }
        public double Gross { get; set; }
        public double PfWages { get; set; }
        public double PfEmployee { get; set; }
        public double EsicEmployee { get; set; }
        public double ProfessionalTax { get; set; }
        public double Tds { get; set; }
        public double[] OtherDeductions { get; set; }
        public double TotalDeductions { get; set; }
        public double NetPay => Gross - TotalDeductions;
        public double EmployerEpf { get; set; }
        public double EmployerEps { get; set; }
        public double EmployerEsic { get; set; }
        public double CostToCompany => Gross + EmployerEpf + EmployerEps + EmployerEsic;
        public List<string> Notes { get; } = new List<string>();
    }

    public sealed class PayrollResult
    {
        public PayrollSpec Spec { get; set; }
        public List<PayrollLine> Lines { get; } = new List<PayrollLine>();
        public List<string> Warnings { get; } = new List<string>();
    }
}
