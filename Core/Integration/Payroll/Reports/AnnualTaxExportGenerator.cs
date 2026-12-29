namespace SKSB_App.Core.Integration.Payroll.Reports;

using Dapper;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll.Exports;
using System.Globalization;
using System.Text;

// =============================================================================
// MODELS
// =============================================================================

public sealed record AnnualTaxExportOptions(
    bool IncludeApproved = true,
    bool IncludeDraftOrShadowFallback = false,
    IReadOnlyDictionary<long, int>? EmployeeCategoryOverrides = null,
    IReadOnlyDictionary<long, int>? QualifyingChildrenOverrides = null);

/// <summary>LHDN Form C.P.8A (Borang EA) data for one employee.</summary>
public sealed record EaFormEmployeeModel
{
    public int SerialNo { get; init; }
    public long StaffId { get; init; }
    public string EmployeeName { get; init; } = "";
    public string PrimaryId { get; init; } = "";
    public string TaxNo { get; init; } = "";
    public string EpfNo { get; init; } = "";
    public string SocsoNo { get; init; } = "";
    public string JobTitle { get; init; } = "";
    public DateOnly? JoinDate { get; init; }
    public DateOnly? ResignDate { get; init; }
    public int MonthsPaid { get; init; }
    public int EmployeeCategory { get; init; } = 1;
    public int EmployeeStatus { get; init; } = 2;
    public int QualifyingChildrenCount { get; init; }
    public decimal QualifyingChildrenRelief { get; init; }
    public int TaxBorneByEmployer { get; init; } = 2;
    public decimal ApprovedDonations { get; init; }
    public decimal ProfessionalBodySub { get; init; }

    // Part B
    public decimal B1aGrossSalaryWagesLeavePay { get; init; }
    public decimal B1bOvertimeAndExtraWork { get; init; }
    public decimal B1bCommissionAndBonus { get; init; }
    public decimal B1bDirectorFee { get; init; }
    public decimal B1cAllowances { get; init; }
    public decimal B2BenefitsInKind { get; init; }
    public decimal B3ValueOfLivingAccommodation { get; init; }
    public decimal B4Esos { get; init; }
    public decimal B5UnapprovedPension { get; init; }
    public decimal B6CompensationLossOfEmployment { get; init; }
    public decimal TotalTaxableGross =>
        B1aGrossSalaryWagesLeavePay + B1bOvertimeAndExtraWork + B1bCommissionAndBonus + B1bDirectorFee + B1cAllowances +
        B2BenefitsInKind + B3ValueOfLivingAccommodation + B4Esos + B5UnapprovedPension + B6CompensationLossOfEmployment;

    // Part C / D / E / F
    public decimal Pensions { get; init; }
    public decimal PcbMtd { get; init; }
    public decimal Cp38 { get; init; }
    public decimal Zakat { get; init; }
    public decimal Tp1Relief { get; init; }
    public decimal EpfEmployee { get; init; }
    public decimal SocsoEmployee { get; init; }
    public decimal EisEmployee { get; init; }
    public decimal NonTaxableClaims { get; init; }

    public string HtmlFileName { get; init; } = "";
    public string HtmlContent { get; init; } = "";
}

public sealed record BorangEMonthRow(int PayMonth, int Headcount, decimal GrossPay, decimal EpfEmployee, decimal SocsoEisEmployee, decimal Pcb, decimal Cp38);

public sealed record AnnualTaxExportResult(
    string Company, int TaxYear, CompanyExportProfile CompanyProfile, IReadOnlyList<long> IncludedRunIds, bool UsedDraftOrShadowFallback,
    IReadOnlyList<EaFormEmployeeModel> Employees, string CombinedEaFileName, string CombinedEaHtmlContent,
    PayrollExportOutput Cp8dCsv, PayrollExportOutput Cp8dPipeTxt, PayrollExportOutput BorangESummaryCsv, IReadOnlyList<string> Warnings);

public sealed record AnnualTaxWriteResult(
    string OutputDirectory, string CombinedEaHtmlPath, IReadOnlyList<string> IndividualEaHtmlPaths,
    string Cp8dCsvPath, string Cp8dPipeTxtPath, string BorangESummaryCsvPath, IReadOnlyList<string> Warnings);

// =============================================================================
// GENERATOR
// =============================================================================

public static class AnnualTaxExportGenerator
{
    private const decimal ChildReliefPerChild = 2000m;

    private sealed class RunRow
    {
        public long RunId { get; set; }
        public int PayMonth { get; set; }
        public string? RunType { get; set; }
        public string? Status { get; set; }
    }

    private sealed class ItemRow
    {
        public long ItemId { get; set; }
        public long RunId { get; set; }
        public long StaffId { get; set; }
        public decimal GrossPay { get; set; }
        public decimal EpfEmp { get; set; }
        public decimal SocsoEmp { get; set; }
        public decimal EisEmp { get; set; }
        public decimal Pcb { get; set; }
        public string? StaffName { get; set; }
        public string? Nric { get; set; }
        public string? Passport { get; set; }
        public string? Nationality { get; set; }
        public string? TaxNo { get; set; }
        public string? EpfNo { get; set; }
        public string? SocsoNo { get; set; }
        public string? JobTitle { get; set; }
        public string? ContractStatus { get; set; }
        public DateTime? JoinDate { get; set; }
        public DateTime? ResignDate { get; set; }
    }

    private sealed class LineRow
    {
        public long ItemId { get; set; }
        public string? PayCode { get; set; }
        public decimal Amount { get; set; }
        public string? Category { get; set; }
        public bool IsPcbApplicable { get; set; }
    }

    private sealed class Acc
    {
        public decimal B1a, Ot, Comm, Dir, Allow, Claims, Cp38, Zakat, Epf, Socso, Eis, Pcb;
        public decimal Taxable => B1a + Ot + Comm + Dir + Allow;

        public void Merge(Acc o)
        {
            B1a += o.B1a; Ot += o.Ot; Comm += o.Comm; Dir += o.Dir; Allow += o.Allow; Claims += o.Claims;
            Cp38 += o.Cp38; Zakat += o.Zakat; Epf += o.Epf; Socso += o.Socso; Eis += o.Eis; Pcb += o.Pcb;
        }
    }

    private static int Rank(string? status)
    {
        string s = (status ?? "").Trim().ToLowerInvariant();
        return s switch
        {
            "finalized" => 0,
            "approved" or "verified" => 1,
            "pending review" or "draft" or "shadow" => 2,
            _ => 3
        };
    }

    private static bool IsVoid(string? status) => (status ?? "").Trim().ToLowerInvariant() is "void" or "voided";

    public static AnnualTaxExportResult Generate(PostgreSqlService db, string company, int taxYear, AnnualTaxExportOptions? options = null)
    {
        options ??= new AnnualTaxExportOptions();
        var warnings = new List<string>();

        // Feature detection.
        bool hasRunStatus = PayrollReportCommon.ColumnSet(db, "payroll_runs", "run_status").Contains("run_status");
        bool hasContract = PayrollReportCommon.ColumnSet(db, "staff_master", "contract_status").Contains("contract_status");
        string effExpr = PayrollReportCommon.EffStatusExpr(hasRunStatus, "r");

        // Runs.
        var runs = db.Query<RunRow>($@"
SELECT r.run_id AS RunId, r.pay_month AS PayMonth, r.run_type AS RunType, {effExpr} AS Status
FROM payroll_runs r WHERE r.company = @Company AND r.pay_year = @Year ORDER BY r.pay_month, r.run_id",
            new { Company = company, Year = taxYear }).Where(r => !IsVoid(r.Status)).ToList();

        var candidates = runs.Where(r => Rank(r.Status) == 0 || (options.IncludeApproved && Rank(r.Status) == 1)).ToList();
        bool usedFallback = false;
        if (candidates.Count == 0 && options.IncludeDraftOrShadowFallback)
        {
            candidates = runs.Where(r => Rank(r.Status) == 2).ToList();
            usedFallback = candidates.Count > 0;
            if (usedFallback)
                warnings.Add("WARNING: No Finalized/Approved payroll runs exist — this export uses DRAFT / PENDING REVIEW data (Preview Mode). Do NOT submit to LHDN.");
        }
        if (candidates.Count == 0)
        {
            int drafts = runs.Count(r => Rank(r.Status) == 2);
            throw new InvalidOperationException(drafts > 0
                ? $"No Finalized{(options.IncludeApproved ? "/Approved" : "")} payroll runs found for '{company}' in {taxYear}, but {drafts} Pending Review / Draft run(s) exist. Finalize them or enable Preview Mode."
                : $"No payroll runs found for '{company}' in {taxYear}.");
        }

        var chosen = candidates
            .GroupBy(r => (r.PayMonth, Type: (r.RunType ?? "").ToLowerInvariant()))
            .Select(g => g.OrderBy(r => Rank(r.Status)).ThenByDescending(r => r.RunId).First())
            .OrderBy(r => r.PayMonth).ThenBy(r => r.RunId).ToList();
        int skipped = candidates.Count - chosen.Count;
        if (skipped > 0) warnings.Add($"{skipped} duplicate run(s) for the same month/run type were skipped (kept highest-status, latest run).");
        var runIds = chosen.Select(r => r.RunId).ToArray();
        var monthByRun = chosen.ToDictionary(r => r.RunId, r => r.PayMonth);
        var missingMonths = Enumerable.Range(1, 12).Where(m => chosen.All(r => r.PayMonth != m)).ToList();
        if (missingMonths.Count > 0 && missingMonths.Count < 12)
            warnings.Add($"No payroll run included for month(s): {string.Join(", ", missingMonths)}.");

        // Company profile from the latest included run.
        var profileRun = PayrollExportLoader.LoadRun(db, runIds[^1]);
        var profile = profileRun.CompanyProfile;
        if (profileRun.LoadWarnings != null)
            warnings.AddRange(profileRun.LoadWarnings.Where(w => !w.Contains("bank account", StringComparison.OrdinalIgnoreCase)));
        var (address, phone) = PayrollReportCommon.LoadCompanyContact(db, profile.CompanyId);
        if (string.IsNullOrWhiteSpace(profile.EffectiveLhdnEmployerNo)) warnings.Add("Employer LHDN E-No / TIN is blank; EA/CP8D employer reference will be empty.");

        // Items + lines.
        string contractExpr = hasContract ? "m.contract_status::text" : "NULL::text";
        var items = db.Query<ItemRow>($@"
SELECT i.item_id AS ItemId, i.run_id AS RunId, i.staff_id AS StaffId, COALESCE(i.gross_pay,0) AS GrossPay,
       COALESCE(i.epf_emp,0) AS EpfEmp, COALESCE(i.socso_emp,0) AS SocsoEmp, COALESCE(i.eis_emp,0) AS EisEmp, COALESCE(i.pcb,0) AS Pcb,
       m.staff_name AS StaffName, m.nric::text AS Nric, m.passport AS Passport, m.nationality AS Nationality,
       m.tax_no AS TaxNo, m.epf_no AS EpfNo, m.socso_no AS SocsoNo, m.join_date AS JoinDate, m.resign_date AS ResignDate,
       {contractExpr} AS ContractStatus, COALESCE(NULLIF(h.job_title,''), m.job_title, '') AS JobTitle
FROM payroll_items i
LEFT JOIN staff_master m ON m.staff_id = i.staff_id
LEFT JOIN LATERAL (SELECT job_title FROM staff_employment_history h WHERE h.staff_id = i.staff_id ORDER BY h.effective_from DESC LIMIT 1) h ON TRUE
WHERE i.run_id = ANY(@RunIds)", new { RunIds = runIds }).ToList();

        var linesByItem = new Dictionary<long, List<LineRow>>();
        if (items.Count > 0)
        {
            foreach (var l in db.Query<LineRow>(@"
SELECT l.item_id AS ItemId, l.pay_code AS PayCode, COALESCE(l.amount,0) AS Amount, c.category AS Category,
       COALESCE(c.is_pcb_applicable, FALSE) AS IsPcbApplicable
FROM payroll_item_lines l LEFT JOIN payroll_pay_codes c ON c.pay_code = l.pay_code
WHERE l.item_id = ANY(@ItemIds)", new { ItemIds = items.Select(i => i.ItemId).ToArray() }))
            {
                if (!linesByItem.TryGetValue(l.ItemId, out var list)) linesByItem[l.ItemId] = list = new List<LineRow>();
                list.Add(l);
            }
        }

        // Aggregate.
        var staffAcc = new Dictionary<long, Acc>();
        var staffMonths = new Dictionary<long, HashSet<int>>();
        var monthAcc = new Dictionary<int, Acc>();
        var monthStaff = new Dictionary<int, HashSet<long>>();
        var unmappedWarned = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var it in items)
        {
            var a = new Acc { Epf = it.EpfEmp, Socso = it.SocsoEmp, Eis = it.EisEmp, Pcb = it.Pcb };
            if (linesByItem.TryGetValue(it.ItemId, out var lines) && lines.Count > 0)
            {
                foreach (var l in lines)
                {
                    string code = (l.PayCode ?? "").Trim().ToUpperInvariant();
                    decimal amt = l.Amount;
                    switch (code)
                    {
                        case "BASIC": case "PAID_LEAVE": a.B1a += amt; break;
                        case "UL": a.B1a -= Math.Abs(amt); break;
                        case "OT_1_5": case "OT_2_0": case "OT_3_0": case "SUNDAY": case "IJOB_ADD": a.Ot += amt; break;
                        case "COMM": case "BONUS": a.Comm += amt; break;
                        case "DIR_FEE": a.Dir += amt; break;
                        case "ALLOW": a.Allow += amt; break;
                        case "CLAIM": a.Claims += amt; break;
                        case "CP38": a.Cp38 += Math.Abs(amt); break;
                        case "ZAKAT": a.Zakat += Math.Abs(amt); break;
                        case "ADV": case "ADV_PAID": case "LOAN": case "DED": break; // cash recoveries do not reduce taxable remuneration
                        default:
                        {
                            var cat = Enum.TryParse<PayrollPayCategory>(l.Category, ignoreCase: true, out var c)
                                ? c : (PayrollStatutoryEngine.GetDefaultPayCodeRule(code)?.Category ?? PayrollPayCategory.Earning);
                            if (cat is PayrollPayCategory.Earning or PayrollPayCategory.Adjustment)
                            {
                                if (l.IsPcbApplicable) a.Allow += amt; else a.Claims += amt;
                                if (unmappedWarned.Add(code))
                                    warnings.Add($"Pay code '{code}' has no explicit EA mapping; treated as {(l.IsPcbApplicable ? "taxable allowance (B1c)" : "non-taxable claim")}.");
                            }
                            break;
                        }
                    }
                }
            }
            else a.B1a += it.GrossPay;

            if (!staffAcc.TryGetValue(it.StaffId, out var sa)) staffAcc[it.StaffId] = sa = new Acc();
            sa.Merge(a);
            if (!staffMonths.TryGetValue(it.StaffId, out var ms)) staffMonths[it.StaffId] = ms = new HashSet<int>();
            int month = monthByRun.GetValueOrDefault(it.RunId);
            ms.Add(month);

            if (!monthAcc.TryGetValue(month, out var ma)) monthAcc[month] = ma = new Acc();
            ma.Merge(a);
            if (!monthStaff.TryGetValue(month, out var mst)) monthStaff[month] = mst = new HashSet<long>();
            mst.Add(it.StaffId);
        }

        // Employees.
        var staffInfo = items.GroupBy(i => i.StaffId).ToDictionary(g => g.Key, g => g.First());
        var employees = new List<EaFormEmployeeModel>();
        var ordered = staffInfo.Values.OrderBy(i => i.StaffName ?? "", StringComparer.OrdinalIgnoreCase).ThenBy(i => i.StaffId).ToList();
        string slug = profileRun.CompanySlug;
        int serial = 0;
        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var s in ordered)
        {
            serial++;
            var a = staffAcc[s.StaffId];
            if (a.B1a < 0m)
            {
                warnings.Add($"{s.StaffName} (#{s.StaffId}): B1a (BASIC + PAID_LEAVE - UL) was negative (RM {a.B1a:0.00}); clamped to 0.");
                a.B1a = 0m;
            }
            string nat = (s.Nationality ?? "").Trim();
            bool foreign = !string.IsNullOrWhiteSpace(nat) && !nat.Equals("Malaysian", StringComparison.OrdinalIgnoreCase);
            string nric = PayrollExportWriter.NormalizeMalaysianNric(s.Nric, foreign);
            string primary = !foreign && !string.IsNullOrWhiteSpace(nric) ? nric : (!string.IsNullOrWhiteSpace(s.Passport) ? s.Passport! : nric);
            if (string.IsNullOrWhiteSpace(s.TaxNo)) warnings.Add($"{s.StaffName} (#{s.StaffId}): missing LHDN tax reference number (TIN).");

            int category = options.EmployeeCategoryOverrides != null && options.EmployeeCategoryOverrides.TryGetValue(s.StaffId, out var cat1) ? cat1 : 1;
            int kids = options.QualifyingChildrenOverrides != null && options.QualifyingChildrenOverrides.TryGetValue(s.StaffId, out var k) ? k : 0;

            var model = new EaFormEmployeeModel
            {
                SerialNo = serial, StaffId = s.StaffId, EmployeeName = s.StaffName ?? "", PrimaryId = primary ?? "",
                TaxNo = s.TaxNo ?? "", EpfNo = s.EpfNo ?? "", SocsoNo = s.SocsoNo ?? "", JobTitle = s.JobTitle ?? "",
                JoinDate = s.JoinDate.HasValue ? DateOnly.FromDateTime(s.JoinDate.Value) : null,
                ResignDate = s.ResignDate.HasValue ? DateOnly.FromDateTime(s.ResignDate.Value) : null,
                MonthsPaid = staffMonths[s.StaffId].Count,
                EmployeeCategory = category, EmployeeStatus = ResolveStatus(s.JobTitle, s.ContractStatus),
                QualifyingChildrenCount = kids, QualifyingChildrenRelief = kids * ChildReliefPerChild,
                B1aGrossSalaryWagesLeavePay = a.B1a, B1bOvertimeAndExtraWork = a.Ot, B1bCommissionAndBonus = a.Comm,
                B1bDirectorFee = a.Dir, B1cAllowances = a.Allow, NonTaxableClaims = a.Claims,
                PcbMtd = a.Pcb, Cp38 = a.Cp38, Zakat = a.Zakat,
                EpfEmployee = a.Epf, SocsoEmployee = a.Socso, EisEmployee = a.Eis
            };
            string fn = $"EA_{taxYear}_{s.StaffId}_{PayrollReportCommon.SafeName(s.StaffName)}.html";
            for (int n = 2; !usedNames.Add(fn); n++) fn = $"EA_{taxYear}_{s.StaffId}_{PayrollReportCommon.SafeName(s.StaffName)}_{n}.html";
            employees.Add(model with { HtmlFileName = fn });
        }

        var ctx = new EaContext(profile, address, phone, taxYear, usedFallback);
        employees = employees.Select(e => e with { HtmlContent = WrapDocument($"Borang EA {taxYear} - {e.EmployeeName}", RenderEa(e, ctx)) }).ToList();
        string combinedName = $"Borang_EA_{slug}_{taxYear}_All.html";
        string combined = WrapDocument($"Borang EA {taxYear} - {profile.LegalCompanyName}", string.Concat(employees.Select(e => RenderEa(e, ctx))));

        // Tabular outputs.
        var cp8dCsv = BuildCp8dCsv(employees, slug, taxYear, warnings);
        var cp8dTxt = BuildCp8dPipe(employees, profile, slug, taxYear);
        var borangE = BuildBorangE(employees, monthAcc, monthStaff, profile, slug, taxYear, usedFallback);

        return new AnnualTaxExportResult(company, taxYear, profile, runIds, usedFallback, employees, combinedName, combined,
            cp8dCsv, cp8dTxt, borangE, warnings);
    }

    private static int ResolveStatus(string? jobTitle, string? contractStatus)
    {
        string t = (jobTitle ?? "").ToLowerInvariant();
        string c = (contractStatus ?? "").ToLowerInvariant();
        if (t.Contains("director") || t.Contains("manager")) return 1;
        if (c.Contains("contract") || t.Contains("contract")) return 3;
        if (c.Contains("part") || t.Contains("part-time") || t.Contains("part time")) return 4;
        if (c.Contains("intern") || t.Contains("intern")) return 5;
        return 2;
    }

    // =========================================================================
    // CP8D / BORANG E
    // =========================================================================
    private static string D(DateOnly? d) => d.HasValue ? d.Value.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture) : "";
    private static string Amt(decimal v) => PayrollExportWriter.FmtAmount(v);
    private static string Int(decimal v) => ((long)Math.Truncate(v)).ToString(CultureInfo.InvariantCulture);

    private static PayrollExportOutput BuildCp8dCsv(IReadOnlyList<EaFormEmployeeModel> emps, string slug, int year, List<string> warnings)
    {
        const string header = "Employee_Name,TIN,IC_Or_Passport,Employee_Category,Employee_Status,Retirement_Or_Contract_End_Date,Qualifying_Children_Count,Qualifying_Children_Relief_RM,Gross_Salary_Wages_LeavePay_RM,Fees_Commission_Bonus_OT_RM,Gross_Allowances_RM,BIK_RM,VOLA_RM,Pensions_RM,CP38_RM,Tax_Borne_By_Employer,PCB_MTD_RM,Zakat_RM,Approved_Relief_TP1_RM,Approved_Donations_RM,Professional_Body_Sub_RM,Employee_EPF_RM";
        var lines = new List<string> { header };
        foreach (var e in emps)
        {
            lines.Add(PayrollExportWriter.CsvLine(new[]
            {
                e.EmployeeName, e.TaxNo, e.PrimaryId, e.EmployeeCategory.ToString(), e.EmployeeStatus.ToString(), D(e.ResignDate),
                e.QualifyingChildrenCount.ToString(), Amt(e.QualifyingChildrenRelief), Amt(e.B1aGrossSalaryWagesLeavePay),
                Amt(e.B1bOvertimeAndExtraWork + e.B1bCommissionAndBonus + e.B1bDirectorFee), Amt(e.B1cAllowances),
                Amt(e.B2BenefitsInKind), Amt(e.B3ValueOfLivingAccommodation), Amt(e.Pensions), Amt(e.Cp38),
                e.TaxBorneByEmployer.ToString(), Amt(e.PcbMtd), Amt(e.Zakat), Amt(e.Tp1Relief), Amt(e.ApprovedDonations),
                Amt(e.ProfessionalBodySub), Amt(e.EpfEmployee)
            }));
        }
        return new PayrollExportOutput($"CP8D_{slug}_{year}.csv", PayrollExportWriter.JoinLines(lines), emps.Count,
            emps.Sum(e => e.TotalTaxableGross), Array.Empty<string>(), "LHDN_CP8D_CSV");
    }

    private static PayrollExportOutput BuildCp8dPipe(IReadOnlyList<EaFormEmployeeModel> emps, CompanyExportProfile p, string slug, int year)
    {
        var lines = new List<string>();
        foreach (var e in emps)
        {
            string[] c =
            {
                PayrollExportWriter.PipeCell(e.EmployeeName), PayrollExportWriter.PipeCell(e.TaxNo), PayrollExportWriter.PipeCell(e.PrimaryId),
                e.EmployeeCategory.ToString(), e.EmployeeStatus.ToString(), D(e.ResignDate),
                e.QualifyingChildrenCount.ToString(), Int(e.QualifyingChildrenRelief), Int(e.B1aGrossSalaryWagesLeavePay),
                Int(e.B1bOvertimeAndExtraWork + e.B1bCommissionAndBonus + e.B1bDirectorFee), Int(e.B1cAllowances),
                Int(e.B2BenefitsInKind), Int(e.B3ValueOfLivingAccommodation), Int(e.Pensions), Amt(e.Cp38),
                e.TaxBorneByEmployer.ToString(), Amt(e.PcbMtd), Amt(e.Zakat), Amt(e.Tp1Relief), Int(e.ApprovedDonations),
                Int(e.ProfessionalBodySub), Int(e.EpfEmployee)
            };
            lines.Add(string.Join('|', c));
        }
        string eno = PayrollExportWriter.DigitsOnly(p.EffectiveLhdnEmployerNo);
        if (eno.Length == 0) eno = slug;
        return new PayrollExportOutput($"P{eno}_{year}.txt", PayrollExportWriter.JoinLines(lines), emps.Count,
            emps.Sum(e => e.TotalTaxableGross), Array.Empty<string>(), "LHDN_CP8D_PIPE");
    }

    private static PayrollExportOutput BuildBorangE(IReadOnlyList<EaFormEmployeeModel> emps, Dictionary<int, Acc> monthAcc,
        Dictionary<int, HashSet<long>> monthStaff, CompanyExportProfile p, string slug, int year, bool draft)
    {
        var lines = new List<string>
        {
            "Employer_E_No,TIN,BRN,Company_Name,Remuneration_Year,Run_Status_Note,Total_Employees,New_Hires_In_Year,Resigned_In_Year,Total_Taxable_Gross,Total_Employee_EPF,Total_Employee_SOCSO_EIS,Total_PCB,Total_CP38,Total_NonTaxable_Claims",
            PayrollExportWriter.CsvLine(new[]
            {
                p.EffectiveLhdnEmployerNo, p.Tin, p.Brn, p.LegalCompanyName, year.ToString(),
                draft ? "DRAFT - NON-FINALIZED DATA (PREVIEW ONLY)" : "Finalized/Approved runs",
                emps.Count.ToString(),
                emps.Count(e => e.JoinDate?.Year == year).ToString(), emps.Count(e => e.ResignDate?.Year == year).ToString(),
                Amt(emps.Sum(e => e.TotalTaxableGross)), Amt(emps.Sum(e => e.EpfEmployee)),
                Amt(emps.Sum(e => e.SocsoEmployee + e.EisEmployee)), Amt(emps.Sum(e => e.PcbMtd)),
                Amt(emps.Sum(e => e.Cp38)), Amt(emps.Sum(e => e.NonTaxableClaims))
            }),
            "",
            "Month,Headcount,Taxable_Gross_RM,Employee_EPF_RM,Employee_SOCSO_EIS_RM,PCB_RM,CP38_RM"
        };
        for (int m = 1; m <= 12; m++)
        {
            monthAcc.TryGetValue(m, out var a);
            int heads = monthStaff.TryGetValue(m, out var set) ? set.Count : 0;
            var row = new BorangEMonthRow(m, heads, a?.Taxable ?? 0m, a?.Epf ?? 0m, (a?.Socso ?? 0m) + (a?.Eis ?? 0m), a?.Pcb ?? 0m, a?.Cp38 ?? 0m);
            lines.Add(PayrollExportWriter.CsvLine(new[]
            {
                new DateTime(year, m, 1).ToString("MMM", CultureInfo.InvariantCulture), row.Headcount.ToString(), Amt(row.GrossPay),
                Amt(row.EpfEmployee), Amt(row.SocsoEisEmployee), Amt(row.Pcb), Amt(row.Cp38)
            }));
        }
        return new PayrollExportOutput($"Borang_E_Summary_{slug}_{year}.csv", PayrollExportWriter.JoinLines(lines), emps.Count,
            emps.Sum(e => e.TotalTaxableGross), Array.Empty<string>(), "LHDN_BORANG_E");
    }

    // =========================================================================
    // EA HTML
    // =========================================================================
    private sealed record EaContext(CompanyExportProfile Company, string Address, string Phone, int Year, bool Draft);

    private const string Css = """
@page { size: A4 portrait; margin: 12mm; }
* { box-sizing: border-box; }
body { font-family: Arial, 'Segoe UI', sans-serif; font-size: 9pt; color: #111; margin: 0; }
.ea { position: relative; page-break-after: always; padding: 4mm; }
.ea:last-child { page-break-after: auto; }
.badge { display: inline-block; border: 2px solid #a61b1b; color: #a61b1b; padding: 2px 10px; font-weight: 700; margin-bottom: 4px; }
h1 { text-align: center; font-size: 13pt; margin: 2px 0; }
h2 { text-align: center; font-size: 9.5pt; margin: 0 0 6px 0; font-weight: 600; }
h3 { background: #e5e9ee; margin: 8px 0 0 0; padding: 3px 6px; font-size: 9pt; border: 1px solid #999; }
table { width: 100%; border-collapse: collapse; }
td { border: 1px solid #999; padding: 3px 6px; vertical-align: top; }
td.n { text-align: right; width: 22%; white-space: nowrap; }
td.k { width: 30%; background: #f7f8fa; }
tr.t td { font-weight: 700; background: #f1f3f6; }
.sig { margin-top: 18px; display: flex; justify-content: space-between; font-size: 8.5pt; }
.sig div { width: 45%; border-top: 1px solid #333; padding-top: 3px; }
.note { font-size: 7.5pt; color: #555; margin-top: 6px; }
@media print { body { -webkit-print-color-adjust: exact; print-color-adjust: exact; } .ea { padding: 0; } }
""";

    private static string WrapDocument(string title, string body) =>
        $"<!DOCTYPE html>\n<html lang=\"ms\"><head><meta charset=\"utf-8\"><title>{PayrollReportCommon.Enc(title)}</title><style>{Css}</style></head><body>\n{body}\n</body></html>";

    private static string RenderEa(EaFormEmployeeModel e, EaContext c)
    {
        string E(string? s) => PayrollReportCommon.Enc(s);
        string R(decimal v) => PayrollReportCommon.Rm(v);
        string Dash(string? s) => string.IsNullOrWhiteSpace(s) ? "-" : s!;
        var co = c.Company;
        var sb = new StringBuilder();
        sb.Append("<section class=\"ea\">");
        if (c.Draft) sb.Append("<div class=\"badge\">DRAFT — NON-FINALIZED DATA</div>");
        sb.Append("<h1>BORANG EA / FORM EA (C.P.8A)</h1>")
          .Append("<h2>PENYATA GAJI, UPAH DAN LAIN-LAIN ELAUN / STATEMENT OF REMUNERATION FROM EMPLOYMENT<br>BAGI TAHUN BERAKHIR 31 DISEMBER ").Append(c.Year)
          .Append(" / FOR THE YEAR ENDED 31 DECEMBER ").Append(c.Year).Append("</h2>");

        void Section(string title) => sb.Append("<h3>").Append(E(title)).Append("</h3><table>");
        void End() => sb.Append("</table>");
        void KV(string k, string v) => sb.Append("<tr><td class=\"k\">").Append(E(k)).Append("</td><td colspan=\"3\">").Append(E(v)).Append("</td></tr>");
        void Amount(string label, decimal v, bool total = false) =>
            sb.Append(total ? "<tr class=\"t\"><td>" : "<tr><td>").Append(E(label)).Append("</td><td class=\"n\">").Append(R(v)).Append("</td></tr>");

        Section("BAHAGIAN A: BUTIR-BUTIR MAJIKAN DAN PEKERJA / PART A: EMPLOYER AND EMPLOYEE PARTICULARS");
        sb.Append("<tr><td class=\"k\">Nama Majikan / Employer Name</td><td colspan=\"3\">").Append(E(co.LegalCompanyName)).Append("</td></tr>");
        KV("No. Rujukan Majikan (E) / Employer E-No", Dash(co.EffectiveLhdnEmployerNo));
        KV("No. Pendaftaran Syarikat / BRN", Dash(co.Brn));
        KV("Alamat / Address", Dash(string.Join(" | ", new[] { c.Address, string.IsNullOrWhiteSpace(c.Phone) ? "" : "Tel: " + c.Phone }.Where(s => !string.IsNullOrWhiteSpace(s)))));
        KV("Nama Pekerja / Employee Name", Dash(e.EmployeeName));
        KV("No. KP / Pasport / IC or Passport No.", Dash(e.PrimaryId));
        KV("No. Rujukan Cukai (TIN) / Tax Reference No.", Dash(e.TaxNo));
        KV("No. KWSP / EPF No.   |   No. PERKESO / SOCSO No.", $"{Dash(e.EpfNo)}   |   {Dash(e.SocsoNo)}");
        KV("Jawatan / Designation", Dash(e.JobTitle));
        KV("Tarikh Mula / Tarikh Henti Kerja / Commencement / Cessation", $"{Dash(D(e.JoinDate))} / {Dash(D(e.ResignDate))}");
        KV("Bilangan Bulan Dibayar / Months Paid", e.MonthsPaid.ToString());
        KV("Kategori Pekerja / Employee Category  |  Status", $"{e.EmployeeCategory}  |  {e.EmployeeStatus}");
        KV("Anak Layak / Qualifying Children  |  Pelepasan / Relief (RM)", $"{e.QualifyingChildrenCount}  |  {R(e.QualifyingChildrenRelief)}");
        KV("Cukai Ditanggung Majikan / Tax Borne by Employer", e.TaxBorneByEmployer == 1 ? "1 - Ya / Yes" : "2 - Tidak / No");
        End();

        Section("BAHAGIAN B: PENDAPATAN / PART B: REMUNERATION (RM)");
        Amount("B1(a) Gaji, upah, cuti bergaji / Gross salary, wages, leave pay", e.B1aGrossSalaryWagesLeavePay);
        Amount("B1(b) Kerja lebih masa dan kerja tambahan / Overtime and extra work", e.B1bOvertimeAndExtraWork);
        Amount("B1(b) Komisen atau bonus / Commission or bonus", e.B1bCommissionAndBonus);
        Amount("B1(b) Fi pengarah / Director's fee", e.B1bDirectorFee);
        Amount("B1(c) Elaun / Allowances", e.B1cAllowances);
        Amount("B2 Manfaat berupa barangan / Benefits in kind", e.B2BenefitsInKind);
        Amount("B3 Nilai tempat tinggal / Value of living accommodation", e.B3ValueOfLivingAccommodation);
        Amount("B4 ESOS / Employee share option scheme", e.B4Esos);
        Amount("B5 Pencen tidak diluluskan / Unapproved pension", e.B5UnapprovedPension);
        Amount("B6 Pampasan kehilangan pekerjaan / Compensation for loss of employment", e.B6CompensationLossOfEmployment);
        Amount("JUMLAH PENDAPATAN KENA CUKAI / TOTAL TAXABLE REMUNERATION", e.TotalTaxableGross, total: true);
        End();

        Section("BAHAGIAN C: PENCEN / PART C: PENSIONS (RM)");
        Amount("Pencen / Pensions", e.Pensions);
        End();

        Section("BAHAGIAN D: POTONGAN CUKAI / PART D: TAX DEDUCTIONS (RM)");
        Amount("Potongan Cukai Bulanan (PCB/MTD) / Monthly Tax Deduction", e.PcbMtd);
        Amount("CP38 / Arahan Potongan CP38 / CP38 deduction", e.Cp38);
        Amount("Zakat / Zakat", e.Zakat);
        Amount("Pelepasan TP1 / TP1 relief", e.Tp1Relief);
        End();

        Section("BAHAGIAN E: CARUMAN PEKERJA / PART E: EMPLOYEE CONTRIBUTIONS (RM)");
        Amount("KWSP / EPF (employee)", e.EpfEmployee);
        Amount("PERKESO / SOCSO (employee)", e.SocsoEmployee);
        Amount("SIP / EIS (employee)", e.EisEmployee);
        End();

        Section("BAHAGIAN F: BUKAN KENA CUKAI / PART F: NON-TAXABLE & EXEMPT (RM)");
        Amount("Tuntutan / Reimbursement of claims (non-taxable)", e.NonTaxableClaims);
        End();

        sb.Append("<div class=\"note\">Dokumen ini dijana komputer. / This document is computer-generated. Maklumat tertakluk kepada pengesahan majikan sebelum diserahkan kepada pekerja. / Subject to employer verification before issue to the employee.</div>");
        sb.Append("<div class=\"sig\"><div>Tandatangan Majikan / Employer's Signature</div><div>Tarikh / Date</div></div></section>\n");
        return sb.ToString();
    }

    // =========================================================================
    // WRITER
    // =========================================================================
    public static AnnualTaxWriteResult WriteToDirectory(AnnualTaxExportResult result, string directoryPath)
    {
        Directory.CreateDirectory(directoryPath);
        string indDir = Path.Combine(directoryPath, "Individual");
        var individual = new List<string>();
        if (result.Employees.Count > 0) Directory.CreateDirectory(indDir);
        foreach (var e in result.Employees)
        {
            string p = Path.Combine(indDir, e.HtmlFileName);
            PayrollReportCommon.WriteText(p, e.HtmlContent);
            individual.Add(p);
        }
        string combined = Path.Combine(directoryPath, result.CombinedEaFileName);
        PayrollReportCommon.WriteText(combined, result.CombinedEaHtmlContent);
        string csv = PayrollExportWriter.WriteToFile(result.Cp8dCsv, directoryPath);
        string txt = PayrollExportWriter.WriteToFile(result.Cp8dPipeTxt, directoryPath);
        string be = PayrollExportWriter.WriteToFile(result.BorangESummaryCsv, directoryPath);
        return new AnnualTaxWriteResult(directoryPath, combined, individual, csv, txt, be, Array.Empty<string>());
    }
}
