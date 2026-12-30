namespace SKSB_App.Core.Integration.Payroll.Exports;

public sealed record BankIbgFormatConfig(
    string FormatKey,
    string DisplayName,
    string FileSlug,
    string? PrimaryBankMatch,
    bool IncludeBicAndTransferMode,
    bool IncludeSummaryHeader = true,
    char Delimiter = ',',
    string ReferencePrefix = "SAL",
    IReadOnlyDictionary<string, string>? BicMap = null)
{
    public static BankIbgFormatConfig HongLeongBank { get; } = new(
        "HLB_CONNECT_BIZ", "Hong Leong Bank (Primary IBG)", "HLB", "Hong Leong", true);

    public static BankIbgFormatConfig GenericIbg { get; } = new(
        "GENERIC_IBG", "Generic Bank Bulk IBG CSV", "GENERIC", null, false);
}

public sealed class BankIbgExporter : IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> IPayrollExporter.Generate(PayrollExportRun run) => new[] { Generate(run) };

    // Public SWIFT/BIC codes only.
    public static readonly IReadOnlyDictionary<string, string> DefaultBicMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
    {
        ["Hong Leong Bank"] = "HLBBMYKL",
        ["Maybank"] = "MBBEMYKL",
        ["CIMB Bank"] = "CIBBMYKL",
        ["Public Bank"] = "PBBEMYKL",
        ["RHB Bank"] = "RHBBMYKL",
        ["AmBank"] = "ARBKMYKL",
        ["Bank Islam"] = "BIMBMYKL",
        ["Bank Simpanan Nasional"] = "BSNAMYKL",
        ["GXBank"] = "GXSPMYKL",
        ["OCBC Bank"] = "OCBCMYKL",
        ["UOB"] = "UOVBMYKL",
        ["HSBC"] = "HBMBMYKL",
        ["Standard Chartered"] = "SCBLMYKX",
        ["Affin Bank"] = "PHBMMYKL",
        ["Alliance Bank"] = "MFBBMYKL",
        ["Bank Rakyat"] = "BKRMMYKL",
        ["Bank Muamalat"] = "BMMBMYKL",
        ["Agrobank"] = "AGOBMYKL",
    };

    private static readonly (string Alias, string Key)[] Aliases =
    {
        ("HLB", "Hong Leong Bank"), ("MBB", "Maybank"), ("CIMB", "CIMB Bank"), ("PBB", "Public Bank"),
        ("RHB", "RHB Bank"), ("BSN", "Bank Simpanan Nasional"), ("BIMB", "Bank Islam"),
    };

    public static BankIbgFormatConfig ResolveDefaultFormat(CompanyExportProfile profile) => BankIbgFormatConfig.HongLeongBank;

    public static string? LookupBic(string? bankName, IReadOnlyDictionary<string, string>? map = null)
    {
        string name = (bankName ?? string.Empty).Trim();
        if (name.Length == 0) return null;
        var dict = map ?? DefaultBicMap;
        if (dict.TryGetValue(name, out var exact)) return exact;
        foreach (var kv in dict)
            if (name.Contains(kv.Key, StringComparison.OrdinalIgnoreCase) || kv.Key.Contains(name, StringComparison.OrdinalIgnoreCase))
                return kv.Value;
        foreach (var (alias, key) in Aliases)
        {
            bool hit = string.Equals(name, alias, StringComparison.OrdinalIgnoreCase)
                || name.Split(' ', '-', '/', '(', ')').Any(t => string.Equals(t, alias, StringComparison.OrdinalIgnoreCase));
            if (hit && dict.TryGetValue(key, out var v)) return v;
        }
        return null;
    }

    public static PayrollExportOutput Generate(PayrollExportRun run, BankIbgFormatConfig? config = null)
    {
        var cfg = config ?? ResolveDefaultFormat(run.CompanyProfile);
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        char d = cfg.Delimiter;

        if (string.IsNullOrWhiteSpace(p.DebitAccountNo))
            warnings.Add("Company primary debit bank account is not configured in company_bank_accounts.");

        var included = new List<PayrollExportLine>();
        foreach (var l in run.OrderedLines)
        {
            if (l.NetPay <= 0m)
            {
                warnings.Add($"{l.StaffName} (#{l.StaffId}): Net Pay RM {l.NetPay:0.00} is not positive; skipped.");
                continue;
            }
            if (PayrollExportWriter.DigitsOnly(l.BankAccount).Length == 0 || string.IsNullOrWhiteSpace(l.BankName))
            {
                warnings.Add($"ERROR: {l.StaffName} (#{l.StaffId}) excluded from Bank IBG (missing bank name/account; Net Pay RM {l.NetPay:0.00} requires manual/cash payout).");
                continue;
            }
            included.Add(l);
            if (cfg.IncludeBicAndTransferMode && LookupBic(l.BankName, cfg.BicMap) == null)
                warnings.Add($"{l.StaffName} (#{l.StaffId}): no BIC found for bank '{l.BankName}'.");
            string beneId = !string.IsNullOrWhiteSpace(l.PayeeId) ? l.PayeeId : l.PrimaryId;
            if (string.IsNullOrWhiteSpace(beneId)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing IC/passport (payee).");
        }

        decimal total = included.Sum(l => l.NetPay);
        var rows = new List<string>();
        if (cfg.IncludeSummaryHeader)
            rows.Add(PayrollExportWriter.CsvLine(new[]
            {
                "#BANK_IBG", "Format", cfg.FormatKey, "Company", p.LegalCompanyName, "Period", $"{run.PayYear:0000}-{run.PayMonth:00}",
                "Records", included.Count.ToString(), "TotalNetPay", PayrollExportWriter.FmtAmount(total)
            }, d));

        string header = "Bank Name,Account No,Beneficiary Name,IC/Passport,Net Pay,Reference";
        if (cfg.IncludeBicAndTransferMode) header += ",Bank BIC,Transfer Type";
        rows.Add(d == ',' ? header : header.Replace(',', d));

        foreach (var l in included)
        {
            string reference = $"{cfg.ReferencePrefix}-{run.CompanySlug}-{run.PayYear:0000}{run.PayMonth:00}-{l.StaffId:0000}";
            string beneficiaryName = !string.IsNullOrWhiteSpace(l.PayeeName) ? l.PayeeName : l.StaffName;
            string beneficiaryId = !string.IsNullOrWhiteSpace(l.PayeeId) ? l.PayeeId : l.PrimaryId;
            var cells = new List<string?>
            {
                l.BankName, PayrollExportWriter.DigitsOnly(l.BankAccount), beneficiaryName, beneficiaryId,
                PayrollExportWriter.FmtAmount(l.NetPay), reference
            };
            if (cfg.IncludeBicAndTransferMode)
            {
                bool primary = !string.IsNullOrWhiteSpace(cfg.PrimaryBankMatch)
                    && l.BankName.Contains(cfg.PrimaryBankMatch!, StringComparison.OrdinalIgnoreCase);
                cells.Add(LookupBic(l.BankName, cfg.BicMap) ?? "");
                cells.Add(primary ? "HLB" : "IBG");
            }
            rows.Add(PayrollExportWriter.CsvLine(cells, d));
        }

        return new PayrollExportOutput(
            $"Bank_IBG_{cfg.FileSlug}_{run.CompanySlug}_{run.PayYear:0000}{run.PayMonth:00}.csv",
            PayrollExportWriter.JoinLines(rows), included.Count, total, warnings, "BANK_IBG");
    }
}
