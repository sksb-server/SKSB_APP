namespace SKSB_App.Core.Integration.Payroll.Reports;

using SKSB_App.Core.Integration.Payroll.Exports;
using System.Globalization;
using System.Net;
using System.Text;

// =============================================================================
// MODELS
// =============================================================================

public sealed record LhdnEmployerHeader(string LegalCompanyName, string LhdnEmployerNo, string Brn, string Address, string Phone);

public sealed record LhdnEmployeeLifecycleRecord(
    long StaffId, string StaffName, string NricOrPassport, string TaxNo, string Nationality, string MaritalStatus,
    DateTime? DateOfBirth, string JobTitle, DateTime? JoinDate, DateTime? CessationDate, DateTime? DepartureDate,
    decimal MonthlyGrossSalary, decimal YtdGrossRemuneration, decimal YtdEpfEmployee, decimal YtdPcbPaid,
    string Address = "", string Reason = "");

public sealed record LhdnFormOutput(
    string FormCode, string FileNameCsv, string CsvContent, string FileNameHtml, string HtmlContent, IReadOnlyList<string> Warnings);

public sealed record Tp1DeclarationRow(
    long StaffId, string StaffName, string NricOrPassport, int TaxYear, decimal AdditionalReliefsAnnual, decimal ZakatMonthly,
    int ChildrenUnder18, int ChildrenHigherEd, int ChildrenDisabled, bool IsDisabledSelf, bool IsDisabledSpouse,
    bool SpouseWorking, string Remarks);

public sealed record Tp3PriorEmploymentRow(
    long StaffId, string StaffName, string NricOrPassport, int TaxYear, string PriorEmployerName, string PriorEmployerENo,
    decimal PriorYtdGross, decimal PriorYtdEpf, decimal PriorYtdPcb, decimal PriorYtdZakat, decimal PriorYtdBik, int MonthsProcessed);

/// <summary>Pure deterministic generators for LHDN employer lifecycle notifications (CP22 / CP22A / CP21) and TP1 / TP3 templates.</summary>
public static class LhdnLifecycleFormGenerator
{
    private const string ReviewNote = "FOR REVIEW / SUBMISSION VIA MYTAX e-CP22 / e-SPC";

    // =========================================================================
    // CP22 / CP22A / CP21
    // =========================================================================

    public static LhdnFormOutput GenerateCp22(LhdnEmployerHeader employer, LhdnEmployeeLifecycleRecord emp)
    {
        var w = new List<string>();
        if (string.IsNullOrWhiteSpace(employer.LhdnEmployerNo)) w.Add("Missing LHDN employer number (E-No).");
        if (emp.JoinDate == null) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing join date.");
        if (string.IsNullOrWhiteSpace(emp.NricOrPassport)) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing NRIC/passport.");
        return Build("CP22", "Notification of New Employee", employer, emp, emp.JoinDate, "Commencement Date", w,
            new (string, string)[] { ("Monthly Gross Salary (RM)", Amt(emp.MonthlyGrossSalary)) });
    }

    public static LhdnFormOutput GenerateCp22A(LhdnEmployerHeader employer, LhdnEmployeeLifecycleRecord emp)
    {
        var w = new List<string>();
        if (emp.CessationDate == null) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing cessation date.");
        if (string.IsNullOrWhiteSpace(emp.TaxNo)) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing income tax number.");
        if (string.IsNullOrWhiteSpace(emp.NricOrPassport)) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing NRIC/passport.");
        return Build("CP22A", "Notification of Cessation of Employment", employer, emp, emp.CessationDate, "Cessation Date", w,
            new (string, string)[]
            {
                ("Reason (Resignation/Retirement)", emp.Reason),
                ("YTD Gross Remuneration (RM)", Amt(emp.YtdGrossRemuneration)),
                ("YTD EPF Employee (RM)", Amt(emp.YtdEpfEmployee)),
                ("YTD PCB Paid (RM)", Amt(emp.YtdPcbPaid)),
            });
    }

    public static LhdnFormOutput GenerateCp21(LhdnEmployerHeader employer, LhdnEmployeeLifecycleRecord emp)
    {
        var w = new List<string>();
        if (emp.DepartureDate == null) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing departure date.");
        if (string.IsNullOrWhiteSpace(emp.TaxNo)) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing income tax number.");
        if (string.IsNullOrWhiteSpace(emp.NricOrPassport)) w.Add($"{emp.StaffName} (#{emp.StaffId}): missing NRIC/passport.");
        return Build("CP21", "Notification of Employee Leaving Malaysia", employer, emp, emp.DepartureDate, "Departure Date", w,
            new (string, string)[]
            {
                ("Reason", emp.Reason),
                ("YTD Gross Remuneration (RM)", Amt(emp.YtdGrossRemuneration)),
                ("YTD EPF Employee (RM)", Amt(emp.YtdEpfEmployee)),
                ("YTD PCB Paid (RM)", Amt(emp.YtdPcbPaid)),
            });
    }

    private static LhdnFormOutput Build(string code, string title, LhdnEmployerHeader er, LhdnEmployeeLifecycleRecord e,
        DateTime? keyDate, string keyDateLabel, List<string> warnings, IReadOnlyList<(string Label, string Value)> extra)
    {
        var fields = new List<(string Label, string Value)>
        {
            ("Employer", er.LegalCompanyName), ("Employer E-No", er.LhdnEmployerNo), ("BRN", er.Brn),
            ("Employer Address", er.Address), ("Employer Phone", er.Phone),
            ("Staff ID", e.StaffId.ToString(CultureInfo.InvariantCulture)), ("Employee Name", e.StaffName),
            ("NRIC / Passport", e.NricOrPassport), ("Income Tax No", e.TaxNo), ("Nationality", e.Nationality),
            ("Marital Status", e.MaritalStatus), ("Date of Birth", D(e.DateOfBirth)), ("Job Title", e.JobTitle),
            ("Employee Address", e.Address), ("Join Date", D(e.JoinDate)), (keyDateLabel, D(keyDate)),
        };
        fields.AddRange(extra);

        string slug = SafeSlug(e.StaffName, e.StaffId);
        var csv = new List<string>
        {
            PayrollExportWriter.CsvLine(new[] { "#" + code, ReviewNote }),
            PayrollExportWriter.CsvLine(new[] { "Form", $"{code} - {title}" }),
            "Field,Value",
        };
        foreach (var (l, v) in fields) csv.Add(PayrollExportWriter.CsvLine(new[] { l, v }));

        var h = new StringBuilder();
        h.Append("<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>").Append(Enc($"{code} - {title}")).Append("</title>")
         .Append("<style>body{font-family:Arial,sans-serif;margin:24px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #888;padding:6px;text-align:left}.note{color:#b00;font-weight:bold}</style></head><body>");
        h.Append("<p class=\"note\">").Append(Enc(ReviewNote)).Append("</p>");
        h.Append("<h2>").Append(Enc($"{code} - {title}")).Append("</h2><table>");
        foreach (var (l, v) in fields) h.Append("<tr><th>").Append(Enc(l)).Append("</th><td>").Append(Enc(v)).Append("</td></tr>");
        h.Append("</table>");
        if (warnings.Count > 0)
        {
            h.Append("<h3>Warnings</h3><ul>");
            foreach (var w in warnings) h.Append("<li>").Append(Enc(w)).Append("</li>");
            h.Append("</ul>");
        }
        h.Append("</body></html>");

        return new LhdnFormOutput(code, $"{code}_{slug}.csv", PayrollExportWriter.JoinLines(csv), $"{code}_{slug}.html", h.ToString(), warnings);
    }

    // =========================================================================
    // TP1 / TP3 TEMPLATES + PARSERS
    // =========================================================================

    private static readonly string[] Tp1Header =
    {
        "StaffId", "StaffName", "NricOrPassport", "TaxYear", "AdditionalReliefsAnnual", "ZakatMonthly", "ChildrenUnder18",
        "ChildrenHigherEd", "ChildrenDisabled", "IsDisabledSelf", "IsDisabledSpouse", "SpouseWorking", "Remarks"
    };

    private static readonly string[] Tp3Header =
    {
        "StaffId", "StaffName", "NricOrPassport", "TaxYear", "PriorEmployerName", "PriorEmployerENo", "PriorYtdGross",
        "PriorYtdEpf", "PriorYtdPcb", "PriorYtdZakat", "PriorYtdBik", "MonthsProcessed"
    };

    public static string GenerateTp1TemplateCsv(int taxYear) => PayrollExportWriter.JoinLines(new[]
    {
        PayrollExportWriter.CsvLine(new[] { "#TP1", ReviewNote, $"TaxYear={taxYear}" }),
        PayrollExportWriter.CsvLine(Tp1Header),
        PayrollExportWriter.CsvLine(new[] { "1", "EXAMPLE NAME", "900101-01-0001", taxYear.ToString(CultureInfo.InvariantCulture), "0.00", "0.00", "0", "0", "0", "false", "false", "false", "" }),
    });

    public static string GenerateTp3TemplateCsv(int taxYear) => PayrollExportWriter.JoinLines(new[]
    {
        PayrollExportWriter.CsvLine(new[] { "#TP3", ReviewNote, $"TaxYear={taxYear}" }),
        PayrollExportWriter.CsvLine(Tp3Header),
        PayrollExportWriter.CsvLine(new[] { "1", "EXAMPLE NAME", "900101-01-0001", taxYear.ToString(CultureInfo.InvariantCulture), "PRIOR EMPLOYER SDN BHD", "E1234567890", "0.00", "0.00", "0.00", "0.00", "0.00", "0" }),
    });

    public static (IReadOnlyList<Tp1DeclarationRow> Rows, IReadOnlyList<string> Errors) ParseTp1Csv(string csv)
    {
        var rows = new List<Tp1DeclarationRow>();
        var errors = new List<string>();
        foreach (var (lineNo, c) in DataRecords(csv, Tp1Header, errors))
        {
            try
            {
                rows.Add(new Tp1DeclarationRow(
                    Lng(c[0]), c[1], c[2], Int(c[3]), Dec(c[4]), Dec(c[5]), Int(c[6]), Int(c[7]), Int(c[8]),
                    Bool(c[9]), Bool(c[10]), Bool(c[11]), c[12]));
            }
            catch (FormatException ex) { errors.Add($"Line {lineNo}: {ex.Message}"); }
        }
        return (rows, errors);
    }

    public static (IReadOnlyList<Tp3PriorEmploymentRow> Rows, IReadOnlyList<string> Errors) ParseTp3Csv(string csv)
    {
        var rows = new List<Tp3PriorEmploymentRow>();
        var errors = new List<string>();
        foreach (var (lineNo, c) in DataRecords(csv, Tp3Header, errors))
        {
            try
            {
                rows.Add(new Tp3PriorEmploymentRow(
                    Lng(c[0]), c[1], c[2], Int(c[3]), c[4], c[5], Dec(c[6]), Dec(c[7]), Dec(c[8]), Dec(c[9]), Dec(c[10]), Int(c[11])));
            }
            catch (FormatException ex) { errors.Add($"Line {lineNo}: {ex.Message}"); }
        }
        return (rows, errors);
    }

    /// <summary>Yields data records (skipping #notes, header, blanks) with exactly header.Length cells.</summary>
    private static IEnumerable<(int Line, string[] Cells)> DataRecords(string? csv, string[] header, List<string> errors)
    {
        var result = new List<(int, string[])>();
        bool headerSeen = false;
        int n = 0;
        foreach (var cells in SplitCsv(csv ?? string.Empty))
        {
            n++;
            if (cells.Length == 0 || (cells.Length == 1 && cells[0].Trim().Length == 0)) continue;
            if (cells[0].Trim().StartsWith("#", StringComparison.Ordinal)) continue;
            if (!headerSeen)
            {
                headerSeen = true;
                if (!string.Equals(cells[0].Trim(), header[0], StringComparison.OrdinalIgnoreCase))
                    errors.Add($"Record {n}: unexpected header; expected '{string.Join(",", header)}'.");
                continue;
            }
            if (cells.Length != header.Length)
            {
                errors.Add($"Record {n}: expected {header.Length} columns but found {cells.Length}.");
                continue;
            }
            result.Add((n, cells.Select(x => x.Trim()).ToArray()));
        }
        if (!headerSeen) errors.Add("CSV is empty or missing header row.");
        return result;
    }

    private static IEnumerable<string[]> SplitCsv(string text)
    {
        var cells = new List<string>();
        var sb = new StringBuilder();
        bool quoted = false, any = false;
        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (quoted)
            {
                if (ch == '"') { if (i + 1 < text.Length && text[i + 1] == '"') { sb.Append('"'); i++; } else quoted = false; }
                else sb.Append(ch);
            }
            else if (ch == '"') { quoted = true; any = true; }
            else if (ch == ',') { cells.Add(sb.ToString()); sb.Clear(); any = true; }
            else if (ch == '\r' || ch == '\n')
            {
                if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                if (any || sb.Length > 0) { cells.Add(sb.ToString()); yield return cells.ToArray(); }
                cells.Clear(); sb.Clear(); any = false;
            }
            else { sb.Append(ch); any = true; }
        }
        if (any || sb.Length > 0) { cells.Add(sb.ToString()); yield return cells.ToArray(); }
    }

    // =========================================================================
    // HELPERS
    // =========================================================================

    private static string Enc(string? s) => WebUtility.HtmlEncode(s ?? string.Empty);
    private static string Amt(decimal v) => PayrollExportWriter.FmtAmount(v);
    private static string D(DateTime? d) => d.HasValue ? d.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "";

    private static string SafeSlug(string name, long id)
    {
        var sb = new StringBuilder();
        foreach (char ch in name ?? string.Empty) if (char.IsLetterOrDigit(ch)) sb.Append(ch);
        return $"{id}_{(sb.Length == 0 ? "Employee" : sb.ToString())}";
    }

    private static long Lng(string s) => s.Length == 0 ? 0 : long.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : throw new FormatException($"invalid integer '{s}'");
    private static int Int(string s) => s.Length == 0 ? 0 : int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : throw new FormatException($"invalid integer '{s}'");
    private static decimal Dec(string s) => s.Length == 0 ? 0m : decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out var v) ? v : throw new FormatException($"invalid amount '{s}'");
    private static bool Bool(string s) => s.Length == 0 ? false
        : s.Equals("true", StringComparison.OrdinalIgnoreCase) || s == "1" || s.Equals("yes", StringComparison.OrdinalIgnoreCase) ? true
        : s.Equals("false", StringComparison.OrdinalIgnoreCase) || s == "0" || s.Equals("no", StringComparison.OrdinalIgnoreCase) ? false
        : throw new FormatException($"invalid boolean '{s}'");
}
