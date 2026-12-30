namespace SKSB_App.Core.Integration.Accounting.Reports;

using System.Globalization;
using System.Net;
using System.Text;

public sealed record PrintableParty(string Name, string RegNo = "", string Tin = "", string Address = "",
    string Phone = "", string Email = "");

public sealed record PrintableDocLine(int LineSeq, string Description, decimal Quantity, decimal UnitPrice,
    decimal Amount, string? TaxCode = null, decimal TaxAmount = 0m, string ProjectCode = "", string VehiclePlate = "");

public sealed record PrintableDocumentInput(string DocType, string DocNo, DateTime DocDate, PrintableParty Issuer,
    PrintableParty Counterparty, IReadOnlyList<PrintableDocLine> Lines, decimal Subtotal, decimal TaxTotal,
    decimal GrandTotal, DateTime? DueDate = null, string Currency = "MYR", string Reference = "", string Notes = "",
    string Status = "Posted", string? EinvoiceUuid = null, string? PaymentMethod = null, string? BankName = null,
    string? BankAccountNo = null);

public sealed record StatementLine(DateTime DocDate, string DocType, string DocNo, string Description,
    decimal Debit, decimal Credit, decimal RunningBalance);

public sealed record StatementOfAccountInput(PrintableParty Issuer, PrintableParty Counterparty, DateTime PeriodFrom,
    DateTime PeriodTo, decimal OpeningBalance, IReadOnlyList<StatementLine> Lines, decimal ClosingBalance,
    string Currency = "MYR");

// ============================================================================
// Print-ready A4 HTML renderer (no external resources)
// ============================================================================
public static class DocumentPrinter
{
    private static readonly CultureInfo Culture = CultureInfo.GetCultureInfo("en-MY");

    private const string Css = @"
@page{size:A4;margin:14mm}
*{box-sizing:border-box}
body{font-family:Segoe UI,Arial,sans-serif;font-size:11px;color:#1b1b1b;margin:0;padding:0}
.page{width:182mm;margin:0 auto}
h1{font-size:20px;margin:0;letter-spacing:.5px}
h2{font-size:14px;margin:0 0 4px 0}
.hdr{display:flex;justify-content:space-between;border-bottom:2px solid #222;padding-bottom:8px;margin-bottom:10px}
.muted{color:#555}
.meta td{padding:1px 6px 1px 0}
.box{border:1px solid #bbb;padding:6px 8px;margin-bottom:10px}
table.items{width:100%;border-collapse:collapse;margin-top:6px}
table.items th{background:#eee;border:1px solid #999;padding:4px;text-align:left}
table.items td{border:1px solid #ccc;padding:4px;vertical-align:top}
.r{text-align:right}
.tot{margin-left:auto;width:60mm;margin-top:8px}
.tot td{padding:2px 4px}
.tot .g td{border-top:2px solid #222;font-weight:bold;font-size:12px}
.badge{display:inline-block;border:1px solid #2a7;color:#2a7;padding:2px 6px;border-radius:3px;font-size:10px}
.sig{display:flex;justify-content:space-between;margin-top:46px}
.sig div{width:30%;border-top:1px solid #222;text-align:center;padding-top:3px}
.void{color:#b00;font-weight:bold}
";

    private static string E(string? s) => WebUtility.HtmlEncode(s ?? string.Empty);
    private static string Money(decimal v) => v.ToString("N2", Culture);
    private static string Rm(decimal v, string cur) => (cur == "MYR" ? "RM " : E(cur) + " ") + Money(v);
    private static string D(DateTime d) => d.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

    public static string GetDocumentTitle(string? docType) => (docType ?? "").Trim().ToUpperInvariant() switch
    {
        "PV" => "PAYMENT VOUCHER",
        "OR" => "OFFICIAL RECEIPT",
        "IV" => "TAX INVOICE",
        "PI" => "SUPPLIER BILL",
        "CN" => "CREDIT NOTE",
        "DN" => "DEBIT NOTE",
        "JV" => "JOURNAL VOUCHER",
        "CF" => "CASH BOOK PAYMENT",
        _ => "DOCUMENT"
    };

    private static void AppendPartyBlock(StringBuilder sb, string label, PrintableParty p)
    {
        sb.Append("<div class=\"box\"><div class=\"muted\">").Append(E(label)).Append("</div><b>")
          .Append(E(p.Name)).Append("</b>");
        if (!string.IsNullOrWhiteSpace(p.RegNo)) sb.Append("<br/>Reg No: ").Append(E(p.RegNo));
        if (!string.IsNullOrWhiteSpace(p.Tin)) sb.Append("<br/>TIN: ").Append(E(p.Tin));
        if (!string.IsNullOrWhiteSpace(p.Address)) sb.Append("<br/>").Append(E(p.Address).Replace("\n", "<br/>"));
        if (!string.IsNullOrWhiteSpace(p.Phone)) sb.Append("<br/>Tel: ").Append(E(p.Phone));
        if (!string.IsNullOrWhiteSpace(p.Email)) sb.Append("<br/>Email: ").Append(E(p.Email));
        sb.Append("</div>");
    }

    private static void AppendHead(StringBuilder sb, string title)
    {
        sb.Append("<!DOCTYPE html><html><head><meta charset=\"utf-8\"/><title>").Append(E(title))
          .Append("</title><style>").Append(Css).Append("</style></head><body><div class=\"page\">");
    }

    public static string RenderDocumentHtml(PrintableDocumentInput doc)
    {
        ArgumentNullException.ThrowIfNull(doc);
        var title = GetDocumentTitle(doc.DocType);
        var cur = string.IsNullOrWhiteSpace(doc.Currency) ? "MYR" : doc.Currency.Trim().ToUpperInvariant();
        var sb = new StringBuilder(4096);
        AppendHead(sb, $"{title} {doc.DocNo}");

        sb.Append("<div class=\"hdr\"><div><h2>").Append(E(doc.Issuer.Name)).Append("</h2><div class=\"muted\">");
        if (!string.IsNullOrWhiteSpace(doc.Issuer.RegNo)) sb.Append("Reg No: ").Append(E(doc.Issuer.RegNo)).Append("<br/>");
        if (!string.IsNullOrWhiteSpace(doc.Issuer.Tin)) sb.Append("TIN: ").Append(E(doc.Issuer.Tin)).Append("<br/>");
        if (!string.IsNullOrWhiteSpace(doc.Issuer.Address)) sb.Append(E(doc.Issuer.Address).Replace("\n", "<br/>")).Append("<br/>");
        if (!string.IsNullOrWhiteSpace(doc.Issuer.Phone)) sb.Append("Tel: ").Append(E(doc.Issuer.Phone)).Append(' ');
        if (!string.IsNullOrWhiteSpace(doc.Issuer.Email)) sb.Append(E(doc.Issuer.Email));
        sb.Append("</div></div><div style=\"text-align:right\"><h1>").Append(E(title)).Append("</h1>");
        sb.Append("<table class=\"meta\" style=\"margin-left:auto\">");
        sb.Append("<tr><td class=\"muted\">No</td><td><b>").Append(E(doc.DocNo)).Append("</b></td></tr>");
        sb.Append("<tr><td class=\"muted\">Date</td><td>").Append(D(doc.DocDate)).Append("</td></tr>");
        if (doc.DueDate.HasValue)
            sb.Append("<tr><td class=\"muted\">Due Date</td><td>").Append(D(doc.DueDate.Value)).Append("</td></tr>");
        if (!string.IsNullOrWhiteSpace(doc.Reference))
            sb.Append("<tr><td class=\"muted\">Ref</td><td>").Append(E(doc.Reference)).Append("</td></tr>");
        sb.Append("<tr><td class=\"muted\">Currency</td><td>").Append(E(cur)).Append("</td></tr>");
        if (string.Equals(doc.Status, "Voided", StringComparison.OrdinalIgnoreCase))
            sb.Append("<tr><td colspan=\"2\" class=\"void\">VOIDED</td></tr>");
        else if (!string.Equals(doc.Status, "Posted", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(doc.Status))
            sb.Append("<tr><td class=\"muted\">Status</td><td>").Append(E(doc.Status)).Append("</td></tr>");
        sb.Append("</table></div></div>");

        var cpLabel = doc.DocType.Trim().ToUpperInvariant() switch
        {
            "PV" => "Pay To",
            "OR" => "Received From",
            "PI" => "Supplier",
            "IV" or "CN" or "DN" => "Bill To",
            _ => "Party"
        };
        if (!string.IsNullOrWhiteSpace(doc.Counterparty.Name)) AppendPartyBlock(sb, cpLabel, doc.Counterparty);

        sb.Append("<table class=\"items\"><thead><tr><th style=\"width:6%\">#</th><th>Description</th>")
          .Append("<th class=\"r\">Qty</th><th class=\"r\">Unit Price</th><th>Tax</th><th class=\"r\">Tax Amt</th>")
          .Append("<th class=\"r\">Amount</th></tr></thead><tbody>");
        foreach (var l in doc.Lines ?? Array.Empty<PrintableDocLine>())
        {
            sb.Append("<tr><td>").Append(l.LineSeq).Append("</td><td>").Append(E(l.Description));
            var tags = new List<string>();
            if (!string.IsNullOrWhiteSpace(l.ProjectCode)) tags.Add("Project: " + l.ProjectCode);
            if (!string.IsNullOrWhiteSpace(l.VehiclePlate)) tags.Add("Vehicle: " + l.VehiclePlate);
            if (tags.Count > 0) sb.Append("<div class=\"muted\">").Append(E(string.Join(" | ", tags))).Append("</div>");
            sb.Append("</td><td class=\"r\">").Append(l.Quantity.ToString("0.##", Culture))
              .Append("</td><td class=\"r\">").Append(Money(l.UnitPrice))
              .Append("</td><td>").Append(E(l.TaxCode))
              .Append("</td><td class=\"r\">").Append(Money(l.TaxAmount))
              .Append("</td><td class=\"r\">").Append(Money(l.Amount)).Append("</td></tr>");
        }
        sb.Append("</tbody></table>");

        sb.Append("<table class=\"tot\"><tr><td>Subtotal</td><td class=\"r\">").Append(Rm(doc.Subtotal, cur)).Append("</td></tr>")
          .Append("<tr><td>Tax</td><td class=\"r\">").Append(Rm(doc.TaxTotal, cur)).Append("</td></tr>")
          .Append("<tr class=\"g\"><td>Total</td><td class=\"r\">").Append(Rm(doc.GrandTotal, cur)).Append("</td></tr></table>");

        if (!string.IsNullOrWhiteSpace(doc.PaymentMethod) || !string.IsNullOrWhiteSpace(doc.BankName) ||
            !string.IsNullOrWhiteSpace(doc.BankAccountNo))
        {
            sb.Append("<div class=\"box\" style=\"margin-top:10px\">");
            if (!string.IsNullOrWhiteSpace(doc.PaymentMethod)) sb.Append("Payment Method: ").Append(E(doc.PaymentMethod)).Append("<br/>");
            if (!string.IsNullOrWhiteSpace(doc.BankName)) sb.Append("Bank: ").Append(E(doc.BankName)).Append("<br/>");
            if (!string.IsNullOrWhiteSpace(doc.BankAccountNo)) sb.Append("Account No: ").Append(E(doc.BankAccountNo));
            sb.Append("</div>");
        }
        if (!string.IsNullOrWhiteSpace(doc.Notes))
            sb.Append("<div class=\"box\" style=\"margin-top:10px\"><b>Notes</b><br/>")
              .Append(E(doc.Notes).Replace("\n", "<br/>")).Append("</div>");
        if (!string.IsNullOrWhiteSpace(doc.EinvoiceUuid))
            sb.Append("<p><span class=\"badge\">MyInvois UUID: ").Append(E(doc.EinvoiceUuid)).Append("</span></p>");

        sb.Append("<div class=\"sig\"><div>Prepared By</div><div>Approved By</div><div>Received By</div></div>");
        sb.Append("</div></body></html>");
        return sb.ToString();
    }

    public static string RenderStatementOfAccountHtml(StatementOfAccountInput soa)
    {
        ArgumentNullException.ThrowIfNull(soa);
        var cur = string.IsNullOrWhiteSpace(soa.Currency) ? "MYR" : soa.Currency.Trim().ToUpperInvariant();
        var sb = new StringBuilder(4096);
        AppendHead(sb, "Statement of Account");

        sb.Append("<div class=\"hdr\"><div><h2>").Append(E(soa.Issuer.Name)).Append("</h2><div class=\"muted\">");
        if (!string.IsNullOrWhiteSpace(soa.Issuer.Address)) sb.Append(E(soa.Issuer.Address).Replace("\n", "<br/>"));
        sb.Append("</div></div><div style=\"text-align:right\"><h1>STATEMENT OF ACCOUNT</h1><div class=\"muted\">")
          .Append(D(soa.PeriodFrom)).Append(" - ").Append(D(soa.PeriodTo)).Append("</div></div></div>");
        AppendPartyBlock(sb, "Account Of", soa.Counterparty);

        sb.Append("<table class=\"items\"><thead><tr><th>Date</th><th>Type</th><th>Doc No</th><th>Description</th>")
          .Append("<th class=\"r\">Debit</th><th class=\"r\">Credit</th><th class=\"r\">Balance</th></tr></thead><tbody>");
        sb.Append("<tr><td colspan=\"6\"><b>Opening Balance</b></td><td class=\"r\"><b>")
          .Append(Money(soa.OpeningBalance)).Append("</b></td></tr>");
        foreach (var l in soa.Lines ?? Array.Empty<StatementLine>())
        {
            sb.Append("<tr><td>").Append(D(l.DocDate)).Append("</td><td>").Append(E(l.DocType))
              .Append("</td><td>").Append(E(l.DocNo)).Append("</td><td>").Append(E(l.Description))
              .Append("</td><td class=\"r\">").Append(l.Debit == 0m ? "" : Money(l.Debit))
              .Append("</td><td class=\"r\">").Append(l.Credit == 0m ? "" : Money(l.Credit))
              .Append("</td><td class=\"r\">").Append(Money(l.RunningBalance)).Append("</td></tr>");
        }
        sb.Append("<tr><td colspan=\"6\"><b>Closing Balance (").Append(E(cur)).Append(")</b></td><td class=\"r\"><b>")
          .Append(Money(soa.ClosingBalance)).Append("</b></td></tr></tbody></table>");
        sb.Append("</div></body></html>");
        return sb.ToString();
    }
}
