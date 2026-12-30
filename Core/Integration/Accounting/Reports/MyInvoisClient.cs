namespace SKSB_App.Core.Integration.Accounting.Reports;

using System.Globalization;
using System.Text.Json;
using Dapper;
using SKSB_App.Core.Integration.Database;

public static class EinvoiceStatuses
{
    public const string Queued = "Queued";
    public const string Submitted = "Submitted";
    public const string Valid = "Valid";
    public const string Invalid = "Invalid";
    public const string Cancelled = "Cancelled";
}

public sealed record EinvoiceSubmissionRecord(long SubmissionId, long DocId, string? PayloadJson, string? MyInvoisUuid,
    string? MyInvoisLongId, string Status, string? ErrorDetail, DateTime? SubmittedAt, DateTime? ValidatedAt);

public sealed record MyInvoisPayloadResult(bool IsValid, string? JsonPayload, IReadOnlyList<string> ValidationErrors);

// ============================================================================
// Pure payload builder (UBL-inspired, offline; no HTTP)
// ============================================================================
public static class MyInvoisPayloadBuilder
{
    /// <summary>LHDN general TIN for buyers without a TIN (e.g. consumers).</summary>
    public const string GeneralPublicTin = "EI00000000010";

    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static decimal R(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero);

    public static string MapInvoiceTypeCode(string? docType) => (docType ?? "").Trim().ToUpperInvariant() switch
    {
        "IV" => "01",
        "CN" => "02",
        "DN" => "03",
        "PI" => "11", // self-billed invoice
        _ => ""
    };

    public static MyInvoisPayloadResult BuildDocumentPayload(PrintableDocumentInput doc)
    {
        var errors = new List<string>();
        if (doc == null)
            return new MyInvoisPayloadResult(false, null, new[] { "Document is required." });

        var typeCode = MapInvoiceTypeCode(doc.DocType);
        if (typeCode.Length == 0) errors.Add($"Document type '{doc.DocType}' is not eligible for e-Invoice.");
        if (string.IsNullOrWhiteSpace(doc.DocNo)) errors.Add("Document number is required.");
        if (doc.DocDate == default) errors.Add("Document date is required.");

        var issuer = doc.Issuer;
        if (issuer == null || string.IsNullOrWhiteSpace(issuer.Name)) errors.Add("Issuer name is required.");
        if (issuer == null || string.IsNullOrWhiteSpace(issuer.Tin)) errors.Add("Issuer TIN is required.");
        if (issuer == null || string.IsNullOrWhiteSpace(issuer.RegNo)) errors.Add("Issuer registration number is required.");

        var buyer = doc.Counterparty;
        if (buyer == null || string.IsNullOrWhiteSpace(buyer.Name)) errors.Add("Counterparty name is required.");
        var buyerTin = string.IsNullOrWhiteSpace(buyer?.Tin) ? "" : buyer!.Tin.Trim();
        if (buyerTin.Length == 0)
        {
            // Fallback only valid for general-public buyers: requires some other identifier or explicit name.
            buyerTin = GeneralPublicTin;
            if (buyer == null || string.IsNullOrWhiteSpace(buyer.RegNo))
                errors.Add($"Counterparty TIN or registration number is required (fallback TIN {GeneralPublicTin} needs an ID).");
        }

        if (doc.Lines == null || doc.Lines.Count == 0) errors.Add("At least one document line is required.");
        if (doc.GrandTotal <= 0m) errors.Add("Grand total must be positive.");

        if (errors.Count > 0)
            return new MyInvoisPayloadResult(false, null, errors);

        var cur = string.IsNullOrWhiteSpace(doc.Currency) ? "MYR" : doc.Currency.Trim().ToUpperInvariant();
        var lines = doc.Lines.Select((l, i) => new
        {
            ID = (l.LineSeq > 0 ? l.LineSeq : i + 1).ToString(Inv),
            Description = l.Description ?? "",
            Quantity = l.Quantity,
            UnitPrice = R(l.UnitPrice),
            LineExtensionAmount = R(l.Amount),
            TaxCode = l.TaxCode ?? "",
            TaxAmount = R(l.TaxAmount)
        }).ToList();

        var payload = new
        {
            Invoice = new
            {
                ID = doc.DocNo.Trim(),
                IssueDate = doc.DocDate.ToString("yyyy-MM-dd", Inv),
                IssueTime = "00:00:00Z",
                InvoiceTypeCode = typeCode,
                DocumentCurrencyCode = cur,
                DueDate = doc.DueDate?.ToString("yyyy-MM-dd", Inv),
                BillingReference = string.IsNullOrWhiteSpace(doc.Reference) ? null : doc.Reference.Trim(),
                AccountingSupplierParty = Party(issuer!, issuer!.Tin.Trim()),
                AccountingCustomerParty = Party(buyer!, buyerTin),
                InvoiceLine = lines,
                LegalMonetaryTotal = new
                {
                    LineExtensionAmount = R(doc.Subtotal),
                    TaxExclusiveAmount = R(doc.Subtotal),
                    TaxInclusiveAmount = R(doc.GrandTotal),
                    PayableAmount = R(doc.GrandTotal)
                },
                TaxTotal = new { TaxAmount = R(doc.TaxTotal) }
            }
        };

        var json = JsonSerializer.Serialize(payload, new JsonSerializerOptions
        {
            WriteIndented = false,
            DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull
        });
        return new MyInvoisPayloadResult(true, json, Array.Empty<string>());
    }

    private static object Party(PrintableParty p, string tin) => new
    {
        Name = p.Name.Trim(),
        TIN = tin,
        RegistrationNumber = p.RegNo?.Trim() ?? "",
        Address = p.Address ?? "",
        Telephone = p.Phone ?? "",
        Email = p.Email ?? ""
    };
}

// ============================================================================
// PostgreSQL submission queue (no live LHDN calls in Phase 0)
// ============================================================================
public sealed class MyInvoisQueueService
{
    private sealed class SubmissionDto
    {
        public long SubmissionId { get; set; }
        public long DocId { get; set; }
        public string? PayloadJson { get; set; }
        public string? MyInvoisUuid { get; set; }
        public string? MyInvoisLongId { get; set; }
        public string Status { get; set; } = "";
        public string? ErrorDetail { get; set; }
        public DateTime? SubmittedAt { get; set; }
        public DateTime? ValidatedAt { get; set; }
    }

    public long EnqueueDocument(PostgreSqlService db, long docId, PrintableDocumentInput doc)
    {
        ArgumentNullException.ThrowIfNull(db);
        var result = MyInvoisPayloadBuilder.BuildDocumentPayload(doc);
        if (!result.IsValid || result.JsonPayload == null)
            throw new InvalidOperationException("e-Invoice payload invalid: " + string.Join("; ", result.ValidationErrors));

        long id = 0;
        db.ExecuteInTransaction((conn, trx) =>
        {
            id = conn.ExecuteScalar<long>(@"
INSERT INTO public.einvoice_submissions (doc_id, payload_json, status)
VALUES (@DocId, CAST(@Json AS jsonb), 'Queued')
RETURNING submission_id;", new { DocId = docId, Json = result.JsonPayload }, trx);
            conn.Execute("UPDATE public.accounting_documents SET einvoice_status = 'Queued' WHERE doc_id = @DocId;",
                new { DocId = docId }, trx);
        });
        return id;
    }

    public IReadOnlyList<EinvoiceSubmissionRecord> ListPending(PostgreSqlService db, int limit = 100)
    {
        ArgumentNullException.ThrowIfNull(db);
        const string sql = @"
SELECT submission_id AS SubmissionId, doc_id AS DocId, payload_json::text AS PayloadJson,
       myinvois_uuid AS MyInvoisUuid, myinvois_long_id AS MyInvoisLongId, status AS Status,
       error_detail AS ErrorDetail, submitted_at AS SubmittedAt, validated_at AS ValidatedAt
FROM public.einvoice_submissions
WHERE status = 'Queued'
ORDER BY submission_id
LIMIT @Limit;";
        return db.Query<SubmissionDto>(sql, new { Limit = Math.Max(1, limit) })
            .Select(d => new EinvoiceSubmissionRecord(d.SubmissionId, d.DocId, d.PayloadJson, d.MyInvoisUuid,
                d.MyInvoisLongId, d.Status, d.ErrorDetail, d.SubmittedAt, d.ValidatedAt))
            .ToList();
    }

    public void MarkSubmitted(PostgreSqlService db, long submissionId, string myInvoisUuid, string? longId = null)
    {
        ArgumentNullException.ThrowIfNull(db);
        if (string.IsNullOrWhiteSpace(myInvoisUuid))
            throw new ArgumentException("MyInvois UUID is required.", nameof(myInvoisUuid));
        db.ExecuteInTransaction((conn, trx) =>
        {
            var docId = conn.ExecuteScalar<long?>(@"
UPDATE public.einvoice_submissions
SET status = 'Submitted', submitted_at = CURRENT_TIMESTAMP, myinvois_uuid = @Uuid, myinvois_long_id = @LongId
WHERE submission_id = @Id
RETURNING doc_id;", new { Id = submissionId, Uuid = myInvoisUuid.Trim(), LongId = longId }, trx);
            if (docId == null) throw new InvalidOperationException($"e-Invoice submission {submissionId} not found.");
            conn.Execute(@"UPDATE public.accounting_documents
SET einvoice_uuid = @Uuid, einvoice_status = 'Submitted' WHERE doc_id = @DocId;",
                new { DocId = docId.Value, Uuid = myInvoisUuid.Trim() }, trx);
        });
    }

    public void MarkValidationResult(PostgreSqlService db, long submissionId, bool isValid, string? errorDetail = null)
    {
        ArgumentNullException.ThrowIfNull(db);
        var status = isValid ? EinvoiceStatuses.Valid : EinvoiceStatuses.Invalid;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var docId = conn.ExecuteScalar<long?>(@"
UPDATE public.einvoice_submissions
SET status = @Status, validated_at = CURRENT_TIMESTAMP, error_detail = @Error
WHERE submission_id = @Id
RETURNING doc_id;", new { Id = submissionId, Status = status, Error = isValid ? null : errorDetail }, trx);
            if (docId == null) throw new InvalidOperationException($"e-Invoice submission {submissionId} not found.");
            conn.Execute("UPDATE public.accounting_documents SET einvoice_status = @Status WHERE doc_id = @DocId;",
                new { DocId = docId.Value, Status = status }, trx);
        });
    }

    public void MarkCancelled(PostgreSqlService db, long submissionId, string reason)
    {
        ArgumentNullException.ThrowIfNull(db);
        db.ExecuteInTransaction((conn, trx) =>
        {
            var docId = conn.ExecuteScalar<long?>(@"
UPDATE public.einvoice_submissions
SET status = 'Cancelled', error_detail = @Reason
WHERE submission_id = @Id
RETURNING doc_id;", new { Id = submissionId, Reason = reason }, trx);
            if (docId == null) throw new InvalidOperationException($"e-Invoice submission {submissionId} not found.");
            conn.Execute("UPDATE public.accounting_documents SET einvoice_status = 'Cancelled' WHERE doc_id = @DocId;",
                new { DocId = docId.Value }, trx);
        });
    }
}
