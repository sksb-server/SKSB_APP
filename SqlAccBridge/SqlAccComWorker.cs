using System.Collections.Concurrent;
using System.Globalization;
using System.Runtime.InteropServices;

namespace SqlAccBridge;

public sealed record PvLineRequest(long ClaimId, string GlCode, string ProjectCode, string Description, string TaxCode, decimal TaxAmount, decimal Amount, string ReceiptDate = "", string ReceiptNo = "", string VendorName = "");

public sealed record PvCreateRequest(string Env, string DocDate, string Description, string PaymentMethod, List<PvLineRequest> Lines, string? DocNo = null);

public sealed record PvCreateResponse(bool Ok, string DocNo, long DocKey, string Env, int LineCount, decimal TotalAmount, string? Error = null, List<long>? DtlKeys = null);

public sealed class SqlAccOptions
{
    public string Username { get; set; } = "";
    public string Password { get; set; } = "";
    public string ProdDcfPath { get; set; } = "";
    public string ProdDatabase { get; set; } = "";
    public string DebugDcfPath { get; set; } = "";
    public string DebugDatabase { get; set; } = "";
    public string DefaultPaymentMethod { get; set; } = "310-002";
}

/// <summary>Serializes all SQL Accounting COM calls on one dedicated STA thread.</summary>
public sealed class SqlAccComWorker : IDisposable
{
    private readonly SqlAccOptions _cfg;
    private readonly BlockingCollection<Action> _queue = new();
    private readonly Thread _thread;

    public SqlAccComWorker(SqlAccOptions cfg)
    {
        _cfg = cfg;
        _thread = new Thread(Run) { IsBackground = true, Name = "SqlAccComSTA" };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    private void Run()
    {
        foreach (var work in _queue.GetConsumingEnumerable())
        {
            try { work(); } catch { /* work wrappers report via TaskCompletionSource */ }
        }
    }

    public Task<PvCreateResponse> CreatePaymentVoucherAsync(PvCreateRequest req, CancellationToken ct)
    {
        var tcs = new TaskCompletionSource<PvCreateResponse>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            _queue.Add(() =>
            {
                if (ct.IsCancellationRequested) { tcs.TrySetCanceled(ct); return; }
                try { tcs.TrySetResult(CreatePv(req)); }
                catch (OperationCanceledException) { tcs.TrySetCanceled(ct); }
                catch (Exception ex) { tcs.TrySetException(ex); }
            }, ct);
        }
        catch (OperationCanceledException) { tcs.TrySetCanceled(ct); }
        catch (Exception ex) { tcs.TrySetException(ex); }
        return tcs.Task;
    }

    private PvCreateResponse CreatePv(PvCreateRequest req)
    {
        if (req.Lines == null || req.Lines.Count == 0)
            throw new ArgumentException("Lines must not be empty.");
        if (!DateOnly.TryParseExact(req.DocDate, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var docDate))
            throw new ArgumentException("DocDate must be in yyyy-MM-dd format.");

        bool isDebug = string.Equals(req.Env, "debug", StringComparison.OrdinalIgnoreCase);
        string dcfPath = isDebug ? _cfg.DebugDcfPath : _cfg.ProdDcfPath;
        string dbName = isDebug ? _cfg.DebugDatabase : _cfg.ProdDatabase;
        string env = isDebug ? "debug" : "prod";
        string pm = string.IsNullOrWhiteSpace(req.PaymentMethod) ? _cfg.DefaultPaymentMethod : req.PaymentMethod.Trim();

        dynamic? biz = null;
        dynamic? pv = null;
        dynamic? main = null;
        dynamic? detail = null;
        dynamic? bizObjects = null;
        dynamic? dataSets = null;
        try
        {
            var progType = Type.GetTypeFromProgID("SQLACC.BizApp")
                ?? throw new InvalidOperationException("SQLACC.BizApp COM server is not registered.");
            biz = Activator.CreateInstance(progType)!;
            biz.Login(_cfg.Username, _cfg.Password, dcfPath, dbName);

            bizObjects = biz.BizObjects;
            pv = bizObjects.Find("GL_PV");
            pv.New();
            dataSets = pv.DataSets;
            main = dataSets.Find("MainDataSet");

            SetField(main, "DOCNO", string.IsNullOrWhiteSpace(req.DocNo) ? "<<New>>" : req.DocNo.Trim());
            SetField(main, "DOCDATE", docDate.ToDateTime(TimeOnly.MinValue));
            SetField(main, "DESCRIPTION", string.IsNullOrWhiteSpace(req.Description) ? "PETTY CASH" : req.Description.Trim());
            SetField(main, "PAYMENTMETHOD", pm);
            SetField(main, "AREA", "----");
            SetField(main, "AGENT", "----");
            SetField(main, "PROJECT", "----");

            detail = dataSets.Find("cdsDocDetail");
            decimal total = 0m;
            foreach (var line in req.Lines)
            {
                var amount = decimal.Round(line.Amount, 2);
                detail.Append();
                SetField(detail, "CODE", Trunc(line.GlCode, 10));
                SetField(detail, "DESCRIPTION", Trunc(line.Description, 200));
                SetField(detail, "PROJECT", string.IsNullOrWhiteSpace(line.ProjectCode) ? "----" : Trunc(line.ProjectCode, 20));
                SetField(detail, "AREA", "----");
                SetField(detail, "AGENT", "----");
                SetField(detail, "AMOUNT", (double)amount);
                if (!string.IsNullOrWhiteSpace(line.TaxCode))
                {
                    SetField(detail, "TAX", line.TaxCode.Trim());
                    SetField(detail, "TAXAMT", (double)decimal.Round(line.TaxAmount, 2));
                    SetField(detail, "TAXINCLUSIVE", false);
                }
                if (DateOnly.TryParseExact(line.ReceiptDate, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var rcptDate))
                    SetField(detail, "GST_DOCDATE", rcptDate.ToDateTime(TimeOnly.MinValue));
                if (!string.IsNullOrWhiteSpace(line.ReceiptNo))
                    SetField(detail, "GST_DOCNO", Trunc(line.ReceiptNo, 40));
                if (!string.IsNullOrWhiteSpace(line.VendorName))
                    SetField(detail, "COMPANYNAME", Trunc(line.VendorName, 100));
                detail.Post();
                total += amount;
            }

            try
            {
                pv.Save();
            }
            catch (Exception ex)
            {
                try { pv.Cancel(); } catch { }
                throw new InvalidOperationException("SQL Accounting save failed: " + ex.Message, ex);
            }

            string docNo;
            dynamic? docNoField = null;
            try
            {
                docNoField = main.FindField("DOCNO");
                docNo = Convert.ToString(docNoField?.AsString ?? docNoField?.Value ?? "")!.Trim();
            }
            finally { ReleaseCom(docNoField); }
            long docKey;
            dynamic? docKeyField = null;
            try
            {
                docKeyField = main.FindField("DOCKEY");
                docKey = Convert.ToInt64(docKeyField?.Value ?? 0L);
            }
            finally { ReleaseCom(docKeyField); }

            // DTLKEY per detail line (posting order) so callers can soft-link rows to GL_CBDTL.
            // A COM quirk here must never fail an already-saved PV.
            var dtlKeys = new List<long>();
            try
            {
                detail.First();
                while (!(bool)detail.Eof)
                {
                    long k = 0;
                    dynamic? dtlField = null;
                    try
                    {
                        dtlField = detail.FindField("DTLKEY");
                        k = Convert.ToInt64(dtlField?.Value ?? 0L);
                    }
                    catch { }
                    finally { ReleaseCom(dtlField); }
                    dtlKeys.Add(k);
                    detail.Next();
                }
            }
            catch { dtlKeys.Clear(); }

            return new PvCreateResponse(true, docNo, docKey, env, req.Lines.Count, total, null,
                dtlKeys.Count == req.Lines.Count ? dtlKeys : null);
        }
        finally
        {
            if (biz != null)
            {
                try { if ((bool)biz.IsLogin) biz.Logout(); } catch { }
            }
            foreach (object? o in new object?[] { detail, main, dataSets, pv, bizObjects, biz })
            {
                try { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); } catch { }
            }
        }
    }

    private static string Trunc(string? s, int max)
    {
        s = (s ?? "").Trim();
        return s.Length <= max ? s : s[..max];
    }

    private static void SetField(dynamic ds, string name, object value)
    {
        dynamic? f = null;
        try
        {
            f = ds.FindField(name);
            if (f != null) f.Value = value;
        }
        finally { ReleaseCom(f); }
    }

    private static void ReleaseCom(object? o)
    {
        try { if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o); } catch { }
    }

    public void Dispose()
    {
        _queue.CompleteAdding();
        _thread.Join(TimeSpan.FromSeconds(5));
    }
}
