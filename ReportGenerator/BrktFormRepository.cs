namespace SKSB_App.ReportGenerator;

using Npgsql;
using SKSB_App.Core.Integration.Database;

public sealed class BrktFormRecord
{
    public long Id { get; set; }
    public string Rujukan { get; set; } = string.Empty;
    public int Versi { get; set; }
    public string AktivitiId { get; set; } = string.Empty;
    public string? ProjectId { get; set; }
    public string Team { get; set; } = string.Empty;
    public string Lokasi { get; set; } = string.Empty;
    public DateTime? TarikhKerja { get; set; }
    public string MasaTiba { get; set; } = string.Empty;
    public string MasaMulaKerja { get; set; } = string.Empty;
    public string MasaSiapKerja { get; set; } = string.Empty;
    public string NamaPengisi { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }

    public List<BrktFormUsage> Usages { get; set; } = new();

    public string DisplayLabel =>
        $"{AktivitiId} — {Team} — {(TarikhKerja?.ToString("yyyy-MM-dd") ?? "?")} — {Lokasi}";

    private static bool Matches(BrktFormUsage u, string? user, string? machine) =>
        string.Equals(u.UsedBy, user ?? string.Empty, StringComparison.OrdinalIgnoreCase) &&
        string.Equals(u.MachineName, machine ?? string.Empty, StringComparison.OrdinalIgnoreCase);

    public bool IsUsedByOtherUser(string currentUser, string currentMachine) =>
        Usages.Any(u => !Matches(u, currentUser, currentMachine));

    public bool IsUsedByCurrentUser(string currentUser, string currentMachine) =>
        Usages.Any(u => Matches(u, currentUser, currentMachine));

    public string OtherUsersSummary(string currentUser, string currentMachine) =>
        string.Join(", ", Usages.Where(u => !Matches(u, currentUser, currentMachine))
            .Select(u => u.FormatDisplay(currentUser))
            .Distinct(StringComparer.OrdinalIgnoreCase));

    public string UsedByStatusTag(string currentUser, string currentMachine)
    {
        if (Usages.Count == 0) return string.Empty;
        if (IsUsedByOtherUser(currentUser, currentMachine))
            return "Used: " + OtherUsersSummary(currentUser, currentMachine);
        return "Used (you)";
    }
}

public sealed class BrktFormFullRecord
{
    public long Id { get; set; }
    public string Rujukan { get; set; } = string.Empty;
    public int Versi { get; set; }
    public string SubmissionKind { get; set; } = string.Empty;
    public string AktivitiId { get; set; } = string.Empty;
    public string? ProjectId { get; set; }
    public string Team { get; set; } = string.Empty;
    public string Lokasi { get; set; } = string.Empty;
    public string JenisAduan { get; set; } = string.Empty;
    public DateTime? TarikhAduan { get; set; }
    public DateTime? TarikhKerja { get; set; }
    public string MasaTiba { get; set; } = string.Empty;
    public string MasaMulaKerja { get; set; } = string.Empty;
    public string MasaSiapKerja { get; set; } = string.Empty;
    public string NamaPengisi { get; set; } = string.Empty;
    public string Catatan { get; set; } = string.Empty;
    public string ParsedPayloadJson { get; set; } = "{}";
    public string RawText { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }
}

public sealed class BrktFormUsage
{
    public string UsedBy { get; set; } = string.Empty;
    public string MachineName { get; set; } = string.Empty;
    public DateTime UsedAt { get; set; }

    public string FormatDisplay(string currentUser) =>
        string.Equals(UsedBy, currentUser, StringComparison.OrdinalIgnoreCase) && !string.IsNullOrEmpty(MachineName)
            ? $"{UsedBy}@{MachineName}"
            : UsedBy;
}

public static class BrktFormRepository
{
#if DEBUG
    private const string TableName = "debug.brkt_form_submissions";
    private const string UsageTable = "debug.brkt_form_usage";
#else
    private const string TableName = "public.brkt_form_submissions";
    private const string UsageTable = "public.brkt_form_usage";
#endif

    private const string Columns =
        "id, rujukan, versi, aktiviti_id, project_id, team, lokasi, tarikh_kerja, " +
        "masa_tiba, masa_mula_kerja, masa_siap_kerja, nama_pengisi, created_at";

    private const string OrderBy =
        " ORDER BY tarikh_kerja DESC NULLS LAST, versi DESC, created_at DESC LIMIT @limit";

    public static string? LastError { get; private set; }

    private static NpgsqlConnection OpenConnection()
    {
        var conn = new NpgsqlConnection(PostgreSqlService.DefaultConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    public static List<BrktFormRecord> LoadSubmissions(string? projectCode = null, int limit = 20)
    {
        LastError = null;
        try
        {
            using var conn = OpenConnection();

            if (!string.IsNullOrWhiteSpace(projectCode))
            {
                var filtered = Query(conn,
                    " AND (UPPER(TRIM(COALESCE(project_id, ''))) = UPPER(TRIM(@code)) " +
                    "OR UPPER(TRIM(aktiviti_id)) = UPPER(TRIM(@code)))",
                    projectCode, limit);
                if (filtered.Count > 0) { AttachUsages(conn, filtered); return filtered; }
            }

            var all = Query(conn, string.Empty, null, limit);
            AttachUsages(conn, all);
            return all;
        }
        catch (Exception ex)
        {
            LastError = ex.Message;
            Logger.LogException("BrktFormRepository.LoadSubmissions", ex);
            return new List<BrktFormRecord>();
        }
    }

    public static BrktFormFullRecord? LoadFullSubmission(long id)
    {
        LastError = null;
        try
        {
            using var conn = OpenConnection();
            using var cmd = new NpgsqlCommand(
                "SELECT id, rujukan, versi, submission_kind, aktiviti_id, project_id, team, lokasi, jenis_aduan, " +
                "tarikh_aduan, tarikh_kerja, masa_tiba, masa_mula_kerja, masa_siap_kerja, nama_pengisi, catatan, " +
                $"parsed_payload::text, raw_text, created_at FROM {TableName} WHERE id = @id", conn);
            cmd.Parameters.AddWithValue("id", id);
            using var r = cmd.ExecuteReader();
            if (!r.Read()) { LastError = "BRKT submission not found."; return null; }
            var json = Str(r, 16);
            return new BrktFormFullRecord
            {
                Id = r.GetInt64(0),
                Rujukan = Str(r, 1),
                Versi = r.IsDBNull(2) ? 0 : Convert.ToInt32(r.GetValue(2)),
                SubmissionKind = Str(r, 3),
                AktivitiId = Str(r, 4),
                ProjectId = r.IsDBNull(5) ? null : r.GetValue(5).ToString(),
                Team = Str(r, 6),
                Lokasi = Str(r, 7),
                JenisAduan = Str(r, 8),
                TarikhAduan = r.IsDBNull(9) ? null : Convert.ToDateTime(r.GetValue(9)),
                TarikhKerja = r.IsDBNull(10) ? null : Convert.ToDateTime(r.GetValue(10)),
                MasaTiba = Str(r, 11),
                MasaMulaKerja = Str(r, 12),
                MasaSiapKerja = Str(r, 13),
                NamaPengisi = Str(r, 14),
                Catatan = Str(r, 15),
                ParsedPayloadJson = string.IsNullOrWhiteSpace(json) ? "{}" : json,
                RawText = Str(r, 17),
                CreatedAt = r.IsDBNull(18) ? default : Convert.ToDateTime(r.GetValue(18))
            };
        }
        catch (Exception ex)
        {
            LastError = ex.Message;
            Logger.LogException("BrktFormRepository.LoadFullSubmission", ex);
            return null;
        }
    }

    private static List<BrktFormRecord> Query(NpgsqlConnection conn, string extraWhere, string? code, int limit)
    {
        var list = new List<BrktFormRecord>();
        using var cmd = new NpgsqlCommand(
            $"SELECT {Columns} FROM {TableName} WHERE submission_kind = 'form'{extraWhere}{OrderBy}", conn);
        cmd.Parameters.AddWithValue("limit", limit);
        if (code != null) cmd.Parameters.AddWithValue("code", code);

        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            list.Add(new BrktFormRecord
            {
                Id = r.GetInt64(0),
                Rujukan = Str(r, 1),
                Versi = r.IsDBNull(2) ? 0 : Convert.ToInt32(r.GetValue(2)),
                AktivitiId = Str(r, 3),
                ProjectId = r.IsDBNull(4) ? null : r.GetValue(4).ToString(),
                Team = Str(r, 5),
                Lokasi = Str(r, 6),
                TarikhKerja = r.IsDBNull(7) ? null : Convert.ToDateTime(r.GetValue(7)),
                MasaTiba = Str(r, 8),
                MasaMulaKerja = Str(r, 9),
                MasaSiapKerja = Str(r, 10),
                NamaPengisi = Str(r, 11),
                CreatedAt = r.IsDBNull(12) ? default : Convert.ToDateTime(r.GetValue(12))
            });
        }
        return list;
    }

    private static void AttachUsages(NpgsqlConnection conn, List<BrktFormRecord> list)
    {
        if (list.Count == 0) return;
        try
        {
            var byId = list.ToDictionary(x => x.Id);
            using var cmd = new NpgsqlCommand(
                $"SELECT submission_id, used_by, machine_name, used_at FROM {UsageTable} " +
                "WHERE submission_id = ANY(@ids) ORDER BY used_at ASC", conn);
            cmd.Parameters.Add(new NpgsqlParameter("ids", NpgsqlTypes.NpgsqlDbType.Array | NpgsqlTypes.NpgsqlDbType.Bigint)
            {
                Value = list.Select(x => x.Id).ToArray()
            });
            using var r = cmd.ExecuteReader();
            while (r.Read())
            {
                if (!byId.TryGetValue(r.GetInt64(0), out var rec)) continue;
                rec.Usages.Add(new BrktFormUsage
                {
                    UsedBy = Str(r, 1),
                    MachineName = Str(r, 2),
                    UsedAt = r.IsDBNull(3) ? default : Convert.ToDateTime(r.GetValue(3))
                });
            }
        }
        catch (Exception ex)
        {
            Logger.Log($"BrktFormRepository.AttachUsages skipped: {ex.Message}");
        }
    }

    public static bool RecordUsage(long submissionId, string? usedBy = null, string? machineName = null)
    {
        try
        {
            usedBy ??= Environment.UserName;
            machineName ??= Environment.MachineName;
            using var conn = OpenConnection();
            using (var create = new NpgsqlCommand(
                $"CREATE TABLE IF NOT EXISTS {UsageTable} (" +
                "submission_id BIGINT NOT NULL, " +
                "used_by TEXT NOT NULL, " +
                "machine_name TEXT NOT NULL DEFAULT '', " +
                "used_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), " +
                "PRIMARY KEY (submission_id, used_by, machine_name));", conn))
            {
                create.ExecuteNonQuery();
            }
            using var cmd = new NpgsqlCommand(
                $"INSERT INTO {UsageTable} (submission_id, used_by, machine_name, used_at) " +
                "VALUES (@id, @user, @machine, NOW()) " +
                "ON CONFLICT (submission_id, used_by, machine_name) DO UPDATE SET used_at = NOW();", conn);
            cmd.Parameters.AddWithValue("id", submissionId);
            cmd.Parameters.AddWithValue("user", usedBy);
            cmd.Parameters.AddWithValue("machine", machineName);
            cmd.ExecuteNonQuery();
            return true;
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormRepository.RecordUsage", ex);
            return false;
        }
    }

    public static bool SaveSubmission(string rawText, out BrktFormRecord? record, out bool duplicate, out string error)
    {
        record = null;
        duplicate = false;
        error = string.Empty;

        var (p, perr) = BrktTextParser.Parse(rawText);
        if (p == null) { error = perr ?? "Invalid form."; return false; }

        try
        {
            using var conn = OpenConnection();
            long id;
            using (var cmd = new NpgsqlCommand(
                $"INSERT INTO {TableName} (rujukan, versi, submission_kind, aktiviti_id, project_id, team, lokasi, " +
                "jenis_aduan, tarikh_aduan, tarikh_kerja, masa_tiba, masa_mula_kerja, masa_siap_kerja, nama_pengisi, " +
                "catatan, parsed_payload, raw_text, submitted_by_staff_id, submitted_by_telegram_id) VALUES " +
                "(@rujukan, @versi, @kind, @aktiviti_id, NULL, @team, @lokasi, @jenis_aduan, @tarikh_aduan, @tarikh_kerja, " +
                "@masa_tiba, @masa_mula, @masa_siap, @nama_pengisi, @catatan, @parsed_payload::jsonb, @raw_text, @staff_id, 0) " +
                "ON CONFLICT (rujukan, versi, submission_kind) DO NOTHING RETURNING id", conn))
            {
                cmd.Parameters.AddWithValue("rujukan", p.Rujukan);
                cmd.Parameters.AddWithValue("versi", p.Versi);
                cmd.Parameters.AddWithValue("kind", p.SubmissionKind);
                cmd.Parameters.AddWithValue("aktiviti_id", p.AktivitiId);
                cmd.Parameters.AddWithValue("team", p.Team);
                cmd.Parameters.AddWithValue("lokasi", p.Lokasi);
                cmd.Parameters.AddWithValue("jenis_aduan", p.JenisAduan);
                cmd.Parameters.Add(new NpgsqlParameter("tarikh_aduan", NpgsqlTypes.NpgsqlDbType.Date) { Value = (object?)p.TarikhAduan ?? DBNull.Value });
                cmd.Parameters.Add(new NpgsqlParameter("tarikh_kerja", NpgsqlTypes.NpgsqlDbType.Date) { Value = (object?)p.TarikhKerja ?? DBNull.Value });
                cmd.Parameters.AddWithValue("masa_tiba", p.MasaTiba);
                cmd.Parameters.AddWithValue("masa_mula", p.MasaMulaKerja);
                cmd.Parameters.AddWithValue("masa_siap", p.MasaSiapKerja);
                cmd.Parameters.AddWithValue("nama_pengisi", p.NamaPengisi);
                cmd.Parameters.AddWithValue("catatan", p.Catatan);
                cmd.Parameters.AddWithValue("parsed_payload", p.ParsedPayloadJson);
                cmd.Parameters.AddWithValue("raw_text", p.RawText);
                cmd.Parameters.AddWithValue("staff_id", Environment.UserName);
                var o = cmd.ExecuteScalar();
                id = o == null || o is DBNull ? 0 : Convert.ToInt64(o);
            }

            if (id == 0)
            {
                duplicate = true;
                using var sel = new NpgsqlCommand(
                    $"SELECT id FROM {TableName} WHERE rujukan = @rujukan AND versi = @versi AND submission_kind = @kind", conn);
                sel.Parameters.AddWithValue("rujukan", p.Rujukan);
                sel.Parameters.AddWithValue("versi", p.Versi);
                sel.Parameters.AddWithValue("kind", p.SubmissionKind);
                var o = sel.ExecuteScalar();
                id = o == null || o is DBNull ? 0 : Convert.ToInt64(o);
            }

            record = new BrktFormRecord
            {
                Id = id,
                Rujukan = p.Rujukan,
                Versi = p.Versi,
                AktivitiId = p.AktivitiId,
                Team = p.Team,
                Lokasi = p.Lokasi,
                TarikhKerja = p.TarikhKerja,
                MasaTiba = p.MasaTiba,
                MasaMulaKerja = p.MasaMulaKerja,
                MasaSiapKerja = p.MasaSiapKerja,
                NamaPengisi = p.NamaPengisi,
                CreatedAt = DateTime.Now
            };
            SavedKind = p.SubmissionKind;
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            Logger.LogException("BrktFormRepository.SaveSubmission", ex);
            return false;
        }
    }

    /// <summary>Submission kind ("form"/"cancel") of the last successful SaveSubmission.</summary>
    public static string SavedKind { get; private set; } = "form";

    private static string Str(NpgsqlDataReader r, int i) =>
        r.IsDBNull(i) ? string.Empty : Convert.ToString(r.GetValue(i)) ?? string.Empty;
}
