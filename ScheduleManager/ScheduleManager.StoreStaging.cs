namespace SKSB_App.ScheduleManager;

using System.Text.Json;
using SKSB_App.Core.Types;

/// <summary>Store staging (STOR PJ / STOR KLANG) constants and resolution helpers.</summary>
internal static class StoreStaging
{
    internal const string StorPjProjectId = "DISPATCH:STOR PJ";
    internal const string StorKlangProjectId = "DISPATCH:STOR KLANG";
    internal const string HomeStoreAuto = "Auto";
    internal const string HomeStorePj = "STOR PJ";
    internal const string HomeStoreKlang = "STOR KLANG";
    internal static readonly string[] HomeStoreOptions = { HomeStoreAuto, HomeStorePj, HomeStoreKlang };

    internal static bool IsStoreStagingSlot(string? projectId)
    {
        string t = (projectId ?? string.Empty).Trim();
        return t.Equals(StorPjProjectId, StringComparison.OrdinalIgnoreCase)
            || t.Equals(StorKlangProjectId, StringComparison.OrdinalIgnoreCase);
    }

    internal static string NormalizeHomeStore(string? raw)
    {
        string t = (raw ?? string.Empty).Trim();
        if (t.Equals(HomeStorePj, StringComparison.OrdinalIgnoreCase)) return HomeStorePj;
        if (t.Equals(HomeStoreKlang, StringComparison.OrdinalIgnoreCase)) return HomeStoreKlang;
        return HomeStoreAuto;
    }

    internal static string FormatStoreLabel(string projectId) =>
        string.Equals((projectId ?? string.Empty).Trim(), StorKlangProjectId, StringComparison.OrdinalIgnoreCase)
            ? HomeStoreKlang : HomeStorePj;

    internal static string? DetectStoreFromCheckIn(AttendanceEntry entry)
    {
        if (entry.Source == AttendanceSource.Thumbprint) return StorPjProjectId;

        if (!string.IsNullOrWhiteSpace(entry.ProofMetadataJson))
        {
            try
            {
                using var doc = JsonDocument.Parse(entry.ProofMetadataJson);
                if (doc.RootElement.ValueKind == JsonValueKind.Object)
                {
                    foreach (var prop in doc.RootElement.EnumerateObject())
                    {
                        if (!prop.Name.Equals("site_name", StringComparison.OrdinalIgnoreCase)
                            && !prop.Name.Equals("siteName", StringComparison.OrdinalIgnoreCase)) continue;
                        if (prop.Value.ValueKind != JsonValueKind.String) continue;
                        string site = (prop.Value.GetString() ?? string.Empty).ToUpperInvariant();
                        if (site.Contains("KLANG")) return StorKlangProjectId;
                        if (site.Contains("PJ")) return StorPjProjectId;
                    }
                }
            }
            catch (JsonException) { /* malformed proof metadata: ignore */ }
        }

        if (IsStoreStagingSlot(entry.ProjectID))
            return FormatStoreLabel(entry.ProjectID) == HomeStoreKlang ? StorKlangProjectId : StorPjProjectId;
        return null;
    }

    /// <summary>Tier 1: today's approved CheckIn → Tier 2: manual Home Store → Tier 3: 30-day prediction → STOR PJ.</summary>
    internal static string ResolveStagingStore(long staffId, DateOnly date, IReadOnlyList<AttendanceEntry>? dayEntries,
        IReadOnlyDictionary<long, WorkerPreference>? prefsById)
    {
        if (dayEntries != null)
        {
            foreach (var e in dayEntries)
            {
                if (e.StaffID != staffId || e.EntryType != AttendanceEntryType.CheckIn || e.ReviewStatus != ReviewStatus.Approved) continue;
                if (e.Date != date) continue;
                string? store = DetectStoreFromCheckIn(e);
                if (store != null) return store;
            }
        }

        if (prefsById != null && prefsById.TryGetValue(staffId, out var pref))
        {
            string home = NormalizeHomeStore(pref.HomeStore);
            if (home == HomeStorePj) return StorPjProjectId;
            if (home == HomeStoreKlang) return StorKlangProjectId;
        }

        if (Roster.PredictedHomeStores.TryGetValue(staffId, out var predicted)) return predicted;
        return StorPjProjectId;
    }
}
