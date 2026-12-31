namespace SKSB_App.Core.Planning;

using System;
using System.Collections.Generic;
using System.Linq;
using SKSB_App.Core.Types;

/// <summary>
/// Deterministic, dependency-free capacity forecast: supply vs committed demand
/// vs a rolling Daily Urgent-Job Buffer. No Excel / COM / WinForms / DB access.
/// </summary>
public static class CapacityPredictor
{
    private const int DefaultRollingWindowDays = 60;
    private const decimal DefaultBufferPct = 0m;
    private const decimal DefaultMaxUtilisationPct = 85m;

    private sealed record EffectiveSetting(int WindowDays, decimal BufferPct, decimal? ManualOverride, decimal MaxUtilisation);

    /// <summary>Builds the per-day, per-resource forecast.</summary>
    public static CapacityForecastSummary Predict(CapacityPredictionInput input)
    {
        ArgumentNullException.ThrowIfNull(input);
        if (input.HorizonDays < 1)
            throw new ArgumentOutOfRangeException(nameof(input), "HorizonDays must be >= 1.");

        var start = input.StartDate;
        var end = start.AddDays(input.HorizonDays - 1);
        var asOf = input.HistoricalAsOfDate ?? start.AddDays(-1);

        var holidays = new HashSet<DateOnly>((input.PublicHolidays ?? Array.Empty<PublicHolidayRecord>()).Select(h => h.HolidayDate));
        var nonWorkingDow = input.NonWorkingDaysOfWeek;
        bool IsNonWorkingDow(DateOnly d) => nonWorkingDow != null && nonWorkingDow.Contains(d.DayOfWeek);
        bool IsWorking(DateOnly d) => !holidays.Contains(d) && !IsNonWorkingDow(d);

        var workers = input.Workers ?? Array.Empty<WorkerCapacityProfile>();
        var vehicles = input.Vehicles ?? Array.Empty<VehicleCapacityProfile>();
        var allocations = input.CommittedAllocations ?? Array.Empty<PlanResourceAllocationRecord>();
        var settings = input.CapacitySettings ?? Array.Empty<PlanCapacitySettingRecord>();

        // ---- Workers: dedupe by StaffID, skills per worker ----
        var workerById = new Dictionary<long, WorkerCapacityProfile>();
        foreach (var w in workers)
            if (w != null && w.StaffID > 0 && !workerById.ContainsKey(w.StaffID)) workerById[w.StaffID] = w;

        var workerSkills = new Dictionary<long, List<string>>();
        foreach (var w in workerById.Values) workerSkills[w.StaffID] = GetSkills(w);

        var activeWorkerIds = workerById.Values.Where(w => w.IsActive).Select(w => w.StaffID).ToHashSet();

        // ---- Vehicles: dedupe by plate ----
        var vehicleByPlate = new Dictionary<string, VehicleCapacityProfile>(StringComparer.OrdinalIgnoreCase);
        var plateToType = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // all vehicles (historical lookup)
        foreach (var v in vehicles)
        {
            if (v == null) continue;
            if (string.IsNullOrWhiteSpace(v.VehiclePlate) || string.IsNullOrWhiteSpace(v.VehicleType)) continue;
            var plate = v.VehiclePlate.Trim().ToUpperInvariant();
            plateToType.TryAdd(plate, v.VehicleType.Trim());
            if (v.IsAvailable && !vehicleByPlate.ContainsKey(plate)) vehicleByPlate[plate] = v;
        }

        // ---- Tracked keys (canonical casing preserved, first seen wins) ----
        var skillKeys = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (input.TrackedSkills != null)
        {
            foreach (var s in input.TrackedSkills) AddKey(skillKeys, s);
        }
        else
        {
            foreach (var id in activeWorkerIds)
                foreach (var s in workerSkills[id]) AddKey(skillKeys, s);
            foreach (var a in allocations.Where(a => a.ResourceType == PlanResourceType.Skill)) AddKey(skillKeys, a.ResourceKey);
            foreach (var c in settings.Where(c => c.ResourceType == PlanCapacityScope.Skill)) AddKey(skillKeys, c.ResourceKey);
        }

        var vehicleKeys = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (input.TrackedVehicleTypes != null)
        {
            foreach (var t in input.TrackedVehicleTypes) AddKey(vehicleKeys, t);
        }
        else
        {
            foreach (var v in vehicleByPlate.Values) AddKey(vehicleKeys, v.VehicleType);
            foreach (var a in allocations.Where(a => a.ResourceType == PlanResourceType.Vehicle)) AddKey(vehicleKeys, a.ResourceKey);
            foreach (var c in settings.Where(c => c.ResourceType == PlanCapacityScope.Vehicle)) AddKey(vehicleKeys, c.ResourceKey);
        }

        // ---- Supply ----
        var skillMembers = skillKeys.Keys.ToDictionary(k => k, _ => new HashSet<long>(), StringComparer.OrdinalIgnoreCase);
        foreach (var id in activeWorkerIds)
            foreach (var s in workerSkills[id])
                if (skillMembers.TryGetValue(s, out var set)) set.Add(id);

        var vehicleSupply = vehicleKeys.Keys.ToDictionary(k => k, _ => 0, StringComparer.OrdinalIgnoreCase);
        foreach (var v in vehicleByPlate.Values)
        {
            var t = v.VehicleType.Trim();
            if (vehicleSupply.ContainsKey(t)) vehicleSupply[t]++;
        }

        // ---- Leaves: dedupe (StaffID, date) ----
        var leavesByDate = new Dictionary<DateOnly, Dictionary<long, decimal>>();
        foreach (var l in input.Leaves ?? Array.Empty<StaffLeaveEntry>())
        {
            if (l == null || l.LeaveDate < start || l.LeaveDate > end) continue;
            if (!leavesByDate.TryGetValue(l.LeaveDate, out var set)) leavesByDate[l.LeaveDate] = set = new Dictionary<long, decimal>();
            set.TryGetValue(l.StaffID, out var cur);
            set[l.StaffID] = Math.Min(1m, cur + Math.Max(0m, l.LeaveDay));
        }

        // ---- Demand ----
        var demand = new Dictionary<(DateOnly, PlanResourceType, string), (decimal Hard, decimal Soft)>();
        foreach (var a in allocations)
        {
            if (a == null || (a.ResourceType != PlanResourceType.Skill && a.ResourceType != PlanResourceType.Vehicle)) continue;
            if (a.AllocationDate < start || a.AllocationDate > end) continue;
            var map = a.ResourceType == PlanResourceType.Skill ? skillKeys : vehicleKeys;
            var key = (a.ResourceKey ?? "").Trim();
            if (!map.TryGetValue(key, out var canon)) continue;
            var k = (a.AllocationDate, a.ResourceType, canon.ToUpperInvariant());
            demand.TryGetValue(k, out var cur);
            demand[k] = a.ReservationMode == PlanReservationMode.Hard
                ? (cur.Hard + a.Quantity, cur.Soft)
                : (cur.Hard, cur.Soft + a.Quantity);
        }

        // ---- Historical usage per working date: (type, key) -> distinct tokens ----
        var workerByName = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        foreach (var w in workerById.Values)
            if (!string.IsNullOrWhiteSpace(w.StaffName)) workerByName.TryAdd(w.StaffName.Trim(), w.StaffID);

        var skillUsage = new Dictionary<DateOnly, Dictionary<string, HashSet<string>>>();
        var vehicleUsage = new Dictionary<DateOnly, Dictionary<string, HashSet<string>>>();
        foreach (var s in input.HistoricalSchedules ?? Array.Empty<DailyProjectSchedule>())
        {
            if (s == null) continue;
            var d = s.DailyScheduleDate;
            if (d > asOf || !IsWorking(d)) continue;

            foreach (var raw in s.Workers ?? new List<string>())
            {
                var token = (raw ?? "").Trim();
                if (token.Length == 0) continue;
                long resolvedId = 0;
                if (long.TryParse(token, out var id) && workerById.ContainsKey(id)) resolvedId = id;
                else if (workerByName.TryGetValue(token, out var nid)) resolvedId = nid;

                if (resolvedId > 0)
                {
                    var attributed = AttributedSkill(workerById[resolvedId], skillKeys);
                    if (attributed != null) Add(skillUsage, d, attributed, $"#{resolvedId}");
                }
                else if (skillKeys.TryGetValue(token, out var direct))
                {
                    Add(skillUsage, d, direct, token.ToUpperInvariant());
                }
            }

            foreach (var raw in s.Vehicles ?? new List<string>())
            {
                var token = (raw ?? "").Trim().ToUpperInvariant();
                if (token.Length == 0) continue;
                string? type = null;
                if (plateToType.TryGetValue(token, out var pt)) type = pt;
                else if (vehicleKeys.TryGetValue(token, out var direct)) type = direct;
                if (type == null || !vehicleKeys.TryGetValue(type, out var canon)) continue;
                Add(vehicleUsage, d, canon, token);
            }
        }

        // ---- Per resource computation ----
        var points = new List<DailyResourceCapacityPoint>();
        var rollingByResource = new Dictionary<string, decimal>();
        var holidaysInHorizon = holidays.Count(h => h >= start && h <= end);

        void Process(PlanResourceType type, string key, Func<DateOnly, (decimal Total, decimal Leave)> supply,
            Dictionary<DateOnly, Dictionary<string, HashSet<string>>> usage)
        {
            var setting = ResolveSetting(settings, type == PlanResourceType.Skill ? PlanCapacityScope.Skill : PlanCapacityScope.Vehicle, key);

            var windowStart = asOf.AddDays(-(setting.WindowDays - 1));
            int divisor = 0;
            decimal numerator = 0m;
            for (var d = windowStart; d <= asOf; d = d.AddDays(1))
            {
                if (!IsWorking(d)) continue;
                divisor++;
                if (usage.TryGetValue(d, out var byKey) && byKey.TryGetValue(key, out var tokens)) numerator += tokens.Count;
            }
            var rolling = divisor == 0 ? 0m : Math.Round(numerator / divisor, 2, MidpointRounding.AwayFromZero);
            rollingByResource[$"{type}:{key}"] = rolling;

            for (var d = start; d <= end; d = d.AddDays(1))
            {
                var isHoliday = holidays.Contains(d);
                var isNonWorking = IsNonWorkingDow(d);
                var off = isHoliday || isNonWorking;
                var (total, leave) = supply(d);
                var available = off ? 0m : Math.Max(0m, total - leave);

                demand.TryGetValue((d, type, key.ToUpperInvariant()), out var dem);

                decimal buffer = 0m;
                bool manual = setting.ManualOverride.HasValue;
                if (!off)
                {
                    buffer = manual
                        ? Math.Max(0m, setting.ManualOverride!.Value)
                        : Math.Max(0m, rolling * (1m + setting.BufferPct / 100m));
                    buffer = Math.Round(buffer, 2, MidpointRounding.AwayFromZero);
                }

                var totalUsed = dem.Hard + buffer;
                decimal util = available == 0m
                    ? (totalUsed > 0m ? 100m : 0m)
                    : Math.Round(totalUsed / available * 100m, 2, MidpointRounding.AwayFromZero);
                var net = available - dem.Hard - buffer;

                points.Add(new DailyResourceCapacityPoint
                {
                    Date = d,
                    ResourceType = type,
                    ResourceKey = key,
                    IsPublicHoliday = isHoliday,
                    IsNonWorkingDay = isNonWorking,
                    TotalSupply = total,
                    LeaveCount = leave,
                    AvailableSupply = available,
                    CommittedHardDemand = dem.Hard,
                    CommittedSoftDemand = dem.Soft,
                    RollingUrgentJobBuffer = rolling,
                    UrgentJobBuffer = buffer,
                    UsedManualBufferOverride = manual && !off,
                    NetAvailable = net,
                    ProjectedNetAvailable = available - dem.Hard - dem.Soft - buffer,
                    UtilisationPct = util,
                    MaxUtilisationPct = setting.MaxUtilisation,
                    IsOverCapacity = net < 0m || util > setting.MaxUtilisation
                });
            }
        }

        foreach (var key in skillKeys.Values)
        {
            var members = skillMembers[key];
            Process(PlanResourceType.Skill, key, d =>
            {
                decimal leave = 0m;
                if (leavesByDate.TryGetValue(d, out var set))
                    foreach (var id in members) if (set.TryGetValue(id, out var ld)) leave += ld;
                return (members.Count, leave);
            }, skillUsage);
        }

        foreach (var key in vehicleKeys.Values)
        {
            var total = vehicleSupply[key];
            Process(PlanResourceType.Vehicle, key, _ => (total, 0m), vehicleUsage);
        }

        var ordered = points
            .OrderBy(p => p.Date)
            .ThenBy(p => p.ResourceType)
            .ThenBy(p => p.ResourceKey, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return new CapacityForecastSummary
        {
            StartDate = start,
            EndDate = end,
            HorizonDays = input.HorizonDays,
            Points = ordered,
            RollingBufferByResource = rollingByResource,
            OverCapacityPointCount = ordered.Count(p => p.IsOverCapacity),
            PublicHolidayCount = holidaysInHorizon
        };
    }

    // ===========================================================================
    // Helpers
    // ===========================================================================

    private static void AddKey(Dictionary<string, string> map, string? raw)
    {
        var k = raw?.Trim();
        if (!string.IsNullOrEmpty(k)) map.TryAdd(k, k);
    }

    private static List<string> GetSkills(WorkerCapacityProfile w)
    {
        var blocked = new HashSet<string>(
            (w.BlacklistedSkills ?? Array.Empty<string>()).Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()),
            StringComparer.OrdinalIgnoreCase);
        var result = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var all = new[] { w.PrimarySkill }
            .Concat(w.LicensedSkills ?? Array.Empty<string>())
            .Concat(w.OtherSkills ?? Array.Empty<string>());
        foreach (var raw in all)
        {
            var s = raw?.Trim();
            if (string.IsNullOrEmpty(s) || blocked.Contains(s) || !seen.Add(s)) continue;
            result.Add(s);
        }
        return result;
    }

    private static string? AttributedSkill(WorkerCapacityProfile w, Dictionary<string, string> skillKeys)
    {
        // GetSkills excludes blacklisted and orders Primary, Licensed, Other.
        foreach (var s in GetSkills(w))
            if (skillKeys.TryGetValue(s, out var canon)) return canon;
        return null;
    }

    private static void Add(Dictionary<DateOnly, Dictionary<string, HashSet<string>>> usage, DateOnly d, string key, string token)
    {
        if (!usage.TryGetValue(d, out var byKey))
            usage[d] = byKey = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        if (!byKey.TryGetValue(key, out var set))
            byKey[key] = set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        set.Add(token);
    }

    private static EffectiveSetting ResolveSetting(IReadOnlyList<PlanCapacitySettingRecord> settings, PlanCapacityScope scope, string key)
    {
        var exact = settings.FirstOrDefault(s => s != null && s.ResourceType == scope
            && string.Equals((s.ResourceKey ?? "").Trim(), key, StringComparison.OrdinalIgnoreCase));
        var global = settings.FirstOrDefault(s => s != null && s.ResourceType == PlanCapacityScope.Global
            && string.Equals((s.ResourceKey ?? "").Trim(), "DEFAULT", StringComparison.OrdinalIgnoreCase))
            ?? settings.FirstOrDefault(s => s != null && s.ResourceType == PlanCapacityScope.Global);
        var chosen = exact ?? global;
        if (chosen == null) return new EffectiveSetting(DefaultRollingWindowDays, DefaultBufferPct, null, DefaultMaxUtilisationPct);
        return new EffectiveSetting(Math.Max(1, chosen.RollingWindowDays), chosen.UrgentJobBufferPct, exact?.ManualBufferOverride, chosen.MaxUtilisationPct);
    }
}
