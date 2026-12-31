namespace SKSB_App.Core.Integration.Database;

using SKSB_App.Core.Planning;
using SKSB_App.Core.Types;

public static partial class ServerDispatcher
{
    // =========================================================================
    // PROJECT PLANNER: READ-ONLY CAPACITY HEATMAP LOADERS
    // =========================================================================

    /// <summary>Loads every input needed by <see cref="CapacityPredictor"/> (read-only; no writes).</summary>
    public static CapacityPredictionInput LoadCapacityPredictionInput(DateOnly startDate, int horizonDays = 90, IReadOnlySet<DayOfWeek>? nonWorkingDaysOfWeek = null)
    {
        if (horizonDays < 1) throw new ArgumentOutOfRangeException(nameof(horizonDays), "horizonDays must be >= 1.");
        ServerEnvironment.GuardConnection();

        static IDictionary<string, object?> Row(object r) => (IDictionary<string, object?>)r;
        static object? Get(IDictionary<string, object?> r, string k) => r.TryGetValue(k, out var v) && v is not DBNull ? v : null;
        static string Str(IDictionary<string, object?> r, string k) => Convert.ToString(Get(r, k)) ?? "";
        static long Lng(IDictionary<string, object?> r, string k) => Get(r, k) is { } v ? Convert.ToInt64(v) : 0L;
        static decimal Dec(IDictionary<string, object?> r, string k, decimal fallback = 0m) => Get(r, k) is { } v ? Convert.ToDecimal(v) : fallback;
        static string[] Arr(IDictionary<string, object?> r, string k) => Get(r, k) as string[] ?? Array.Empty<string>();
        static DateOnly? ToDateOnly(object? val) => val switch
        {
            DateOnly d => d,
            DateTime dt => DateOnly.FromDateTime(dt),
            _ => null
        };
        static DateTime Dt(DateOnly d) => d.ToDateTime(TimeOnly.MinValue);

        // 1. Capacity settings
        var settings = new List<PlanCapacitySettingRecord>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT setting_id, resource_type, resource_key, rolling_window_days, urgent_job_buffer_pct,
                   manual_buffer_override, max_utilisation_pct, impact_weights_json, notes
            FROM public.plan_capacity_settings;"))
        {
            var r = Row(o);
            if (!Enum.TryParse<PlanCapacityScope>(Str(r, "resource_type"), ignoreCase: true, out var scope)) continue;
            settings.Add(new PlanCapacitySettingRecord
            {
                SettingId = Lng(r, "setting_id"),
                ResourceType = scope,
                ResourceKey = Str(r, "resource_key").Trim(),
                RollingWindowDays = Get(r, "rolling_window_days") is { } w ? Convert.ToInt32(w) : 60,
                UrgentJobBufferPct = Dec(r, "urgent_job_buffer_pct"),
                ManualBufferOverride = Get(r, "manual_buffer_override") is { } m ? Convert.ToDecimal(m) : null,
                MaxUtilisationPct = Dec(r, "max_utilisation_pct", 85m),
                ImpactWeightsJson = Str(r, "impact_weights_json") is { Length: > 0 } j ? j : "{}",
                Notes = Str(r, "notes")
            });
        }

        int maxWindowDays = Math.Max(60, settings.Count == 0 ? 60 : settings.Max(s => Math.Max(1, s.RollingWindowDays)));
        var histEnd = startDate.AddDays(-1);
        var histStart = histEnd.AddDays(-(maxWindowDays - 1));
        var endDate = startDate.AddDays(horizonDays - 1);

        // 2. Workers
        var workers = new List<WorkerCapacityProfile>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT s.staff_id, s.staff_name, wp.primary_skill, wp.other_skills, wp.blacklisted_skills
            FROM public.staff_master s
            LEFT JOIN public.worker_preferences wp ON wp.staff_id = s.staff_id
            WHERE s.resign_date IS NULL AND COALESCE(s.contract_status, 'Active') = 'Active' AND (COALESCE(s.department, '') ILIKE 'Worker' OR wp.staff_id IS NOT NULL);"))
        {
            var r = Row(o);
            workers.Add(new WorkerCapacityProfile
            {
                StaffID = Lng(r, "staff_id"),
                StaffName = Str(r, "staff_name"),
                PrimarySkill = Str(r, "primary_skill"),
                LicensedSkills = Array.Empty<string>(),
                OtherSkills = Arr(r, "other_skills"),
                BlacklistedSkills = Arr(r, "blacklisted_skills"),
                IsActive = true
            });
        }

        // 3. Vehicles
        var vehicles = new List<VehicleCapacityProfile>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT vehicle_plate, vehicle_type, status
            FROM public.vehicle_master
            WHERE COALESCE(TRIM(vehicle_plate), '') <> '' AND COALESCE(TRIM(vehicle_type), '') <> ''
              AND NOT LOWER(TRIM(vehicle_type)) = 'none';"))
        {
            var r = Row(o);
            vehicles.Add(new VehicleCapacityProfile
            {
                VehiclePlate = Str(r, "vehicle_plate").Trim().ToUpperInvariant(),
                VehicleType = Str(r, "vehicle_type").Trim(),
                IsAvailable = string.Equals(Str(r, "status").Trim(), "Active", StringComparison.OrdinalIgnoreCase)
            });
        }

        // 4. Approved leaves (multi-day ranges expanded & clamped)
        var leaves = new List<StaffLeaveEntry>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT staff_id, leave_date, leave_end_date, leave_type, leave_day, description
            FROM public.staff_leaves
            WHERE status = 'Approved' AND leave_date <= @EndDate AND COALESCE(leave_end_date, leave_date) >= @StartDate;",
            new { StartDate = Dt(startDate), EndDate = Dt(endDate) }))
        {
            var r = Row(o);
            var from = ToDateOnly(Get(r, "leave_date"));
            if (from == null) continue;
            var to = ToDateOnly(Get(r, "leave_end_date")) ?? from.Value;
            var d0 = from.Value < startDate ? startDate : from.Value;
            var d1 = to > endDate ? endDate : to;
            for (var d = d0; d <= d1; d = d.AddDays(1))
                leaves.Add(new StaffLeaveEntry
                {
                    StaffID = Lng(r, "staff_id"),
                    LeaveDate = d,
                    LeaveType = Str(r, "leave_type"),
                    LeaveDay = Dec(r, "leave_day", 1m),
                    Description = Str(r, "description")
                });
        }

        // 5. Public holidays
        var holidays = new List<PublicHolidayRecord>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT holiday_date, description FROM public.public_holidays
            WHERE holiday_date BETWEEN @HistStart AND @EndDate;",
            new { HistStart = Dt(histStart), EndDate = Dt(endDate) }))
        {
            var r = Row(o);
            if (ToDateOnly(Get(r, "holiday_date")) is { } hd)
                holidays.Add(new PublicHolidayRecord { HolidayDate = hd, Description = Str(r, "description") });
        }

        // 6. Historical schedules
        var schedules = new List<DailyProjectSchedule>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT schedule_date, shift, project_id, workers, vehicles
            FROM public.daily_project_schedules
            WHERE schedule_date BETWEEN @HistStart AND @HistEnd;",
            new { HistStart = Dt(histStart), HistEnd = Dt(histEnd) }))
        {
            var r = Row(o);
            if (ToDateOnly(Get(r, "schedule_date")) is not { } sd) continue;
            schedules.Add(new DailyProjectSchedule
            {
                DailyScheduleDate = sd,
                Shift = Enum.TryParse<Shifts>(Str(r, "shift"), ignoreCase: true, out var sh) ? sh : Shifts.Morning,
                ProjectID = Str(r, "project_id"),
                Workers = Arr(r, "workers").ToList(),
                Vehicles = Arr(r, "vehicles").ToList()
            });
        }

        // 7. Committed allocations
        var allocations = new List<PlanResourceAllocationRecord>();
        foreach (var o in Db.Query<dynamic>(@"
            SELECT allocation_id, plan_id, scenario_id, phase_id, allocation_date, resource_type, resource_key, quantity, reservation_mode
            FROM public.plan_resource_allocations
            WHERE allocation_date BETWEEN @StartDate AND @EndDate AND resource_type IN ('Skill', 'Vehicle');",
            new { StartDate = Dt(startDate), EndDate = Dt(endDate) }))
        {
            var r = Row(o);
            if (ToDateOnly(Get(r, "allocation_date")) is not { } ad) continue;
            if (!Enum.TryParse<PlanResourceType>(Str(r, "resource_type"), ignoreCase: true, out var rt)) continue;
            allocations.Add(new PlanResourceAllocationRecord
            {
                AllocationId = Lng(r, "allocation_id"),
                PlanId = Lng(r, "plan_id"),
                ScenarioId = Get(r, "scenario_id") is { } sid ? Convert.ToInt64(sid) : null,
                PhaseId = Get(r, "phase_id") is { } pid ? Convert.ToInt64(pid) : null,
                AllocationDate = ad,
                ResourceType = rt,
                ResourceKey = Str(r, "resource_key").Trim(),
                Quantity = Dec(r, "quantity", 1m),
                ReservationMode = Enum.TryParse<PlanReservationMode>(Str(r, "reservation_mode"), ignoreCase: true, out var rm) ? rm : PlanReservationMode.Soft
            });
        }

        return new CapacityPredictionInput
        {
            StartDate = startDate,
            HorizonDays = horizonDays,
            Workers = workers,
            Vehicles = vehicles,
            Leaves = leaves,
            PublicHolidays = holidays,
            HistoricalSchedules = schedules,
            CommittedAllocations = allocations,
            CapacitySettings = settings,
            HistoricalAsOfDate = histEnd,
            NonWorkingDaysOfWeek = nonWorkingDaysOfWeek
        };
    }

    /// <summary>Loads inputs and runs the deterministic <see cref="CapacityPredictor"/>.</summary>
    public static CapacityForecastSummary BuildCapacityForecast(DateOnly startDate, int horizonDays = 90, IReadOnlySet<DayOfWeek>? nonWorkingDaysOfWeek = null)
        => CapacityPredictor.Predict(LoadCapacityPredictionInput(startDate, horizonDays, nonWorkingDaysOfWeek));
}
