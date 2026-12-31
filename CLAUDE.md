# CLAUDE.md — SKSB_App Coding & Build Guardrails

Authoritative implementation rules for `SKSB_App` (`SKSB_App.slnx`).

## 1. Stack & Packages
- **Target:** `net8.0-windows`, C# 12 (`ImplicitUsings`, `Nullable`), WinForms (`PerMonitorV2` High-DPI in `Launcher`, `Portal`, and `Core` dialogs), `AnyCPU` (`win-x64` single-file for `Launcher`; `net8.0` `x86` COM helper `ZkBridge`).
- **Packages:** `ExcelDna.AddIn` `1.9.0`, `Dapper` `2.1.35`, `Npgsql` `8.0.3`, `FirebirdSql.Data.FirebirdClient` `10.3.1` (`Core`), `PdfPig` `0.1.16` (`VehicleManager`), `System.Text.Json`.

## 2. Build, Clean & Publish (PowerShell)
- **Shadow Copy (`Directory.Build.props`, `Portal.csproj`):** Debug runs from `%TEMP%\SKSB_Debug_Shadow`; `KillExistingExcelAndPortalOnBuild` runs only when `-p:KillOnBuild=true` is passed, so `dotnet build` is safe while Excel/Portal are open. Builds copy `*-AddIn*.xll` and `ZkBridge.exe` to `./AddIns/`; `Clean` wipes `./AddIns/` (`-c Release` also wipes non-`Data` files in `%LOCALAPPDATA%\SKSB_App`).
- **Commands:**
  - Single module: `dotnet build <Project>/<Project>.csproj -c Debug`
  - Full solution: `dotnet build SKSB_App.slnx -c Debug` (or `-c Release`)
  - Clean (Debug-safe): `dotnet clean SKSB_App.slnx -c Debug`
  - Publish: `powershell -NoProfile -ExecutionPolicy Bypass -File .\publish.ps1`
- **Verification & Token Hygiene:** No unit-test project; verify via `dotnet build` + DEBUG Ribbon (`ServerEnvironment.SimulateOffline`, `%LOCALAPPDATA%\SKSB_App\Data\SKSB_Runtime_Trace.log`, `ExitConflictDialog`). When searching localization, read `ui.en.json` / `tooltips.en.json` only unless editing all 5 locales (`en`, `ms`, `zh`, `id`, `ms-en`).

## 3. Code Conventions
- **Namespaces & Usings:** File-scoped namespace at line 1; `using` directives **inside** the namespace (rely on `ImplicitUsings` for baseline `System.*` namespaces).
- **File Naming & Sections:** `<DomainOrFolder>.<Component>.cs` (e.g. `StaffManager.Events.cs`, `SheetMapper.TableMapper.cs`); 3-line `// ===...` banners for major sections in large static classes.
- **Domain Modules (`SaveContract<T>`):** Each XLL module uses `Events.cs`, `RibbonController.cs`, `SheetMapper.cs`, and `ServerSyncCommands.cs` (`ScheduleManager.ServerSyncCommand.cs` in `ScheduleManager`) wired into `SaveEntry.Save` / `SaveEntry.InterceptClose`.
- **ReportGenerator (on-demand add-in):** No `SaveContract<T>` and no global `OPEN*` registration; launched via `ReportGeneratorLauncher` for editable Excel/report files. Ribbon labels come from `report.ribbon.*` keys (XML-escaped).
- **UI-Only Helper Columns:** Mark lookup-only display properties (e.g. `StaffName` on `OdometerLog`) with `[JsonIgnore]` so they bind via `[ExcelColumn]`/`[ColumnSync]` without duplicating in JSON snapshots.
- **Staged Code (DO NOT DELETE):** Preserve `ProjectTypeRequirement` (`Types.ScheduleRecord.cs`), `Erp.Exporter.cs` (`ErpExporter`), `Erp.Helper.cs` (`EscapeDelimitedCell`), and `ColumnRuleAttribute.CountTargetHeader`.

## 4. Database (Dapper + PostgreSQL)
- `Dapper.DefaultTypeMap.MatchNamesWithUnderscores = true;` (snake_case DB <-> PascalCase C#).
- **Dates & Enums:** Pass `DateOnly` as `d.ToDateTime(TimeOnly.MinValue)` and read via `DateOnly.FromDateTime((DateTime)row.col)`. Store enums via `.ToString()`; parse with `Enum.TryParse<TEnum>(..., ignoreCase: true, out var res)` + fallback.
- **Keys:** Normalize string PKs (`VehiclePlate`, `ProjectID`) via `.Trim().ToUpperInvariant()`; skip uninitialized rows (`StaffID > 0`, `!string.IsNullOrWhiteSpace(VehiclePlate)`).
- **Transactions & Concurrency:** Wrap multi-table writes in `Db.ExecuteInTransaction((conn, trans) => { ... })`. Staff/Vehicle/Project/Company saves are **upsert-only with optimistic row-delta concurrency** (`Database.RowDelta.cs`; `isFullBatch` is a legacy no-op — never bulk-delete omitted master/child rows; deletions use explicit delete commands, while only date-scoped Schedule tables replace per `@ScheduleDate`). Always set `updated_at = CURRENT_TIMESTAMP` on `ON CONFLICT DO UPDATE`.
- **Offline Fallback:** Respect `ServerEnvironment.SimulateOffline` / `GuardConnection()` and fall back to `OfflineSnapshot.Load<List<TRecord>>()` (`%LOCALAPPDATA%\SKSB_App\Data\<typename>_data.json`).
- **DDL Ownership:** Run manual schema/function migrations on `sksb_db` as `sksb_server` (or append `OWNER TO sksb_server`) so Release clients' `EnsureSchema()` never fails with `42501: must be owner of function/table`.
- **Schema Version Gate (`schema_versions`):** Bump the matching `*SchemaVersion` constant in `Core/Integration/Database/Database.ServerDispatcher.SchemaGate.cs` whenever modifying any `Ensure*Schema` DDL/migration (project, vehicle, company, claim, staff, schedule, inventory, payroll_lifecycle, auth, notifications, provenance, progress); otherwise clients already at the old version will skip the new DDL. Pre-create `schema_versions` owned by `sksb_server` on any new DB/schema before rollout.

## 5. Excel-DNA STA & COM Guardrails
1. **Marshal via `ExcelAsyncUtil.QueueAsMacro`:** Never mutate sheets, tables, cells, or named ranges directly from `AutoOpen`, `AutoClose`, Ribbon callbacks, WinForms handlers, or background `Task`s. Defer `WorkbookBeforeSave`/`Close` continuations via `QueueAsMacro` or `xlcOnTime`.
2. **Freeze & Restore Excel State:** Prefer `using var _ = SheetOperations.Freeze(...)` / `SheetOperations.RunFrozen(...)` (wraps `EnableEvents`, `ScreenUpdating`, and `Calculation` `-4135`/`-4105` in individual `try/catch` blocks inside `try/finally`). Before `.ShowDialog()` while frozen, call `SheetOperations.UnfreezeForModal()` (or `SheetOperations.ConfirmWarningYesNo(...)`).
3. **Bulk 2D Arrays Only:** Read via `TableMapper.GetRange2DValues(...)`; write via `TableMapper.PopulateTableSafe<T>` (preserves archetype row style/format, skips `=` formulas); heal via `RuleEvaluator.EvaluateAndHealTable(...)`.
4. **Coexistence & Pinned Delegates:** Scope env vars per PID (`$"SKSB_EVENTS_HOOKED_{Environment.ProcessId}"`, `$"SKSB_LAST_CHECKED_WB_{Environment.ProcessId}"`). Pin COM event delegates in `private static` fields, unhook in `AutoClose()`/`UnEventHooks()`, and keep re-entrancy guards (`_isEvaluating`, `_isInternalSaving`, `_isExiting`).
5. **Viewport & Locking:** Operate on `targetTable.Parent` without `.Select()`/`.Activate()` (or restore `ActiveSheet` in `finally`). In `ResizeTable`, disable `ShowTotals`, resize, clear trailing rows, restore `ShowTotals`. **Never** use `worksheet.Protect`/`Unprotect` — locking uses `=FALSE` Data Validation in `*.xltx` + header undo guard in `Entry.EventsAutoOpen.cs`.
6. **Safe Excel Shutdown & Cross-XLL State:** Never call `app.Quit()` directly inside `QueueAsMacro` (unloads the XLL before `SyncMacro` unwinds and triggers `NullReferenceException`)—always use `SaveEntry.RequestExcelQuit` (posts `WM_CLOSE`). Static fields are **not** shared across coexisting `.xll` add-ins (`Core-AddIn*.xll` vs manager XLLs); use per-PID environment variables (e.g. `SKSB_SHUTTING_DOWN_<PID>`) for cross-XLL flags.

## 6. Feature & Pipeline Checklist
- **Cross-manager parity:** When changing a shared UI pattern (e.g., `Source` column click/double-click or `Add Files`), grep and verify all managers implementing it (`VehicleManager`, `ProjectManager`, `ClaimManager`, `CompanyManager`, `ScheduleManager`) — not just the one reported.
- **No-unit-test runtime checklist:** For new UI/tooltip keys, add all 5 locales (`en`, `ms`, `zh`, `id`, `ms-en`) before build verify. In WinForms dialogs, set `SplitContainer` `Panel1MinSize`/`Panel2MinSize`/`SplitterDistance` **after** layout (`OnLoad` / after `Size`), never before.
- **Parallel branches & updater flows:** Confirm current branch (`main` vs `ai/*`) before committing/merging; for `Launcher`/updater/shutdown edits, trace both the retry/error path and locked-file prompt.
