# SKSB_App Codebase Map (Antigravity Lookup Index)

Fast feature, Excel table, C# record, and PostgreSQL table crosswalk for translating user requests into exact files.
*(Read on demand — not auto-loaded by Claude Code. For localization lookups, inspect `ui.en.json` / `tooltips.en.json` first rather than all 5 locales.)*

## 1. Excel Table <-> C# Record <-> PostgreSQL Table Crosswalk

### StaffManager (`StaffManager/StaffManager.*.cs`, `Core/Types/Types.StaffRecord.cs`)
- `AllStaffsTable` <-> `StaffRecord` (`StaffDetails`) <-> `staff_master`
- `VehicleLicensesTable` <-> `VehicleLicense` <-> `staff_vehicle_licenses`
- `SkillLicensesTable` <-> `SkillLicense` <-> `staff_skill_licenses`
- `SkillLicenseTypesTable` (Lookups) <-> `SkillLicenseType` <-> `lookup_skill_license_types`
- `StaffSalaryTable` / `StaffLeavesTable` <-> `StaffSalary` / `StaffLeave` <-> `staff_salaries` / `staff_leaves`
- `StaffSummaryTable` (`StaffManager.SheetMapper.Summary.cs`) <-> computed summary sheet

### VehicleManager (`VehicleManager/VehicleManager.*.cs`, `Core/Types/Types.VehicleRecord.cs`)
- `AllVehiclesTable` <-> `VehicleRecord` (`VehicleDetail`) <-> `vehicle_master`
- `MaintenancesTable` / `ServicesTable` <-> `Maintenance` / `VehicleServiceRecord` <-> `vehicle_maintenance` / `vehicle_services`
- `InsurancesTable` / `InsuranceClaimsTable` <-> `VehicleInsurance` / `InsuranceClaim` <-> `vehicle_insurances` / `vehicle_insurance_claims`
- `PermitsTable` / `RoadTaxesTable` / `InspectionsTable` / `OdometersTable` <-> `VehiclePermit` / `RoadTax` / `Inspection` / `OdometerLog` <-> `vehicle_permits` / `vehicle_road_taxes` / `vehicle_inspections` / `vehicle_odometers`
- `WorkshopsTable` / `InsuranceCompaniesTable` / `FuelCardsTable` / `FuelCompanyNamesTable` <-> `Workshop` / `InsuranceCompanyRecord` / `FuelCardRecord` / `FuelCompanyNameRecord` <-> `vehicle_workshops` / `vehicle_insurance_companies` / `vehicle_fuel_cards` / `lookup_fuel_companies`
- `VehicleSummaryTable` (`VehicleManager.SheetMapper.Summary.cs`, `VehicleManager.SheetMapper.Rollup.cs`) <-> computed summary & rollup helpers

### ProjectManager (`ProjectManager/ProjectManager.*.cs`, `Core/Types/Types.ProjectRecord.cs`)
- `GeneralProjectsTable` (`General Projects`), `InternalProjectsTable` (`Internal Projects`), `AllProjectsTable` <-> `ProjectRecord` (`ProjectDetails`) <-> `project_master` (+ `lookup_sql_account_projects`)
- `CompaniesTable`, `AllCompaniesTable` <-> `CompanyRecord` <-> `company_master`
- `ProjectSummaryTable` & dynamic cost rollups (`ProjectManager.DynamicCost.cs`) <-> `ProjectSummaryRow`

### ScheduleManager (`ScheduleManager/ScheduleManager.*.cs`, `Core/Types/Types.ScheduleRecord.cs`)
- Daily Schedule Board (`ScheduleManager.ScheduleBoardMapper.cs`, `ScheduleManager.MatchEngine.cs`, `ScheduleManager.Roster.cs`, `ScheduleManager.BoardContext.cs`, `ScheduleManager.BoardPrinter.cs`) <-> `DailyProjectSchedule` <-> `daily_project_schedules`, `daily_schedule_settings`, `public_holidays`
- `DailyAttendanceTable` (`ScheduleManager.AttendanceRollup.cs`) <-> `DailyWorkerAttendance` <-> `daily_attendances`
- `AttendanceEntriesTable` + thumbprint sync (`Core/ThumbprintSync/DeviceSyncManager.cs`, `ZkBridge/Program.cs`) <-> `AttendanceEntry` <-> `attendance_entries`
- `WorkerPreferencesTable` / `TeamTable` <-> `WorkerPreference` / `TeamRecord` <-> `worker_preferences` / `teams_master`
- `SkillsTable` / `ProjectRequirementsTable` <-> `ScheduleSkillRecord` / `ProjectSkillRequirement` <-> `lookup_schedule_skills` / `project_skill_requirements` *(legacy `ProjectTypeRequirement` staged in `Types.ScheduleRecord.cs`)*

### ClaimManager (`ClaimManager/ClaimManager.*.cs`, `Core/Types/Types.ClaimRecord.cs`)
- `ClaimsTable` (`Claims`) <-> `ClaimRecord` <-> `claims_master`, `claim_files`, `lookup_sql_claim_types`, `lookup_sql_vehicle_gl_accounts`, `lookup_sql_payment_accounts`
- `ClaimSummaryTable` (`ClaimManager.SheetMapper.Summary.cs`), receipt AI import (`ClaimManager.ReceiptImport*.cs`), files dialog (`ClaimManager.Files.*.cs`), ERP PV posting (`SqlAccBridge/`, `Core/Integration/Erp/Erp.SqlAccBridgeClient.cs`)

### ReportGenerator (`ReportGenerator/*.cs`, `Core/Integration/ReportGenerator/ReportGenerator.Launcher.cs`, `Templates/iJob_Report_Template.xltx`)
- On-demand photo/markup add-in (no `SaveContract<T>`, no DB table); launched via `ReportGeneratorLauncher`; ribbon labels `report.ribbon.*` in `ui.*.json`; `ReportSessionContext` holds session/version.
- Shape-name invariants: `PHOTO_IMG_*` (photos), `PHOTO_BTN_*` (+ insert buttons), `ANN_OVL_*` (annotation overlays); `Application.Caller` names are limited to 30 chars.

## 2. Core Subsystem & Symptom Index (`Core/`)
- **Updater (`SKSB_App.exe`), Hub (`Portal.exe`) & Scripts**: `Launcher/Program.cs`, `Portal/PortalForm.cs`, `Portal/Router.cs`, `publish.ps1`, `test.ps1`, `version.json`, `release_notes.json`
- **Bootstrap & Add-in Startup**: `Core/01_Bootstrap/*`, `Core/02_WorkbookOpen/Entry/Entry.EventsAutoOpen.cs`, `Entry.ManagerEventsBase.cs`
- **Hidden `Lookups` / `Data` Sheets, COM Freeze & Startup Sync**: `Core/02_WorkbookOpen/Sheet/Sheet.Operations.cs` (`Freeze`/`RunFrozen`/`Hits`), `Core/02_WorkbookOpen/Sync/Sync.{DataList,EnumList,OfflineSave}.cs`
- **Dropdowns, Top-Bar Parameters & Summary Observer**: `Core/03_RuntimeUI/DropDown/DropDown.{Arrow,Commands,SyncEngine,CustomProviders,Metadata,ParameterCells}.cs` (`SummarySheetObserver`), `Core/03_RuntimeUI/DateFilter/DateFilter.{Helper,Enum}.cs`
- **Rule Engine, Formats & Tooltips**: `Core/03_RuntimeUI/RuleEngine/RuleEngine.{Registry,Evaluator,Formats,DataCache,Calculator,Tooltips}.cs`
- **Row Manager, Undo & Ribbon**: `Core/03_RuntimeUI/TableRowManager/TableRowManager{,.ImportDuplicates}.cs`, `Core/03_RuntimeUI/Undo/Undo.Manager.cs`, `Core/03_RuntimeUI/Ribbon/Ribbon.ManagerRibbonBase.cs`
- **Progress, Telemetry & Office Manager UI**: `Core/03_RuntimeUI/Progress/Progress.{LoadingOverlay,LoadingTimeEstimator,OfficeManagerDialog}.cs`
- **Cell Guide & Spotlight Task Pane**: `Core/03_RuntimeUI/Guide/Guide.{TaskPaneManager,TaskPaneControl,CellContextInspector,CellContext}.cs`
- **Localization & Collective Dictionary**: `Core/Localization/{ui,tooltips}.{en,ms,zh,id,ms-en}.json`, `Core/Localization/Localization.{Service,CollectiveDictionary,TextMatcher,UserPreferences}.cs`, `Core/03_RuntimeUI/Dictionary/*`, `Schema/collective_dictionary_schema.sql` (`app.localization_*`)
- **In-App Bug Reporting**: `Core/03_RuntimeUI/BugReport/*`, `Schema/bug_report_schema.sql` (`public.bug_reports`, `bug_report_attachments`)
- **Template Rules Audit**: `Core/03_RuntimeUI/TemplateEditor/RulesAudit/RulesAudit.{Exporter,Helper}.cs` (exports `*_Rules.md` for low-token template inspection)
- **Save Pipeline, Drafts & Offline Snapshot**: `Core/04_WorkbookSave/Entry/Save.{Contract,Entry,ExitConflictDialog}.cs`, `Storage/Storage.{OfflineSnapshot,PersonalDrafts,WorkbookDraft,SaveNotificationDialog}.cs`
- **2D Array Table Mappers & Lookups**: `Core/04_WorkbookSave/SheetMapper/SheetMapper.{TableMapper,SheetMapperHelper,WorkbookMapper,StaffLookupHelper,VehiclePlateHelper}.cs`
- **Save Validation & Task Pane**: `Core/04_WorkbookSave/Validation/Validation.{RulesExtractor,SourceFilePolicy,SummaryDialog,PastRecordGuard,StackedEntryGuard,TaskPaneManager,TaskPaneControl,Issue}.cs`
- **Auth, Roles, Delegation & Manager Comments**: `Core/Integration/Auth/Auth.{Repository,Models,Session}.cs`, `Core/03_RuntimeUI/Auth/Auth.{UsersAdminPanel,LoginDialog}.cs`, `Core/03_RuntimeUI/Comments/*`
- **PostgreSQL, Row-Delta Concurrency, Version Gate & Schemas**: `Core/Integration/Database/Database.{PostgreSqlService,RowDelta,ServerDispatcher,ServerDispatcher.Schedule,ServerDispatcher.Claim,ServerSyncHelper,ServerEnvironment,ClientVersionGuard}.cs`, `Schema/{schedule_schema,app_settings_schema,claim_manager_migration,notifications_schema}.sql`
- **ERP Firebird (SQL Accounting / Payroll), Bridge, Export & Odometers**: `Core/Integration/Erp/Erp.{FirebirdAccountingService,FirebirdPayrollService,SqlAccBridgeClient,Exporter,Helper,ImportResultDialog}.cs`, `SqlAccBridge/`, `ScheduleManager/ScheduleManager.PayrollExporter.cs`, `VehicleManager/VehicleManager.SheetMapper.Odometers.cs`
- **Notifications, Files**: `Core/Integration/Notifications/Notifications.{Repository,Models,ExpirySync,ClaimSync}.cs`, `Core/03_RuntimeUI/Notifications/Notifications.FlyoutForm.cs`, `Core/Integration/Files/Files.{ProjectFileClient,ProjectFileModels}.cs`
- **Cell Provenance (Layer 2 `app.row_provenance` / `debug.row_provenance`)**: `Core/Types/Attributes/Attributes.ColumnProvenance.cs`, `Core/03_RuntimeUI/RuleEngine/RuleEngine.Provenance.cs`, `Core/04_WorkbookSave/Provenance/Provenance.{Model,Tracker,Store,Hooks,Repository}.cs`, `Core/Integration/Database/Schema/provenance_schema.sql`
- **Declarative Attributes & Logging**: `Core/Types/Attributes/Attributes.{ColumnRules,DataAttributes,ExcelColumn}.cs`, `Core/Diagnostics/Diagnoestics.AppLogger.cs`

## 3. Core Domain Invariants
- **Online Authority & Optimistic Concurrency:** Online mode is strictly server-authoritative (`ServerSyncHelper.cs`) and saves master/child tables via upsert-only row-delta concurrency (`Database.RowDelta.cs`); both online and offline saves refresh `OfflineSnapshot`.
- **Two-Tier Client Version Gate:** In Release builds (`#if !DEBUG`), `ClientVersionGuard` checks the update server (`latest_version`) and `app.settings.min_compatible_version` on online transitions and before mid-edit commits; breaking updates force local offline save + updater launch, while routine mid-edit updates allow commit with a reminder.
- **Staff-Derived Auth Profiles:** When `app.users.staff_id` is linked, `display_name` derives from `staff_master.short_name` and `email` syncs from `staff_master.email` (editable in Staff Manager).
- **Historical `ScheduleDate`:** Staff active status and license validity on schedules evaluate as of `ScheduleDate`, gated by `PastRecordGuard` before today.
- **Number Formats & `—` Placeholders:** `RuleEngine.Formats.cs` owns static column formats (`0000` Staff ID, `#` Company ID); computed `—` placeholders must never fail numeric/date validation on save.
