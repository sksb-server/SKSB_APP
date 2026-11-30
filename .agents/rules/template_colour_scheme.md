---
trigger: model_decision
description: >-
  SKSB_App Excel template colour scheme standard based on the Microsoft Office
  Paper theme. Load whenever designing, styling, auditing, or documenting
  `.xltx` workbook themes, manager table headers, or cross-manager derived
  column header colours.
---

# SKSB_App Template Colour Scheme Standard (`Paper` Theme)

Authoritative colour standard for `Templates/*.xltx` (and reserved `Templates/Unuse/*.xltx`), built on Microsoft Office's **Paper** theme (`Page Layout → Colors → Paper`).

## 1. Official `Paper` Colour Palette

**`+60%`** (`+75%` on `dk2`) is the primary table header fill with `#000000` Bold text (WCAG AAA ≥ `13.9:1`); **`+40%`** (`+50%` on `dk2`) is the darker shade for secondary sheets / sub-topics; **`+80%`** (`+90%` on `dk2`, lightest shade) serves **input / editable sheet tabs**; **Base (`0%`)** (normal colour wheel shade) serves **output-only / read-only sheet tabs** and badges. Never use `+80%` tints on table headers (washes out next to `#F2F2F2` stripes).

| Slot | Paper Name | Base (`0%`) *(Output Tab)* | `+80%` *(Input Tab)* | **`+60%` *(Primary)*** | **`+40%` *(Sub-Topic)*** | `-25%` *(Deep)* | `-50%` |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **Dark 1 (`dk1`)** | Black *(Text)* | `#000000` | `#CCCCCC` | `#999999` | `#666666` | `#000000` | `#000000` |
| **Light 1 (`lt1`)** | White *(Bg)* | `#FFFFFF` | `#FFFFFF` | `#FFFFFF` | `#FFFFFF` | `#BFBFBF` | `#808080` |
| **Dark 2 (`dk2`)** | Dark Olive | `#444D26` | `#EFF2E5` *(+90%)* | **`#D7DEBD`** *(+75%)* | **`#AEBE7B`** *(+50%)* | `#333A1C` | `#222613` |
| **Light 2 (`lt2`)** | Pale Cream | `#FEFAC9` | `#FFFEF4` | `#FFFDE9` | `#FEFCDF` | `#FCF059` | `#DFCF04` |
| **Accent 1** | Sage Green | `#A5B592` | `#EDF0E9` | **`#DBE1D3`** | **`#C9D3BE`** | `#7D9263` | `#536142` |
| **Accent 2** | Warm Amber | `#F3A447` | `#FDEDDA` | **`#FADBB5`** | **`#F8C891`** | `#DD7E0E` | `#93540A` |
| **Accent 3** | Mustard Gold | `#E7BC29` | `#FAF2D4` | **`#F5E4A9`** | **`#F1D77F`** | `#B79315` | `#7A620E` |
| **Accent 4** | Dusty Rose | `#D092A7` | `#F6E9ED` | **`#ECD3DC`** | **`#E3BECA`** | `#B55475` | `#7C354D` |
| **Accent 5** | Muted Lavender | `#9C85C0` | `#EBE7F2` | **`#D7CEE6`** | **`#C4B6D9`** | `#7153A1` | `#4C376B` |
| **Accent 6** | Steel Blue | `#809EC2` | `#E6ECF3` | **`#CCD8E7`** | **`#B3C5DA`** | `#4E75A3` | `#344E6D` |

---

## 2. Manager Colour Assignments (`#000000` Bold Headers)

| Manager *(Status)* | Template (`Templates/`) | Paper Slot | Primary (`SKSBStyleTableSimple`) | Sub-Topic Darker | Input Tab (`+80%`) | Output Tab (`0%`) |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: |
| **StaffManager** *(Active)* | `Staff_Manager_Template.xltx` | **Accent 6** Steel Blue | **`#CCD8E7`** | **`#B3C5DA`** | `#E6ECF3` | `#809EC2` |
| **VehicleManager** *(Active)* | `Vehicle_Manager_Template.xltx` | **Accent 3** Mustard Gold | **`#F5E4A9`** | **`#F1D77F`** | `#FAF2D4` | `#E7BC29` |
| **ProjectManager** *(Active)* | `Project_Manager_Template.xltx` | **Accent 1** Sage Green | **`#DBE1D3`** | **`#C9D3BE`** | `#EDF0E9` | `#A5B592` |
| **ScheduleManager** *(Active)* | `Schedule_Manager_Template.xltx` | **Accent 2** Warm Amber | **`#FADBB5`** | **`#F8C891`** | `#FDEDDA` | `#F3A447` |
| **CostManager** *(Reserved)* | `Unuse/Cost_Manager_Template.xltx` | **Accent 5** Muted Lavender | **`#D7CEE6`** | **`#C4B6D9`** | `#EBE7F2` | `#9C85C0` |
| **SalaryManager** *(Reserved)* | `Unuse/Salary_Manager_Template.xltx` | **Accent 4** Dusty Rose | **`#ECD3DC`** | **`#E3BECA`** | `#F6E9ED` | `#D092A7` |
| **InventoryManager** *(Reserved)* | `Unuse/Inventory_Manager_Template.xltx` | **Dark 2** Dark Olive | **`#D7DEBD`** | **`#AEBE7B`** | `#EFF2E5` | `#444D26` |

---

## 3. Core Styling Rules

1. **Table Baseline (`SKSBStyleTableSimple`):** `headerRow` = Host Primary (`+60%` / `+75%`), `#000000` Bold; `firstRowStripe` = `#F2F2F2`; `secondRowStripe` = `#FFFFFF`. Leave primary host columns **No Fill** to inherit the table style.
2. **Secondary Sheets & Sub-Topics (`+40%` / `+50%`):**
   - **Primary Sheets (`No Fill`):** `All Staffs`, `All Vehicles`, `General Projects` / `Internal Projects`, `Daily Schedule`, `Monthly Report`, `All Inventories`.
   - **Secondary / Child / Directory Tables (`+40%` / `+50%`):** Apply Host Darker Fill to host-owned sub-topic columns; keep same-manager master keys (`Staff ID`/`Staff Name`, `Vehicle Plate`/`Vehicle Type`, `Item ID`/`Item Name`) **Primary (`No Fill`)**. Independent directories (`Workshops`, `Companies`, `Project Summary`, `Daily Attendances`, `Attendance Entries`, `Preference`, `SkillsTable`, `TeamTable`, `FuelCardsTable`, `InsuranceCompaniesTable`, etc.) take **Darker** on all host columns. Never use ad-hoc `#FFFF00`/`#FF9900`/`#FFCCCC` on headers.
3. **Cross-Manager Derived Headers (Always Source Primary `+60%` / `+75%`):** Any FK, `[DataList]` lookup, two-way synced attribute, or cross-manager rollup takes the **source manager's canonical Primary swatch** — even on `+40%` secondary sheets (never darken cross-manager headers). Intra-manager lookups (`Company ID`, `Workshop Name`, `Team`) follow Rule 2.
4. **Multi-Source & Composite Tie-Breaker:** Host + External (`FuelCardsTable[Card Owner ID/Name]`) and composite formulas (`Actual Project Cost`, `Profit / Margin`) keep **Host tier**; reserved-manager inputs (`Labour Cost`, `Claim Cost`, `Claims Made`, `Pending Claims`, `Is Holiday`, `Total Claim`) use Costing `#D7CEE6` or Salary `#ECD3DC`.
5. **Chrome, Data Rows & OpenXML Safety:** Top-bar filter headers = `#D9D9D9` Bold; visible sheet tabs = Host **`+80%`** (`+90%` on `dk2`, lightest shade) for **input / editable sheets** and Host **Base `0%`** (normal colour wheel shade) for **output-only / read-only sheets** (e.g., summaries, `Daily Attendances`, Payroll-synced `All Staffs` / `Staff Salaries` / `Staff Leaves`); hidden `Lookups`/`Data` unstyled; data rows = `#FFFFFF`/`#F2F2F2` only. C# never writes header fills (except `ScheduleBoardMapper.PrepareColumns` cloning prototype slots). Edit `.xltx` in Excel or via surgical OpenXML ZIP patching (**never** `openpyxl`). When migrating legacy `Office`-themed files to `Paper`, re-pin CF `Completed`/`ColorScale` greens to direct RGB `#D9F2D0` and inactive grays to `#F2F2F2`/`#E8E8E8` (never `Accent 6` or `Light 2`).

---

## 4. Header Colour Mapping by Manager

Swatches: **Staff** `#CCD8E7` · **Vehicle** `#F5E4A9` · **Project** `#DBE1D3` · **Schedule** `#FADBB5` · **Costing** `#D7CEE6` · **Salary** `#ECD3DC` · **Inventory** `#D7DEBD`.

### 4.1 `StaffManager` (`#CCD8E7` / `#B3C5DA`) — No cross-manager columns
- `AllStaffsTable`: All Primary (`No Fill`).
- `VehicleLicensesTable`, `SkillLicensesTable`, `SkillLicenseTypesTable`: `Staff ID`, `Staff Name` → Primary; all other columns → Sub-Topic `#B3C5DA`. (+ `StaffSalaryTable`, `StaffLeavesTable`, `StaffSummaryTable` follow Rule 2.)

### 4.2 `VehicleManager` (`#F5E4A9` / `#F1D77F`)
- `AllVehiclesTable`: Own & intra-manager rollups → Primary.
- `VehicleSummaryTable`: `Date`, `Status`, `Odometer Used`, cost cols → `#F1D77F`; **Schedule** `Driven By`, `Used At` (`#FADBB5`).
- `OdometersTable`: `Vehicle Plate`, `Vehicle Type` → Primary; own cols → `#F1D77F`; **Staff** `Staff ID`, `Staff Name`; **Project** `Project`. (`FuelCardsTable`, `FuelCompanyNamesTable` → `#F1D77F`.)
- `MaintenancesTable`, `ServicesTable`, `PermitsTable`, `RoadTaxesTable`, `InspectionsTable`, `InsurancesTable`: `Vehicle Plate`, `Vehicle Type` → Primary; own cols (`+ InsuranceCompaniesTable`, `WorkshopsTable`) → `#F1D77F`.
- `InsuranceClaimsTable`: `Vehicle Plate`, `Vehicle Type` → Primary; own cols → `#F1D77F`; **Staff** `Staff ID`, `Staff Name`.

### 4.3 `ProjectManager` (`#DBE1D3` / `#C9D3BE`)
- `GeneralProjectsTable` (`General Projects`), `InternalProjectsTable` (`Internal Projects`) *(match by header name)*: Host project/company/contract cols + `Actual Project Cost`, `Profit / Margin` → Primary; **Staff** `Staff ID`, `PIC`; **Schedule** `Days Worked`, `Total Regular Shifts`, `Total Hours`, `Overtime Shifts`, `Total Overtime Hours`; **Vehicle** `Total Odometer`, `Fuel Cost`; **Salary** `Labour Cost`; **Costing** `Claim Cost`.
- `ProjectSummaryTable`: `Date` → `#C9D3BE`; **Staff** `Team Lead`; **Schedule** `Time Start`..`Additional OT Hours`; **Salary** `Is Holiday`, `Labour Cost`; **Vehicle** `Vehicles Used`..`Fuel Cost`; **Costing** `Claims Made`, `Pending Claims`.
- `CompaniesTable`: All `#C9D3BE`.

### 4.4 `ScheduleManager` (`#FADBB5` / `#F8C891`)
- `Daily Schedule`: `Date`/`Day` (`A1:B1`) → `#D9D9D9`; `Premix Hole Amount`, `Project start time - end time`, `Day Work` (`A4:A14`) → `#FADBB5`; `Night Work` (`A20:A30`) → `#F8C891`; **Project** `Project Code` (`B4`, `B20`); **Vehicle** `Vehicles` rail (`A15:A18`, `A31:A34`).
- `DailyAttendanceTable`: Own cols → `#F8C891`; **Staff** `Staff ID`, `Staff Name`; **Project** `Project Check-Ins`.
- `AttendanceEntriesTable`: Own cols → `#F8C891`; **Staff** `Staff ID`, `Staff Name`; **Project** `Project ID`.
- `WorkerPreferencesTable`, `TeamTable`, `SkillsTable`, `ProjectRequirementsTable`: Own cols → `#F8C891`; **Staff** `Staff ID`, `Staff Name`, `Licensed Skills`, `Team Leader`; **Vehicle** `Preferred Vehicle Type`, `Dedicated Vehicle Plate`, `Default Vehicles`, `Required Vehicles`; **Project** `Project Type`.

### 4.5 Reserved Managers (`Templates/Unuse/*.xltx`)
- **CostManager** (`#D7CEE6` / `#C4B6D9`), **SalaryManager** (`#ECD3DC` / `#E3BECA`), **InventoryManager** (`#D7DEBD` / `#AEBE7B`): Master sheets use Host Primary; sub-topic sheets use Host Darker with **Staff** / **Project** / **Schedule** / **Costing** Primary overrides on cross-manager columns per Rule 3.
