---
trigger: model_decision
description: >-
  SKSB_App Excel Conditional Formatting design standard and pattern guide.
  Load whenever designing, auditing, documenting, or generating manual `.xltx`
  conditional formatting rules for any manager workbook, sheet, or table.
---

# SKSB_App Conditional Formatting Standard

Authoritative conditional formatting (CF) rules for `Templates/*.xltx` alongside `Core/03_RuntimeUI/RuleEngine/RuleEngine.Formats.cs`.

## 1. Core Principles & C# Ownership Boundary

- **Archetype-Row Scope Only:** Author every CF rule on the single archetype data row of the `ListObject` (Row `2` for Row-`1` headers; Row `5` for sheets with a 3-row top parameter bar and Row-`4` headers). `TableMapper.PopulateTableSafe<T>` propagates rules automatically on resize. After cloning sheets, verify every `$Col` against actual headers and strip out-of-table or duplicate rules.
- **C# Ownership Boundary:** `RuleEngine.Formats.cs` (`[ColumnFormat]`) owns baseline static number formats (currency, dates, IDs, em-dash zeros); C# never touches CF rules. Use CF `NumberFormat` overrides **only** when units switch dynamically via a sibling column (Pattern 6).
- **Additive Stack (`Stop If True = OFF` everywhere):** Never enable `Stop If True`. Priority order (top = lowest priority number):
  1. **Cell Analytics & Format Overrides:** `ColorScale`, `IconSet`, dynamic `NumberFormat`.
  2. **Validation Borders:** Hard Red `#FF0000` above Soft Amber `#FFC000`.
  3. **Whole-Row Status Fills:** Pastel `lightUp` diagonal stripes at the bottom so borders, icons, and heatmaps stay legible.
- **Em-Dash (`"—"`) & Blank Guards:** Computed `"—"` text evaluates greater than any Excel date serial; always guard date formulas with `$Col<>"—"` and `ISNUMBER($Start)`.

---

## 2. Canonical Patterns

### Pattern 1 — Whole-Row Status Shading (`lightUp` Diagonal Stripe)
- **Use For:** Tables with `Status` / `Contract Status`. Always use `lightUp` diagonal pattern (**never solid fill**, which clashes with `ColorScale` heatmaps and reduces text contrast).
- **Applies To:** Full archetype row (e.g. `=$A$2:$J$2`), **stopping before** any right-hand `ColorScale` cost/metric block (e.g. `AllVehiclesTable` `$A$5:$P$5` before `Q:Z`; `MaintenancesTable` `$A$2:$N$2` before `O:Y`).
- **Formula:** Lock Status column (`$`), keep row relative: `=$<StatusCol><Row>="Expired"` or `=OR($<StatusCol><Row>="On_Hold", $<StatusCol><Row>="Pending")`.
- **Palette:**
  - **Completed / Positive** (`Completed`): `lightUp` Soft Green `#D9F2D0` *(direct RGB)*
  - **In Progress / Warning** (`In_Shop`, `In_Progress`, `On_Hold`, `Pending`, `Suspended`): `lightUp` Soft Yellow `#FFFFCC` *(or `#FFFF99` in StaffManager)*
  - **Expired / Rejected / Negative** (`Expired`, `Rejected`, `Cancelled` in Maintenances): `lightUp` Soft Red `#FFCCCC` *(or `#FF9999` in ProjectManager)*
  - **Inactive / Archived** (`Decommissioned`, `Cancelled` in Insurances/Claims/Projects, `Resigned`, `Invalid`): `lightUp` Light Gray `#F2F2F2` / `#E8E8E8` / `#D1D1D1`
  - **Active / Valid / Open**: Unshaded

### Pattern 2 — Validation & Data-Integrity Borders
- **Style:** All 4 sides `thin` solid, `Fill: None`, `Stop If True: OFF`. **Hard Error:** `#FF0000` | **Soft Warning:** `#FFC000` *(rare numeric anomaly exception: `Current Odometer < Odometer Before` uses Bold Red Font `#FF0000`)*.
- **2A — Missing Required Fields (`#FF0000`):** Gate on row identity (`$PK<>""`, `OR($PK1<>"", $PK2<>"")`, or `LEN(TRIM(CONCAT($A2:$G2)))>0`) and keep `<TopLeftCell>` **column-relative** (no `$` in `ISBLANK(A5)` across multi-column `A5:B5 F5 L5:M5`):
  `=AND(<RowHasIdentity>, ISBLANK(<TopLeftCell>))`
- **2B — Date / Time Chronology (`#FF0000`, End/Expiry cell only, pairs with DV 4A):**
  `=AND($<End><>"", $<End><>"—", ISNUMBER($<Start>), $<End><$<Start>)` *(use `<=$<Start>` for strict expiry)*
- **2C — Cross-Column State Consistency (`#FF0000`, both coupled columns):**
  `=AND($<Status>="Resigned", OR(ISBLANK(<Date>), <Date>="—"))` | `=AND($<Expiry><>"", TODAY()>$<Expiry>, $<Status>="Valid")`
- **2D — Either-Or Soft Warning (`#FFC000`, both paired columns, pairs with DV 3):**
  `=AND($<PK><>"", $<ColA>="", $<ColB>="")`

### Pattern 3 — Expiry & Deadline Traffic-Light Icons (`IconSet`)
- **Use For:** All `Expiry Date` and `Target End Date` columns (`3Symbols2` or custom `3TrafficLights1` red dot + `3Symbols2` yellow `!` + green `✓`; `Show Icon Only: OFF`, `Reverse: OFF`):
  - **Green `✓`:** `>=` `Formula` `=EDATE(TODAY(), 1)` (> 1 month left)
  - **Yellow `!`:** `>=` `Formula` `=TODAY()+1` (due within 1 month)
  - **Red `●`/`✕`:** `<` base `percent 0` (expired or due today)

### Pattern 4 — Cost, Amount & Metric Heatmaps (`ColorScale`)
- **Granularity:** One `ColorScale` per column (exception: homogeneous breakdown blocks like `Maintenances` `O2:Y2 K2`). Endpoints always `Type: Percent` `0` and `100` (never `Lowest`/`Highest Value`):
  - **4A — Zero-Anchored (Default costs/amounts/usage):** Min `0%` `#FFFFFF` → Mid `Percent 5` `#D9F2D0` → Max `100%` `#FF9999`
  - **4B — Centered (`Profit / Margin`, unit costs):** Min `0%` `#D9F2D0` → Mid `Percent 50` (or `Percentile 50`) `#FFFFFF` → Max `100%` `#FF9999`
  - **4C — 2-Color Intensity (`Regular Shifts`, counts):** Min `0%` `#FFFFFF` → Max `100%` `#FF9999`

### Pattern 5 — Count, Delta, Age & Duration Icons (`IconSet`, `Show Icon Only: OFF`)
- **5A — Relative (`0 / 20 / 40 / 60 / 80` Percent):** `5Rating` signal bars for counts; `5Quarters` pie quarters for deltas (`Odometer Difference`).
- **5B — Fixed `Number` Thresholds:** `Years Old` uses `5Rating` reversed at `0, 5, 8, 10, 15`; `Total Hours` uses 3-state (`3Flags` red / `3TrafficLights1` yellow / `3Symbols2` green) at `< 1`, `1–4`, `>= 4`.

### Pattern 6 — Dynamic Unit `NumberFormat` Override
- **Use For:** Columns whose display unit depends on a sibling category (e.g. machinery hours vs. road km on odometer columns):
  `=OR($B5="Backhoe", $B5="Excavator", $B5="Roller", $B5="Compressor", $B5="Generator", $B5="Machinery")` → Format `#,##0.#\ "hrs"`.
