---
trigger: model_decision
description: >-
  SKSB_App Excel Data Validation design standard and pattern guide.
  Load whenever designing, auditing, documenting, or generating manual `.xltx`
  data validation rules for any manager workbook, sheet, or table.
---

# SKSB_App Data Validation Standard

Authoritative data validation (DV) rules for `Templates/*.xltx` alongside `Core/03_RuntimeUI/RuleEngine/RuleEngine.Registry.cs`.

## 1. Core Principles & C# Ownership Boundary

- **Archetype-Row & Single-Column `sqref`:** Author table DVs on the single archetype data row (Row `2` for Row-`1` headers; Row `5` for Row-`4` headers). Keep locked/prompted columns strictly single-column (`W5` and `X5` separately, never overlapping `W5:X5`) so prompts/errors never bleed across columns.
- **Never Duplicate C#-Owned DVs:**
  - **`[ColumnRule(sources)]` Table Dropdowns:** Do **not** add native Excel `List` DV — `RuleRegistry.ApplyDropdownStylesToWorkbook` strips native DV on `HasDropdown` columns at open and uses the floating dropdown + `RulesExtractor` save validation.
  - **`[ColumnCalculate]` / `[ColumnRollup]` (`Always`) & `[ColumnRule(IsReadOnly = true)]`:** Do **not** author manual lock DVs — `RuleRegistry.ApplyCalculatedColumnLock` auto-applies Pattern 5A on open (and `OnSheetChange` reverts paste/Delete/clear edits via `Undo()`).
- **Severity (`Stop` vs. `Warning`):** Use **`Stop`** for strict invariants (mandatory identity, chronology, `=FALSE` locks, top-bar parameters); use **`Warning`** for conventions or either-or checks with legitimate real-world exceptions. Use standard spelling (`Header not editable`, `cannot be edited`).
- **No Sheet Protection:** Never use Worksheet Protection (breaks `ListObject` resize and C# COM writes); always lock read-only cells via `Custom` `=FALSE` DV.
- **`Ignore Blank` & Em-Dash (`"—"`):** Uncheck **`Ignore Blank = OFF`** (`allowBlank=0`) on mandatory fields (Pattern 1) and C# locks (Pattern 5A) so clearing a cell cannot bypass validation; keep **`Ignore Blank = ON`** on optional/format/either-or/chronology rules. Always guard table date formulas against `"—"` (`OR(ISBLANK(<Cell>), <Cell>="—", ...)`).

---

## 2. Canonical Patterns

### Pattern 1 — Mandatory Non-Empty Text (Free-Text Identity, No `[ColumnRule]`)
- `Allow: Custom` | `Alert: Stop` | **`Ignore Blank: OFF`** | Formula: `=LEN(TRIM(<Cell>))>0`
- **Alert:** `Value not valid` — `<Field Name> is mandatory and cannot be empty.`

### Pattern 2 — Structured Format Check (Soft Warning, e.g. 12-Digit NRIC)
- `Allow: Custom` | `Alert: Warning` | `Ignore Blank: ON` | Formula: `=OR(ISBLANK(<Cell>), <FormatPredicate>)` *(e.g. `=OR(ISBLANK(E2), AND(ISNUMBER(VALUE(E2)), LEN(E2)=12))`)*
- **Alert:** `Value entered incorrectly` — concise expected format message.

### Pattern 3 — Either-Or Cross-Column Presence (Soft Warning, Pairs with CF 2D)
- `Allow: Custom` | `Alert: Warning` | `Ignore Blank: ON` | Formula: `=OR(<ColA><Row><>"", <ColB><Row><>"")`
- **Alert:** `Value should not be empty` — `<Entity> should have at least <Field A> or <Field B> recorded.`

### Pattern 4 — Date Chronology Guard (Pairs with CF 2B)
- **4A — Table Column (`Allow: Custom`, `Stop`, `Ignore Blank: ON`):**
  - Non-decreasing (`>=`, Resign vs. Join): `=OR(ISBLANK(<EndCell>), <EndCell>="—", <EndCell>>=<StartCell>)`
  - Strictly later (`>`, Expiry vs. Renewal): `=OR(ISBLANK(<EndCell>), <EndCell>="—", <EndCell>><StartCell>)`
  - **Alert:** `Value not valid` — `<End Date> cannot be earlier than <Start Date>.`
- **4B — Top-Bar Date Parameter Cell (Outside `ListObject`, e.g. `B2` vs. `A2`):** `Allow: Date`, `greater than` *(or `greater than or equal to`)*, `=<StartParamCell>`, `Stop`, `Ignore Blank: ON`.

### Pattern 5 — Read-Only Cell Lock (`Allow: Custom`, Formula `=FALSE`, `Alert: Stop`)

| Variant | Ownership | `Ignore Blank` | Input Prompt | Error Title & Message |
| :--- | :--- | :--- | :--- | :--- |
| **5A — C#-Locked** (`[ColumnCalculate]`/`[ColumnRollup]` `Always`, or `[ColumnRule(IsReadOnly = true)]`) | Auto (`ApplyCalculatedColumnLock`) | `OFF` | *(None — `ShowInput = false`; details live in header Note)* | Calculated: `Locked Calculated Column` / `'<Header>' is automatically calculated (<DisplayFormula>) and cannot be edited manually.` *(<=255c)*<br>Read-only: `Read-Only Column` / `'<Header>' is managed automatically by SKSB and cannot be edited manually.` |
| **5B — Legacy Excel Formula** | Manual `.xltx` | `ON` | *(Optional)* | `Formula Cell` / `This field is generated through formula, and cannot be edited.` |
| **5C — Unused / Reserved Column** | Manual `.xltx` | `ON` | *(None)* | `Field Unused` / `These fields are reserved for future tracking. Leave empty for now.` |
| **5D — Protected Header Cell** | Manual `.xltx` | `ON` | *(None)* | `Header not editable` / *(Optional)* |

### Pattern 6 — Top-Bar Parameter Dropdown (Outside `ListObject`, e.g. `C2` `Display Range`)
- Always use `Allow: List` (`In-cell dropdown: ON`, `Stop`, `Ignore Blank: ON`, Source `=<NamedRange>` such as `=DateFilterScopeList`) — **never** `Allow: Custom`, which omits the dropdown arrow and fails list validation.
- **Alert:** `Value not valid` — `Please select an option from the Dropdown menu.`
