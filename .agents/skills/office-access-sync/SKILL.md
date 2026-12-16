---
name: office-access-sync
description: Admin-only Antigravity workflow to translate short plain-English role descriptions into SKSB_App user permissions (app.user_permissions), Project Focus (project_focus), automatic leave fallback coverage (fallback_managers), date-range delegations (app.access_delegations), and AI role context (app.ai_learned_facts). Use whenever the admin wants to configure, simplify, or update office manager access, fallback coverage, or delegations.
---

# Office Manager Access & Delegate Sync (Admin-Only)

This skill is **strictly for the local Antigravity admin session** — never expose permission/delegation writes to `SKSB_App` Release users or `DMZ_Bots`.

## How SKSB_App Access Works (`Core/Integration/Auth/Auth.Repository.cs`)
1. **Primary Permissions (`app.user_permissions`):** Per-user `edit`, `read_only`, or `none` across the 5 managers: `schedule`, `project`, `staff`, `vehicle`, `claim`.
2. **Project Focus (`app.users.project_focus` JSONB):** Optional auto-filter on open (`{"general":["iJob:CHK","MWO:*","PVT:SKSB","Other:*"],"internal":["Vehicle","Office","Other","*"]}`; `NULL` = All Projects).
3. **Automatic Leave Fallback (`app.users.fallback_managers` CSV):** Comma-separated display names (`"Schedule Manager,Claim Manager"`) or `"All"`. Whenever **all** active non-admin `edit` holders of a manager are on leave in `staff_leaves` today, any active non-on-leave user listing that manager in `fallback_managers` automatically gets temporary `Edit` access — no manual date-range delegation needed.
4. **Manual Date-Range Delegations (`app.access_delegations`):** Only for ad-hoc planned coverage (`from_user_id`, `to_user_id`, `manager_key` or `NULL` for all, `granted_level`, `starts_on`, `ends_on`, `reason`) when the primary holder is away without an official `staff_leaves` record.
5. **AI Role Context (`app.ai_learned_facts`):** Store each person's concise role summary under `category = 'user_role'`, `fact_key = 'role.<username>'` so the SKSB Assistant AI also understands each person's exact responsibilities.

## Workflow

### Step 1 — Read Live Access Snapshot (Read-Only)
Query `sksb_db` on `sksb-server` via SSH (`sudo -n -u postgres psql -d sksb_db`):
```sql
SELECT u.user_id, u.username,
       COALESCE(NULLIF(TRIM(s.short_name),''), NULLIF(TRIM(u.display_name),''), u.username) AS name,
       COALESCE(s.department, '') AS dept,
       u.is_admin,
       COALESCE(u.fallback_managers, '') AS fallback_managers,
       COALESCE(u.project_focus::text, '') AS project_focus,
       COALESCE((SELECT string_agg(p.manager_key || ':' || p.access_level, ', ' ORDER BY p.manager_key)
                 FROM app.user_permissions p WHERE p.user_id = u.user_id AND p.access_level <> 'none'), '') AS perms
FROM app.users u
LEFT JOIN public.staff_master s ON s.staff_id = u.staff_id
WHERE u.is_active
ORDER BY u.is_admin DESC, u.username;
```
Also inspect active/upcoming `app.access_delegations` (`WHERE revoked_at IS NULL AND ends_on >= CURRENT_DATE`).

### Step 2 — Collect Short Role Descriptions
Present the active non-admin users in a concise table and let the admin give a 1-line description per person (e.g., *"Mei: MWO & iJob coordinator, enters claims, backs up Schedule when Ali is on leave"*).

### Step 3 — Draft & Preview (Before → After)
Translate the descriptions into:
- **Primary Permissions (`app.user_permissions`)**
- **`project_focus` JSONB** (only if the user works on a specific project subset; otherwise `NULL`)
- **`fallback_managers` CSV** (using canonical display names: `Schedule Manager`, `Project Manager`, `Staff Manager`, `Vehicle Manager`, `Claim Manager`, or `All`)
- **Manual `app.access_delegations`** (only if explicit dates / non-leave coverage are requested)
- **AI Role Facts (`app.ai_learned_facts`)** (`category = 'user_role'`, `fact_key = 'role.<username>'`)

**Safety & Coverage Checks (always run before asking to apply):**
- Warn if any of the 5 managers has **0 non-admin `edit` holders** or **0 `fallback_managers` backups**.
- Never demote or deactivate an `is_admin = TRUE` user unless explicitly instructed.
- Never apply changes without showing the **Before → After** table and getting explicit admin confirmation.

### Step 4 — Apply Transactionally & Verify
Wrap all approved updates in a single `BEGIN; ... COMMIT;` transaction on `sksb-server` (`psql -v ON_ERROR_STOP=1`), then re-run the Step 1 snapshot query to verify the final state.
