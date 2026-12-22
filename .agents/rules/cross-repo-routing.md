---
trigger: always_on
description: >-
  Cross-repository routing between SKSB_App and DMZ_Bots. Always loaded so
  DMZ_Bots features are written in C:\Users\sksb-\Documents\Codes\DMZ_Bots and
  SKSB_App features are written in C:\Users\sksb-\Documents\Codes\SKSB_App.
---

# Cross-Repo Routing: `SKSB_App` ↔ `DMZ_Bots`

Keep `SKSB_App` and `DMZ_Bots` strictly separated by ownership, regardless of which workspace the conversation started in.

## Repository Ownership
- **`SKSB_App`** (`C:\Users\sksb-\Documents\Codes\SKSB_App`):
  - Excel-DNA C# add-ins (`Core`, `Portal`, Manager modules), `.xltx` templates, localization JSONs (`ui.*.json`, `tooltips.*.json`), and desktop app scripts/docs.
- **`DMZ_Bots`** (`C:\Users\sksb-\Documents\Codes\DMZ_Bots`):
  - Telegram bot (`dmz_bot/`), LAN DB gatekeeper (`db_gatekeeper/`, port `:5001`), shared contracts (`shared/`), bot SQL migrations (`migrations/`), bot tests (`tests/`), and bot scripts/docs.
- *(Note: `SKSB_Server` `:5000` lives on `ssh sksb-server` at `/home/sksb-server/sksb_server`, not inside either local repo.)*

## Routing Rules
1. **Write in the Owning Repo Only:**
   - From `SKSB_App`: if a task or feature belongs to `DMZ_Bots` (bot handlers, AI router, vision checks, `db_gatekeeper` endpoints, bot migrations/tests), write all changes in `C:\Users\sksb-\Documents\Codes\DMZ_Bots` — never in `SKSB_App`.
   - From `DMZ_Bots`: if a task or feature belongs to `SKSB_App` (C# modules, Excel UI/ribbons, `.xltx` templates, localization JSONs, desktop DB queries), write all changes in `C:\Users\sksb-\Documents\Codes\SKSB_App` — never in `DMZ_Bots`.
2. **Cross-Cutting Features:**
   - When a feature spans both repos (e.g., a new `DMZ_Bots` workflow that also surfaces in an `SKSB_App` manager), split the edits cleanly across both repo roots.
   - Keep git branches, commits, and releases separate per repo.
3. **Target Repo Rules & Verification:**
   - Before editing the sibling repo, read its `CODEBASE_MAP.md`, `GEMINI.md`, and `CLAUDE.md`.
   - Delegate code/SQL/config edits to Claude Hands targeting the owning repo's directory, and run that repo's own verification (`dotnet build` for `SKSB_App`; `pytest` / `ruff` for `DMZ_Bots`).
4. **Debug-First Auto-Deploy (No Unapproved Live Deploys):**
   - After local `ruff` / targeted `pytest` pass for `DMZ_Bots` changes, **automatically deploy to the persistent debug bot stack** via `DMZ_Bots\scripts\publish.ps1 -Target debug -SkipTests` (`db-gatekeeper-debug.service` + `dmz-bot-debug.service`, backed by `debug.*` schema).
   - Never restart prod services (`dmz-bot.service`, `db-gatekeeper.service`, `sksb-ai-service.service`) or run `publish.ps1` with `-ConfirmLive` without explicit user confirmation.
