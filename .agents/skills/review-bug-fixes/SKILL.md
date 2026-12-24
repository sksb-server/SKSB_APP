---
name: review-bug-fixes
description: Fetches origin/fix/bug-* branches created by the sksb-server bug inbox watcher, cross-checks them against public.bug_reports, reviews diffs and GitHub Actions build status (or runs local Windows dotnet build), and merges approved branches into main. Use whenever the user says "review bug fixes", "check bug fix branches", "check fix/bug-*", or asks about server-generated bug fixes.
---

# Review Server-Generated Bug Fix Branches

This skill pairs with the server-side bug inbox watcher on `sksb-server` (`/opt/sksb-bug-watcher/`), which pushes draft fix branches named `fix/bug-<bug_id>-<slug>` to GitHub (`origin`).

## Workflow

1. **Fetch & List Pending Fix Branches**
   ```powershell
   git fetch origin --prune
   git branch -r --list "origin/fix/bug-*"
   ```
   If no `origin/fix/bug-*` branches exist, report that the bug fix queue is clear and stop.

2. **Cross-Check Against PostgreSQL (`sksb-db`)**
   Query `public.bug_reports` for the `bug_id`s parsed from the branch names (one batched `IN (...)` query with `LIMIT`), pulling `bug_id`, `status`, `source_module`, `app_version`, `title`, `LEFT(description, 300)`.

3. **Inspect Each Branch Without Disturbing Main Working Copy**
   For each branch (e.g., `origin/fix/bug-171-null-ref`):
   - Inspect commit message and diff stats:
     ```powershell
     git log -1 --stat origin/fix/bug-<id>-<slug>
     git diff --stat origin/main...origin/fix/bug-<id>-<slug>
     ```
   - Inspect the targeted diff (`git diff origin/main...origin/fix/bug-<id>-<slug> | Select-Object -First 80`) and verify:
     - Minimal, safe fix matching `CLAUDE.md` / `GEMINI.md` guardrails
     - No unexpected edits to `*.csproj`, `*.slnx`, or `*.xltx`
   - If the GitHub Actions `windows-latest` check hasn't run or you want a local check, create a temp worktree (`git worktree add ../SKSB_App_review_<id> origin/fix/bug-<id>-<slug>`) and run `dotnet build <Module>/<Module>.csproj -c Debug`, then clean up the worktree (`git worktree remove ../SKSB_App_review_<id>`).

4. **Present Summary & Wait for Approval**
   Output a concise table: `Branch | Bug ID | Module | Build Status | Summary | Recommendation`.
   **Never merge into `main`, push to `main`, delete remote branches, or mark `bug_reports` as `Resolved` without explicit user approval.**

5. **Merge Approved Branches (Only After User Approves)**
   - Ensure the user is on a clean `main` (never disturb uncommitted work on another branch — ask if dirty).
   - `git merge --no-ff origin/fix/bug-<id>-<slug>`
   - Offer to push `main` and delete the merged `fix/bug-*` branch (`git push origin --delete fix/bug-<id>-<slug>`).
