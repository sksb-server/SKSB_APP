# SKSB_App — Project Overrides

Project deltas on top of global **Antigravity ↔ Claude Code** and `multi-task-delegation`:

- **Protected Files & Commands:** Never directly edit `*.cs`, `*.csproj`, `*.slnx`, `*.sql`, `*.ps1`, or `*.xltx`, or run `dotnet build`, `dotnet clean`, or `publish.ps1`.
- **Trivial Edit Scope:** Single non-`Core` file (<20 lines) with no COM, Dapper/SQL, `*.csproj`/`*.slnx`, or `*.xltx` impact; verify via `dotnet build <Module>/<Module>.csproj -c Debug`.
- **Context Lookup:** Grep (never full-read) `CODEBASE_MAP.md`; read only relevant sections of `CLAUDE.md`, and use `sksb-db` / `sksb-erp` MCP tools first. Inspect `ui.en.json` / `tooltips.en.json` only during exploration; read the other 4 locales only when editing translations.
- **MCP Quick Signatures (skip reading schema JSONs):** `sksb-db.query({sql})`, `sksb-db.describe_table({table, schema?})`, `sksb-db.list_tables({schema?})`, `sksb-erp.query({db, sql})`. Always include `LIMIT` and batch related checks into 1 CTE/`UNION ALL` query.
- **Claude Hands:** `--allowedTools "Read,Edit,Write,Bash(dotnet build*)"`; verify `<Module>/<Module>.csproj -c Debug` (or `SKSB_App.slnx` when `Core`/multi-project changes). Stop if `.xll` is locked; report **Manual `.xltx` / DB Steps**.
- **Parallel Builds:** Use `Workspace: "share"` to avoid `Core/obj` and `.xll` locks. High-risk review: `Core/`, COM, Dapper/SQL.
