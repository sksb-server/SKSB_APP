---
trigger: model_decision
description: >-
  Auto-maintained index of pinned and active roadmap/architecture conversations
  in SKSB_App, plus a compact topical directory of archived architecture and
  pending follow-up conversations so agents retain historical context. Load when
  planning features, checking ongoing SKSB_App initiatives, or aligning new work
  with pinned strategic decisions.
---

# SKSB_App Pinned & Active Context Index

*Last synced: 2026-12-29 (manual cleanup — 63 stale/one-off chats archived across all projects; 45 active kept).*

## Pinned Conversations
- **[SQL Payroll Alternatives and Migration](conversation://4663f556-0c73-4b27-9353-2e038628d67b)** (`roadmap-erp`)
- **[Compact Conversation History Management](conversation://c00c90f0-3545-419a-bbf8-85a3fd45b29e)** (`ops-git`)
- **[Code Audit Run](conversation://294b9965-141a-49b9-aaa9-029eb8100587)** (`ops-git`)
- **[Inventory Tracking In Projects](conversation://7bc11e98-7609-449a-9262-b62b4a8e755d)** (`roadmap-erp`)
- **[Automating Odometer Data Import](conversation://3a7272ad-f6b3-4e1d-9dad-8978a17b101f)** (`vehicle-manager`) — Waiting on forwarding odometer emails to user's email for automated import.

## Pending Follow-Ups (Archived on 2026-12-23, Query Transcripts If Resumed)
- **[AI History Functionality and Triggers](conversation://a96acef8-6e44-47ae-abbe-d37b33f78bef)** (`core-ui`) — `SKSB_App` + `sksb-server` `[Partial]` badge changes compiled cleanly (`0` errors); awaiting deploy go-ahead.
- **[Remove Batch From History](conversation://7c9b646d-992b-4c54-bc0c-9086baa00737)** (`core-ui`) — Fix built into `Core.dll`; Excel was still running pre-fix `ProjectManager-AddIn64.xll` (verify after restart/rebuild).
- **[Schedule Manager Error Troubleshooting](conversation://14544a54-ac9f-428f-9d6c-7fd883e8eece)** (`schedule-manager`) — `42` rows in `daily_project_schedules.workers` (`'SUKERY BIN BIDIN'`) needed manual `psql` `UPDATE` (MCP role is read-only on `public`).
- **[Fix Duty Sheet Errors](conversation://bb9e322c-169b-4e61-bc2b-193aa830ca5e)** (`schedule-manager`) — `3` manual Excel fixes needed on `Project Schedule` (including duplicate `TACHANAMOORTHI A/L RAJENDRA` in Day Work slot 4).
- **[Add Review Status To Staff Sheet](conversation://a7167cf8-bb35-4298-b6a3-dcc51f049842)** (`staff-manager`) — `review_status` is wired in DB schema and `StaffRecord` model, still hidden from `All Staffs` Excel sheet.
- **[Unified Data Pipeline Strategy](conversation://f77b7209-6e76-4849-8379-6499ddc2e19b)** (`core-ui`, `roadmap-erp`) — Incomplete tail / no final planner reply.

## Consolidated Archived Architecture Directory
*(All chats below are archived; link targets remain queryable via their `transcript.jsonl` if deeper history is needed.)*

### 1. ERP, SQL Accounting, Claim Manager & Roadmap
- Roadmap & adoption: [SKSB App Roadmap Integration](conversation://0231117c-bbc0-4030-b359-49b838edabc3), [App Pipeline Review and Adoption](conversation://b918d9c2-8e2d-4beb-9662-0a2f97d49a0a), [Roadmap Email Access Control Review](conversation://c88f47b3-8319-4ff3-b07f-0befd2c7f978)
- SQL Accounting / SDK & server: [SQL Account and Finance SDK Verification](conversation://fb305565-a234-4bd1-8026-cbe9c7c72954), [SQL SDK Bundle Recommendation](conversation://08260ed9-613b-4457-b275-7ea8fc56b880), [Server PC Selection for ERP](conversation://36704a53-288e-4720-b6df-b88bf8cc43a0), [Company Manager ERP Data Plan](conversation://798e776f-0086-4f96-afc5-6c452641ce83)
- Claim Manager: [Completeness Investigation](conversation://30b69bb6-2fc7-457d-b61f-df881131b34f), [Review And Improvements](conversation://84b9da31-9b65-4ea8-a50c-ff5ff39b1b3d), [Vs Project Manager](conversation://132573c4-4540-4780-8215-8cd55865bad9), [System Expansion](conversation://9bc0176b-c3ec-47ea-a881-70751052b7b4), [ERP Inspection](conversation://c3d1c05e-467a-4821-a616-8ee5ed234cc5), [Claim And Schedule SQL Integration](conversation://41935d53-c65e-438d-a242-9f01ff86b55e)

### 2. Project Manager, iJob, File Storage & AI Letters
- iJob & tracking: [Optimizing iJob Scheduling Workflow](conversation://e8ab9bff-83bc-45b7-aafe-9c861da3fa15), [Redesigning iJob Staging Architecture](conversation://d6685221-a34e-48a4-9cd4-23733016464c), [iJob Project Naming Convention](conversation://1d9751c3-cfda-4701-848b-97d6b1e5a098), [Internal Project Tracking Board Planning](conversation://6f770854-46f0-493d-a0fc-7833c8030de0)
- Storage, uploads & SQL: [Project Manager SQL Accounting Integration](conversation://d0dfbd28-f17c-459b-8d49-a9a415db4c96), [SQL Account Project Storage Inspection](conversation://76f4eb89-f29a-4850-aca5-2d8e54ce00b0), [Project Manager File Storage Plan](conversation://307212f7-4085-4687-b631-5bcd6227bc39), [Project Upload Pane Redesign](conversation://8e49419c-04b9-4447-a048-7b2d2b90b3be), [AI Project Letter Automation Architecture](conversation://5ead4719-7d07-4c90-84c5-e171a2a0f3c6)

### 3. Core UI, Vehicle Manager, Report Generator & Permissions
- Core & access: [Read-Only Manager Access Pipeline](conversation://bccca059-c312-443e-bdf4-aa1a131e972e), [Program Concurrent Edits Handling](conversation://d56776e5-0457-4623-86ef-701a593c6203), [Improving Upload Workflow Clarity](conversation://3699cf27-2094-4deb-aa62-a2b8eaee362c)
- Vehicle Manager: [Pipeline Investigation](conversation://3d0b3596-e0f9-4cca-bc2a-a649274b8ad6), [Cost Integration](conversation://7302d475-c89f-4e12-85b1-8ae5f62acb54)
- Report Generator: [Integrating Into sksb_App](conversation://2eb09e26-d61d-4069-9dcd-e1c01c1c072d), [And User Login Plan](conversation://cd5918a6-4e3a-48b1-8aac-66c7e2e98f2c), [AI Architecture Review](conversation://84163572-9790-42c0-9017-66948582de8f)

### 4. Telegram Bot, WhatsApp Migration & Todoist Integration
- Messaging & bot: [WhatsApp to Telegram Migration Strategy](conversation://19306bde-e207-4d66-bf64-6120b724d3d7), [WhatsApp SKSB App Development Plan](conversation://99391b48-dbfa-4d1c-97b9-8b486571e3cc), [ERP and Telegram Bot Setup](conversation://9452e316-7588-4a24-8306-b0679be3a142)
- Todoist: [Integration And App Planning](conversation://5641c6f7-e5be-427d-85e7-b6f6b7feb021), [Read Only User Phase](conversation://567e1b77-06e9-4976-b940-55ffcc55f606), [Solution Syncing Integration](conversation://8a35a9d1-59ee-4e37-bbe8-729f53dc9459)
