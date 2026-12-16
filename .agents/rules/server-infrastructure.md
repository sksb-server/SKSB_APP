---
trigger: model_decision
description: >-
  SKSB server infrastructure, SSH aliases (sksb-server, dmz-bot, erp-server),
  SKSB_Server (:5000) API source (/home/sksb-server/sksb_server), file vault
  roots (/srv/SKSB_Files), and build/deploy/journalctl commands. Load whenever
  inspecting, deploying, or troubleshooting remote servers, SSH, or :5000 APIs.
---

# SKSB Server Infrastructure (`192.168.30.20`)

## SSH Access (`~/.ssh/config`)
- **Main App & DB Server (`192.168.30.20`):** `ssh sksb-server` (alias `sksb-app-lnx`, user `sksbadmin`, key `~/.ssh/id_ed25519`, passwordless `sudo -n` available).
- **DMZ Bot Server (`192.168.40.10`):** `ssh dmz-bot` (`sksb-dmz-lnx`, user `sksbadmin`).
- **ERP Windows Servers:** `ssh erp-server` (`192.168.35.10`, user `SKSBAdmin`) and `ssh erp-server2` (`192.168.35.11`, user `sksb-`).

## `SKSB_Server` Backend API (`http://192.168.30.20:5000`)
- **Source code:** `/home/sksb-server/sksb_server` (owned by `sksb-server:sksb-server`; .NET 8 ASP.NET Core Web API, `SKSB_Server.csproj`).
  - `Controllers/`: `FileTreeController.cs`, `ProjectFilesController.cs`, `VehicleFilesController.cs`, `UpdateController.cs`
  - `Services/`: `FileTreeModels.cs`, `FileRoutingHelper.cs`, `ProjectFilePathBuilder.cs`, `FileValidationSanitizer.cs`, `FileAiEvaluationWorker.cs`
- **Published binary:** `/var/www/sksb_server/SKSB_Server.dll`
- **Systemd service:** `sksb-server.service` (`User=sksb-server`, `WorkingDirectory=/var/www/sksb_server`)
- **File storage roots:**
  - Release: `/srv/SKSB_Files`
  - Debug (`X-SKSB-Env: debug`): `/srv/SKSB_Files_Debug`
  - Trash: `/srv/SKSB_Trash`
- **Note:** `C:\Users\sksb-\Documents\GitHub\SKSBApp-Server` is the separate `iJobApi` / `ReportGenerator` repo, **not** the `:5000` `SKSB_Server` API.

## Build & Deploy (`sksb-server`)
Run as `sksb-server` (or preserve ownership `sksb-server:sksb-server`):
```bash
sudo -n -u sksb-server dotnet publish /home/sksb-server/sksb_server/SKSB_Server.csproj -c Release -o /var/www/sksb_server
sudo -n systemctl restart sksb-server.service
sudo -n systemctl status sksb-server.service --no-pager
```
Logs: `sudo -n journalctl -u sksb-server.service -n 50 --no-pager`
