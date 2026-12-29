# SKSB Statutory Regulation Watcher (Phase 3)

Python worker that checks official Malaysian statutory source pages (EPF, SOCSO, EIS, HRD Corp levy, LHDN MTD/PCB) and **drafts `PENDING` rows** in `public.payroll_statutory_proposals`. It never writes to `payroll_statutory_configs`; a human approves proposals in the Portal.

Runs on `sksb-server` via a systemd timer (1st and 15th of each month, 09:00).

## Files
- `watcher.py` — fetch, normalize, hash, propose, alert
- `sources.json` — source list (`enabled`, `change_type`, etc.)
- `test_watcher.py` — offline pytest suite
- `sksb-statutory-watcher.service` / `.timer` — systemd units

## Prerequisites
- **Phase 1 migration applied** to `sksb_db` (creates `payroll_statutory_proposals`). Run DDL as `sksb_server`.
- Python 3.11+

## Setup (local dev)
```powershell
cd scripts\statutory_watcher
python -m venv venv
.\venv\Scripts\activate
pip install -r requirements.txt
```

## `.env` keys
```
DATABASE_URL=postgresql://USER:PASSWORD@HOST:5432/sksb_db
# Optional read-only alerts:
TELEGRAM_BOT_TOKEN=
TELEGRAM_CHAT_ID=
```

## Dry run (no DB writes, no state save)
```bash
python watcher.py --sources sources.json --state-file state.json --dry-run
```

## Tests
```bash
python -m pytest scripts/statutory_watcher/test_watcher.py -v
```

## systemd install (sksb-server)
```bash
sudo mkdir -p /home/sksb-server/statutory_watcher
sudo cp watcher.py sources.json requirements.txt /home/sksb-server/statutory_watcher/
sudo chown -R sksb-server:sksb-server /home/sksb-server/statutory_watcher
sudo -u sksb-server python3 -m venv /home/sksb-server/statutory_watcher/venv
sudo -u sksb-server /home/sksb-server/statutory_watcher/venv/bin/pip install -r /home/sksb-server/statutory_watcher/requirements.txt
sudo -u sksb-server nano /home/sksb-server/statutory_watcher/.env

sudo cp sksb-statutory-watcher.service sksb-statutory-watcher.timer /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable --now sksb-statutory-watcher.timer

# Manual run / logs
sudo systemctl start sksb-statutory-watcher.service
journalctl -u sksb-statutory-watcher.service -n 100
systemctl list-timers sksb-statutory-watcher.timer
```

## Notes
- URLs are official entry pages; `change_type` stays `CODE_OR_FORMAT_CHANGE` until structured feeds are verified.
- Exit code `1` means at least one source failed (others were still processed).
- Delete `state.json` to force re-baselining (each source then drafts one proposal).
