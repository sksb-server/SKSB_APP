#!/usr/bin/env python3
"""SKSB statutory regulation watcher (Phase 3).

Fetches official Malaysian statutory source pages, detects content changes by
normalized SHA-256 hash, and drafts PENDING rows in
``<schema>.payroll_statutory_proposals``.

Safety contract: this worker NEVER writes to ``payroll_statutory_configs``.
Approval and activation happen only through the Portal/DB review workflow.
"""

from __future__ import annotations

import argparse
import hashlib
import html
import json
import logging
import os
import re
import sys
import urllib.error  # noqa: F401  (re-exported for callers/tests catching URLError)
import urllib.request
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Callable, Optional

log = logging.getLogger("statutory_watcher")

DEFAULT_CHANGE_TYPE = "CODE_OR_FORMAT_CHANGE"
TEXT_CONTENT_TYPES = frozenset({"text/html", "text/plain"})
USER_AGENT = "SKSB-StatutoryWatcher/1.0"
REQUIRED_SOURCE_KEYS = ("id", "scheme", "residency_group", "url")
PROPOSAL_COLUMNS = (
    "scheme",
    "residency_group",
    "effective_from",
    "proposed_params",
    "change_type",
    "diff_summary",
    "source_url",
    "source_hash",
    "remarks",
)
# Placeholders: effective_from and proposed_params are explicitly cast so that
# text parameters bind to date/jsonb columns.
_PROPOSAL_PLACEHOLDERS = (
    "%s",
    "%s",
    "%s::date",
    "%s::jsonb",
    "%s",
    "%s",
    "%s",
    "%s",
    "%s",
)
_SCHEMA_RE = re.compile(r"[a-z_][a-z0-9_]*")
_SCRIPT_STYLE_RE = re.compile(r"<(script|style)\b[^>]*>.*?</\1\s*>", re.IGNORECASE | re.DOTALL)
_TAG_RE = re.compile(r"<[^>]+>")
_WS_RE = re.compile(r"\s+")


# ---------------------------------------------------------------------------
# Content normalization & hashing
# ---------------------------------------------------------------------------

def normalize_content(raw_bytes: bytes, content_type: str) -> bytes:
    """Return a stable representation of fetched content.

    Text (``text/html`` / ``text/plain``): decode UTF-8 (ignoring bad bytes),
    drop ``<script>``/``<style>`` blocks and tags, unescape entities, collapse
    whitespace. Anything else (PDF, binary) is returned unchanged.
    """
    ctype = (content_type or "").split(";", 1)[0].strip().lower()
    if ctype not in TEXT_CONTENT_TYPES:
        return raw_bytes
    text = raw_bytes.decode("utf-8", errors="ignore")
    text = _SCRIPT_STYLE_RE.sub(" ", text)
    text = _TAG_RE.sub(" ", text)
    text = html.unescape(text)
    text = _WS_RE.sub(" ", text).strip()
    return text.encode("utf-8")


def compute_hash(normalized: bytes) -> str:
    """SHA-256 hex digest of normalized content."""
    return hashlib.sha256(normalized).hexdigest()


# ---------------------------------------------------------------------------
# State persistence
# ---------------------------------------------------------------------------

def load_state(path: Path) -> dict:
    """Load per-source state. Missing or unreadable file yields an empty state."""
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        log.warning("State file %s unreadable (%s); starting with empty state", path, exc)
        return {}
    return data if isinstance(data, dict) else {}


def save_state(path: Path, state: dict) -> None:
    """Atomically write state JSON (write to temp file, then replace)."""
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(state, indent=2, sort_keys=True), encoding="utf-8")
    tmp.replace(path)


# ---------------------------------------------------------------------------
# Source configuration
# ---------------------------------------------------------------------------

def load_sources(path: Path) -> list[dict[str, Any]]:
    """Load and validate the sources JSON array."""
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        raise ValueError("sources file must contain a JSON array")
    for entry in data:
        if not isinstance(entry, dict):
            raise ValueError("each source must be a JSON object")
        missing = [k for k in REQUIRED_SOURCE_KEYS if not entry.get(k)]
        if missing:
            raise ValueError(f"source {entry.get('id', '?')!r} missing keys: {missing}")
    return data


# ---------------------------------------------------------------------------
# Proposal construction
# ---------------------------------------------------------------------------

def _first_day_next_month(today: date) -> str:
    year, month = (today.year + 1, 1) if today.month == 12 else (today.year, today.month + 1)
    return date(year, month, 1).isoformat()


def build_proposal_row(
    source: dict,
    content_hash: str,
    effective_from: Optional[str] = None,
) -> dict:
    """Build a PENDING proposal row for a changed source."""
    change_type = source.get("change_type", DEFAULT_CHANGE_TYPE)
    if change_type == DEFAULT_CHANGE_TYPE:
        proposed_params: dict = {}
    else:
        proposed_params = dict(source.get("proposed_params") or {})
    url = source["url"]
    return {
        "scheme": source["scheme"],
        "residency_group": source["residency_group"],
        "effective_from": effective_from or _first_day_next_month(date.today()),
        "proposed_params": proposed_params,
        "change_type": change_type,
        "diff_summary": (
            f"Official source content changed ({source['id']}); "
            "manual review of statutory rates required."
        ),
        "source_url": url,
        "source_hash": content_hash,
        "remarks": (
            f"Auto-drafted by statutory watcher [{source['id']}]. "
            "Verify against the official source before approval."
        ),
    }


def insert_proposal(conn: Any, row: dict, schema: str = "public") -> bool:
    """Insert a PENDING proposal. Returns True if inserted, False if deduped.

    Never touches ``payroll_statutory_configs``.
    """
    if not isinstance(schema, str) or not _SCHEMA_RE.fullmatch(schema):
        raise ValueError(f"invalid schema name: {schema!r}")
    proposed_params = row.get("proposed_params") or {}
    values = (
        row["scheme"],
        row["residency_group"],
        row["effective_from"],
        json.dumps(proposed_params, sort_keys=True),
        row["change_type"],
        row["diff_summary"],
        row["source_url"],
        row["source_hash"],
        row["remarks"],
    )
    sql = (
        f"INSERT INTO {schema}.payroll_statutory_proposals "
        f"({', '.join(PROPOSAL_COLUMNS)}) "
        f"VALUES ({', '.join(_PROPOSAL_PLACEHOLDERS)}) "
        "ON CONFLICT DO NOTHING "
        "RETURNING proposal_id"
    )
    with conn.cursor() as cur:
        cur.execute(sql, values)
        return cur.fetchone() is not None


# ---------------------------------------------------------------------------
# Alerts (read-only; no inline keyboards)
# ---------------------------------------------------------------------------

def send_telegram_alert(text: str) -> bool:
    """Send a plain-text Telegram message if both env vars are set.

    Returns False (never raises) when unconfigured or on failure.
    """
    token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    if not token or not chat_id:
        return False
    payload = json.dumps(
        {"chat_id": chat_id, "text": text, "disable_web_page_preview": True}
    ).encode("utf-8")
    req = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/sendMessage",
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            ok = resp.status == 200
        if not ok:
            log.warning("Telegram alert returned non-200 status")
        return ok
    except Exception as exc:  # alerting must never crash the watcher
        log.warning("Telegram alert failed: %s", type(exc).__name__)
        return False


# ---------------------------------------------------------------------------
# Fetching & DB connection
# ---------------------------------------------------------------------------

def fetch_source(url: str, timeout: float) -> tuple[bytes, str]:
    """GET a source URL. Returns (raw_bytes, content_type_without_params)."""
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": USER_AGENT,
            "Accept": "text/html,application/pdf;q=0.9,*/*;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        ctype = resp.headers.get_content_type()
        return resp.read(), ctype


def open_connection(database_url: str) -> Any:
    """Open a DB connection using psycopg v3, falling back to psycopg2."""
    try:
        import psycopg
    except ImportError:
        try:
            import psycopg2
        except ImportError as exc:
            raise RuntimeError("Install psycopg[binary]>=3.2 (or psycopg2)") from exc
        return psycopg2.connect(database_url)
    return psycopg.connect(database_url)


# ---------------------------------------------------------------------------
# Core run
# ---------------------------------------------------------------------------

def _safe_rollback(conn: Any) -> None:
    try:
        conn.rollback()
    except Exception:
        log.debug("rollback failed", exc_info=True)


def run_once(
    sources: list[dict],
    state: dict,
    fetcher: Callable[[dict], tuple[bytes, str]],
    conn: Any = None,
    *,
    schema: str = "public",
    dry_run: bool = False,
    force: bool = False,
    notify: Optional[Callable[[str], bool]] = None,
) -> list[str]:
    """Check each enabled source once. Mutates ``state`` in place.

    Returns the list of source ids that failed (fetch or DB error). A failure
    in one source never stops the others; its state is left untouched so it is
    retried on the next run.
    """
    failures: list[str] = []
    checked_at = datetime.now(timezone.utc).isoformat(timespec="seconds")

    for source in sources:
        sid = source["id"]
        try:
            raw, ctype = fetcher(source)
        except Exception as exc:
            log.error("[%s] fetch failed: %s", sid, exc)
            failures.append(sid)
            continue

        digest = compute_hash(normalize_content(raw, ctype))
        previous = (state.get(sid) or {}).get("hash")

        if previous == digest and not force:
            log.info("[%s] unchanged", sid)
            state[sid] = {**(state.get(sid) or {}), "checked_at": checked_at}
            continue

        if previous is None:
            reason = "first observation"
        elif previous == digest:
            reason = "forced"
        else:
            reason = "content changed"

        row = build_proposal_row(source, digest)
        if dry_run:
            log.info(
                "[%s] dry-run (%s): would draft %s proposal effective %s",
                sid, reason, row["scheme"], row["effective_from"],
            )
            continue

        try:
            inserted = insert_proposal(conn, row, schema)
            conn.commit()
        except Exception as exc:
            log.error("[%s] proposal insert failed: %s", sid, exc)
            _safe_rollback(conn)
            failures.append(sid)
            continue

        state[sid] = {"hash": digest, "checked_at": checked_at}
        if inserted:
            log.info("[%s] drafted PENDING proposal (%s)", sid, reason)
            if notify is not None:
                notify(
                    f"SKSB statutory watcher: new PENDING proposal [{sid}] "
                    f"{row['scheme']} ({row['residency_group']}), "
                    f"effective {row['effective_from']}. Review in Portal. "
                    f"Source: {row['source_url']}"
                )
        else:
            log.info("[%s] proposal already exists (deduped)", sid)

    return failures


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="SKSB statutory regulation watcher (drafts PENDING proposals only).")
    p.add_argument("--sources", default="sources.json", help="Path to sources JSON array")
    p.add_argument("--state-file", default="state.json", help="Path to state JSON")
    p.add_argument("--schema", default="public", help="DB schema containing payroll_statutory_proposals")
    p.add_argument("--dry-run", action="store_true", help="Fetch and hash only; no DB writes, no state save")
    p.add_argument("--force", action="store_true", help="Draft a proposal even if the hash is unchanged")
    p.add_argument("--timeout", type=float, default=25.0, help="HTTP timeout in seconds")
    return p


def main(argv: Optional[list[str]] = None) -> int:
    args = build_arg_parser().parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

    if not _SCHEMA_RE.fullmatch(args.schema):
        log.error("invalid --schema %r", args.schema)
        return 2

    database_url = ""
    if not args.dry_run:
        database_url = os.environ.get("DATABASE_URL", "").strip()
        if not database_url:
            log.error("DATABASE_URL is not set (use --dry-run to test without a database)")
            return 2

    try:
        sources = load_sources(Path(args.sources))
    except (OSError, ValueError) as exc:
        log.error("cannot load sources file %s: %s", args.sources, exc)
        return 2

    enabled = [s for s in sources if s.get("enabled", True)]
    state_path = Path(args.state_file)
    state = load_state(state_path)
    conn = None
    try:
        if not args.dry_run:
            conn = open_connection(database_url)
        failures = run_once(
            enabled,
            state,
            lambda s: fetch_source(s["url"], args.timeout),
            conn,
            schema=args.schema,
            dry_run=args.dry_run,
            force=args.force,
            notify=None if args.dry_run else send_telegram_alert,
        )
    except Exception as exc:
        log.error("watcher aborted: %s", exc)
        return 1
    finally:
        if conn is not None:
            conn.close()

    if not args.dry_run:
        save_state(state_path, state)

    if failures:
        log.error("completed with failures: %s", ", ".join(failures))
        return 1
    log.info("completed: %d source(s) checked", len(enabled))
    return 0


if __name__ == "__main__":
    sys.exit(main())
