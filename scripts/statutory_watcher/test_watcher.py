"""Offline unit tests for the statutory watcher. No network or database access."""

from __future__ import annotations

import hashlib
import json
import urllib.error
from datetime import date
from pathlib import Path
from unittest.mock import MagicMock

import pytest

import watcher


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _source(sid: str = "kwsp_epf_rates", **overrides) -> dict:
    base = {
        "id": sid,
        "scheme": "EPF",
        "residency_group": "LOCAL_UNDER_60",
        "url": "https://example.gov.my/rates",
        "change_type": "CODE_OR_FORMAT_CHANGE",
        "enabled": True,
    }
    base.update(overrides)
    return base


def _fetcher(mapping: dict):
    """Return a fetcher keyed by source id. Values may be (bytes, ctype) or an Exception."""

    def fetch(source: dict):
        value = mapping[source["id"]]
        if isinstance(value, Exception):
            raise value
        return value

    return fetch


def _hash_of(raw: bytes, ctype: str = "text/html") -> str:
    return watcher.compute_hash(watcher.normalize_content(raw, ctype))


def _mock_conn() -> MagicMock:
    return MagicMock(name="conn")


# ---------------------------------------------------------------------------
# normalize_content
# ---------------------------------------------------------------------------

def test_normalize_html_strips_scripts_styles_tags_and_whitespace():
    raw = (
        b"<html><head><style>p{color:red}</style><script>alert(1)</script></head>"
        b"<body><h1>EPF&nbsp;Rate</h1>\n\n  <p>  15%   </p></body></html>"
    )
    out = watcher.normalize_content(raw, "text/html")
    assert out == b"EPF Rate 15%"
    assert b"alert" not in out
    assert b"color" not in out
    assert b"<" not in out


def test_normalize_html_ignores_invalid_utf8_bytes():
    assert watcher.normalize_content(b"<p>ok\xff</p> text", "text/html") == b"ok text"


def test_normalize_handles_charset_parameter_and_plain_text():
    assert watcher.normalize_content(b"  a \n\n b\t c ", "text/plain; charset=utf-8") == b"a b c"


def test_normalize_pdf_returns_raw_bytes_unchanged():
    raw = b"%PDF-1.7\x00\xff<b>x</b>\r\n"
    assert watcher.normalize_content(raw, "application/pdf") == raw


def test_normalize_binary_returns_raw_bytes_unchanged():
    raw = b"\x00\x01\x02<script>keep</script>"
    assert watcher.normalize_content(raw, "application/octet-stream") == raw


# ---------------------------------------------------------------------------
# compute_hash
# ---------------------------------------------------------------------------

def test_compute_hash_is_sha256_hex_and_deterministic():
    digest = watcher.compute_hash(b"payload")
    assert digest == hashlib.sha256(b"payload").hexdigest()
    assert len(digest) == 64
    assert watcher.compute_hash(b"payload") == digest


def test_compute_hash_changes_with_any_content_change():
    assert watcher.compute_hash(b"rate 11%") != watcher.compute_hash(b"rate 12%")
    assert watcher.compute_hash(b"abc") != watcher.compute_hash(b"abc ")


# ---------------------------------------------------------------------------
# load_state / save_state
# ---------------------------------------------------------------------------

def test_state_round_trip_is_atomic(tmp_path: Path):
    path = tmp_path / "state.json"
    state = {"kwsp_epf_rates": {"hash": "abc", "checked_at": "2026-01-01T00:00:00+00:00"}}
    watcher.save_state(path, state)
    assert watcher.load_state(path) == state
    assert not (tmp_path / "state.json.tmp").exists()


def test_load_state_missing_file_returns_empty(tmp_path: Path):
    assert watcher.load_state(tmp_path / "missing.json") == {}


def test_load_state_corrupt_file_returns_empty(tmp_path: Path):
    path = tmp_path / "state.json"
    path.write_text("{not json", encoding="utf-8")
    assert watcher.load_state(path) == {}


# ---------------------------------------------------------------------------
# build_proposal_row
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    "today, expected",
    [
        (date(2026, 12, 29), "2027-01-01"),
        (date(2026, 1, 31), "2026-02-01"),
        (date(2026, 6, 15), "2026-07-01"),
    ],
)
def test_first_day_next_month(today, expected):
    assert watcher._first_day_next_month(today) == expected


def test_build_proposal_row_defaults():
    row = watcher.build_proposal_row(_source(), "f" * 64)
    assert row["scheme"] == "EPF"
    assert row["residency_group"] == "LOCAL_UNDER_60"
    assert row["effective_from"] == watcher._first_day_next_month(date.today())
    assert row["proposed_params"] == {}
    assert row["change_type"] == "CODE_OR_FORMAT_CHANGE"
    assert row["source_url"] == "https://example.gov.my/rates"
    assert row["source_hash"] == "f" * 64
    assert row["diff_summary"]
    assert row["remarks"]


def test_build_proposal_row_explicit_effective_from_and_default_change_type():
    source = _source()
    source.pop("change_type")
    row = watcher.build_proposal_row(source, "a" * 64, effective_from="2027-03-01")
    assert row["effective_from"] == "2027-03-01"
    assert row["change_type"] == "CODE_OR_FORMAT_CHANGE"
    assert row["proposed_params"] == {}


# ---------------------------------------------------------------------------
# insert_proposal
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    "bad_schema",
    ["public; DROP TABLE x", "Public", "", "1abc", "public.evil", "pub-lic", "public\n"],
)
def test_insert_proposal_rejects_invalid_schema(bad_schema):
    conn = _mock_conn()
    with pytest.raises(ValueError):
        watcher.insert_proposal(conn, watcher.build_proposal_row(_source(), "a" * 64), bad_schema)
    conn.cursor.assert_not_called()


def test_insert_proposal_uses_parameterized_insert_and_returns_true_when_inserted():
    conn = _mock_conn()
    cur = conn.cursor.return_value.__enter__.return_value
    cur.fetchone.return_value = (42,)
    row = watcher.build_proposal_row(_source(), "b" * 64)

    assert watcher.insert_proposal(conn, row, "public") is True

    sql, params = cur.execute.call_args.args
    assert "INSERT INTO public.payroll_statutory_proposals" in sql
    assert "ON CONFLICT DO NOTHING" in sql
    assert "RETURNING proposal_id" in sql
    # Values are bound, not interpolated into the SQL text.
    assert "EPF" not in sql
    assert "b" * 64 not in sql
    assert "EPF" in params
    assert "b" * 64 in params
    assert len(params) == len(watcher.PROPOSAL_COLUMNS)


def test_insert_proposal_returns_false_when_deduped():
    conn = _mock_conn()
    cur = conn.cursor.return_value.__enter__.return_value
    cur.fetchone.return_value = None
    assert watcher.insert_proposal(conn, watcher.build_proposal_row(_source(), "c" * 64)) is False


def test_insert_proposal_respects_custom_schema_and_serializes_params():
    conn = _mock_conn()
    cur = conn.cursor.return_value.__enter__.return_value
    cur.fetchone.return_value = (1,)
    row = watcher.build_proposal_row(_source(), "d" * 64)
    row["proposed_params"] = {"rate": 0.11}

    watcher.insert_proposal(conn, row, "staging")

    sql, params = cur.execute.call_args.args
    assert "INSERT INTO staging.payroll_statutory_proposals" in sql
    assert json.dumps({"rate": 0.11}, sort_keys=True) in params


def test_insert_proposal_never_mentions_configs_table():
    conn = _mock_conn()
    cur = conn.cursor.return_value.__enter__.return_value
    cur.fetchone.return_value = (1,)
    watcher.insert_proposal(conn, watcher.build_proposal_row(_source(), "e" * 64), "public")
    for call in cur.execute.call_args_list:
        assert "payroll_statutory_configs" not in call.args[0]
    assert "payroll_statutory_configs" not in watcher.PROPOSAL_COLUMNS
    assert "payroll_statutory_configs" not in watcher._PROPOSAL_PLACEHOLDERS


# ---------------------------------------------------------------------------
# run_once
# ---------------------------------------------------------------------------

@pytest.fixture
def fake_insert(monkeypatch):
    mock = MagicMock(return_value=True)
    monkeypatch.setattr(watcher, "insert_proposal", mock)
    return mock


def test_run_once_unchanged_hash_is_skipped(fake_insert):
    raw = b"<p>15%</p>"
    state = {"kwsp_epf_rates": {"hash": _hash_of(raw), "checked_at": "old"}}
    conn = _mock_conn()

    failures = watcher.run_once(
        [_source()], state, _fetcher({"kwsp_epf_rates": (raw, "text/html")}), conn
    )

    assert failures == []
    fake_insert.assert_not_called()
    conn.commit.assert_not_called()
    assert state["kwsp_epf_rates"]["hash"] == _hash_of(raw)
    assert state["kwsp_epf_rates"]["checked_at"] != "old"


def test_run_once_changed_hash_creates_proposal_and_updates_state(fake_insert):
    old_raw, new_raw = b"<p>11%</p>", b"<p>12%</p>"
    state = {"kwsp_epf_rates": {"hash": _hash_of(old_raw)}}
    conn = _mock_conn()
    notify = MagicMock(return_value=True)

    failures = watcher.run_once(
        [_source()],
        state,
        _fetcher({"kwsp_epf_rates": (new_raw, "text/html")}),
        conn,
        notify=notify,
    )

    assert failures == []
    fake_insert.assert_called_once()
    row = fake_insert.call_args.args[1]
    assert row["source_hash"] == _hash_of(new_raw)
    assert row["change_type"] == "CODE_OR_FORMAT_CHANGE"
    conn.commit.assert_called_once()
    assert state["kwsp_epf_rates"]["hash"] == _hash_of(new_raw)
    notify.assert_called_once()
    assert "kwsp_epf_rates" in notify.call_args.args[0]


def test_run_once_first_observation_drafts_proposal(fake_insert):
    state: dict = {}
    failures = watcher.run_once(
        [_source()], state, _fetcher({"kwsp_epf_rates": (b"<p>x</p>", "text/html")}), _mock_conn()
    )
    assert failures == []
    fake_insert.assert_called_once()
    assert state["kwsp_epf_rates"]["hash"] == _hash_of(b"<p>x</p>")


def test_run_once_fetch_error_is_isolated(fake_insert):
    state = {"perkeso_socso_rates": {"hash": "old-hash"}}
    sources = [
        _source("kwsp_epf_rates"),
        _source("perkeso_socso_rates", scheme="SOCSO"),
        _source("hrdcorp_levy", scheme="HRDF"),
    ]
    fetch = _fetcher(
        {
            "kwsp_epf_rates": urllib.error.URLError("timeout"),
            "perkeso_socso_rates": (b"<p>new</p>", "text/html"),
            "hrdcorp_levy": (b"<p>levy</p>", "text/html"),
        }
    )

    failures = watcher.run_once(sources, state, fetch, _mock_conn())

    assert failures == ["kwsp_epf_rates"]
    assert fake_insert.call_count == 2  # the other two sources still processed
    assert "kwsp_epf_rates" not in state  # failed source left untouched
    assert state["perkeso_socso_rates"]["hash"] == _hash_of(b"<p>new</p>")
    assert state["hrdcorp_levy"]["hash"] == _hash_of(b"<p>levy</p>")


def test_run_once_db_error_rolls_back_and_keeps_old_state(fake_insert):
    fake_insert.side_effect = RuntimeError("db down")
    state = {"kwsp_epf_rates": {"hash": "old"}}
    conn = _mock_conn()

    failures = watcher.run_once(
        [_source()], state, _fetcher({"kwsp_epf_rates": (b"<p>new</p>", "text/html")}), conn
    )

    assert failures == ["kwsp_epf_rates"]
    conn.rollback.assert_called_once()
    conn.commit.assert_not_called()
    assert state["kwsp_epf_rates"]["hash"] == "old"


def test_run_once_deduped_insert_updates_state_without_alert(fake_insert):
    fake_insert.return_value = False
    state: dict = {}
    notify = MagicMock(return_value=True)

    watcher.run_once(
        [_source()], state, _fetcher({"kwsp_epf_rates": (b"<p>z</p>", "text/html")}), _mock_conn(),
        notify=notify,
    )

    assert state["kwsp_epf_rates"]["hash"] == _hash_of(b"<p>z</p>")
    notify.assert_not_called()


def test_run_once_force_drafts_even_when_unchanged(fake_insert):
    raw = b"<p>same</p>"
    state = {"kwsp_epf_rates": {"hash": _hash_of(raw)}}
    watcher.run_once(
        [_source()], state, _fetcher({"kwsp_epf_rates": (raw, "text/html")}), _mock_conn(), force=True
    )
    fake_insert.assert_called_once()


def test_run_once_dry_run_writes_nothing(fake_insert):
    state = {"kwsp_epf_rates": {"hash": "old"}}
    failures = watcher.run_once(
        [_source()], state, _fetcher({"kwsp_epf_rates": (b"<p>new</p>", "text/html")}), None,
        dry_run=True,
    )
    assert failures == []
    fake_insert.assert_not_called()
    assert state["kwsp_epf_rates"]["hash"] == "old"


# ---------------------------------------------------------------------------
# send_telegram_alert
# ---------------------------------------------------------------------------

def test_telegram_returns_false_when_unconfigured(monkeypatch):
    monkeypatch.delenv("TELEGRAM_BOT_TOKEN", raising=False)
    monkeypatch.delenv("TELEGRAM_CHAT_ID", raising=False)
    urlopen = MagicMock()
    monkeypatch.setattr(watcher.urllib.request, "urlopen", urlopen)
    assert watcher.send_telegram_alert("hi") is False
    urlopen.assert_not_called()


def test_telegram_returns_false_on_network_error(monkeypatch):
    monkeypatch.setenv("TELEGRAM_BOT_TOKEN", "123:abc")
    monkeypatch.setenv("TELEGRAM_CHAT_ID", "999")
    monkeypatch.setattr(
        watcher.urllib.request, "urlopen", MagicMock(side_effect=urllib.error.URLError("boom"))
    )
    assert watcher.send_telegram_alert("hi") is False


def test_telegram_sends_plain_text_without_inline_keyboard(monkeypatch):
    monkeypatch.setenv("TELEGRAM_BOT_TOKEN", "123:abc")
    monkeypatch.setenv("TELEGRAM_CHAT_ID", "999")
    urlopen = MagicMock()
    urlopen.return_value.__enter__.return_value.status = 200
    monkeypatch.setattr(watcher.urllib.request, "urlopen", urlopen)

    assert watcher.send_telegram_alert("new proposal") is True

    req = urlopen.call_args.args[0]
    body = json.loads(req.data.decode("utf-8"))
    assert body["text"] == "new proposal"
    assert body["chat_id"] == "999"
    assert "reply_markup" not in body
    assert b"inline_keyboard" not in req.data
