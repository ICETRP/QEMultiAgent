"""SQLite persistence. Swap for Postgres when deploying to Render (free disk is ephemeral)."""
import json
import sqlite3
import uuid
from datetime import datetime, timezone

from . import config

SCHEMA = """
CREATE TABLE IF NOT EXISTS stories (
    id TEXT PRIMARY KEY,
    key TEXT, title TEXT, description TEXT, acceptance_criteria TEXT,
    source TEXT, base_url TEXT,
    testcases TEXT, coverage_gaps TEXT, script TEXT,
    created_at TEXT, updated_at TEXT
);
CREATE TABLE IF NOT EXISTS runs (
    id TEXT PRIMARY KEY,
    story_id TEXT, status TEXT,
    started_at TEXT, finished_at TEXT,
    summary TEXT, output TEXT, script TEXT, analysis TEXT
);
"""
JSON_FIELDS = {"testcases", "coverage_gaps", "summary"}


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _conn() -> sqlite3.Connection:
    conn = sqlite3.connect(config.DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init() -> None:
    with _conn() as c:
        c.executescript(SCHEMA)


def _row(row: sqlite3.Row | None) -> dict | None:
    if row is None:
        return None
    d = dict(row)
    for f in JSON_FIELDS & d.keys():
        d[f] = json.loads(d[f]) if d[f] else None
    return d


def _encode(fields: dict) -> dict:
    return {k: json.dumps(v) if k in JSON_FIELDS and v is not None else v for k, v in fields.items()}


# ---- stories ----
def create_story(key: str, title: str, description: str, acceptance_criteria: str, source: str) -> dict:
    sid = uuid.uuid4().hex[:8]
    now = _now()
    with _conn() as c:
        c.execute(
            "INSERT INTO stories (id, key, title, description, acceptance_criteria, source, created_at, updated_at)"
            " VALUES (?,?,?,?,?,?,?,?)",
            (sid, key or sid.upper(), title, description, acceptance_criteria, source, now, now),
        )
    return get_story(sid)


def list_stories() -> list[dict]:
    with _conn() as c:
        rows = c.execute("SELECT id, key, title, source, created_at FROM stories ORDER BY created_at DESC").fetchall()
    return [dict(r) for r in rows]


def get_story(sid: str) -> dict | None:
    with _conn() as c:
        return _row(c.execute("SELECT * FROM stories WHERE id=?", (sid,)).fetchone())


def update_story(sid: str, **fields) -> dict | None:
    fields = _encode(fields)
    fields["updated_at"] = _now()
    cols = ", ".join(f"{k}=?" for k in fields)
    with _conn() as c:
        c.execute(f"UPDATE stories SET {cols} WHERE id=?", (*fields.values(), sid))
    return get_story(sid)


def delete_story(sid: str) -> None:
    with _conn() as c:
        c.execute("DELETE FROM runs WHERE story_id=?", (sid,))
        c.execute("DELETE FROM stories WHERE id=?", (sid,))


# ---- runs ----
def create_run(story_id: str, script: str) -> dict:
    rid = uuid.uuid4().hex[:10]
    with _conn() as c:
        c.execute(
            "INSERT INTO runs (id, story_id, status, started_at, script) VALUES (?,?,?,?,?)",
            (rid, story_id, "running", _now(), script),
        )
    return get_run(rid)


def finish_run(rid: str, status: str, summary: dict, output: str) -> None:
    with _conn() as c:
        c.execute(
            "UPDATE runs SET status=?, finished_at=?, summary=?, output=? WHERE id=?",
            (status, _now(), json.dumps(summary), output, rid),
        )


def update_run(rid: str, **fields) -> None:
    fields = _encode(fields)
    cols = ", ".join(f"{k}=?" for k in fields)
    with _conn() as c:
        c.execute(f"UPDATE runs SET {cols} WHERE id=?", (*fields.values(), rid))


def get_run(rid: str) -> dict | None:
    with _conn() as c:
        return _row(c.execute("SELECT * FROM runs WHERE id=?", (rid,)).fetchone())


def list_runs(story_id: str) -> list[dict]:
    with _conn() as c:
        rows = c.execute(
            "SELECT id, status, started_at, finished_at, summary FROM runs WHERE story_id=? ORDER BY started_at DESC",
            (story_id,),
        ).fetchall()
    return [_row(r) for r in rows]
