# agent/telemetry.py
# =============================================================================
# Telemetry layer — logs every QCResult to a shared PostgreSQL database.
# Falls back to local SQLite automatically if no PostgreSQL URL is set.
#
# DB CONFIG (set ONE of these as environment variable):
#   QC_TELEMETRY_DB=postgresql://user:pass@host/dbname  ← team shared (Neon/cloud)
#   QC_TELEMETRY_DB=C:\path\to\local.db                ← local SQLite (testing only)
#   (unset)                                             ← auto-creates agent/qc_telemetry.db
#
# Verdict constants (used by compare_final.py):
#   VERDICT_CORRECT   = "CONFIRMED_CORRECT"
#   VERDICT_FALSE_POS = "FALSE_POSITIVE"
#   VERDICT_MISSED    = "MISSED_ERROR"
#   VERDICT_UNSURE    = "UNSURE"
# =============================================================================

from __future__ import annotations

import hashlib
import os
import re
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, List, Optional

# ---------------------------------------------------------------------------
# VERDICT CONSTANTS
# ---------------------------------------------------------------------------
VERDICT_CORRECT   = "CONFIRMED_CORRECT"
VERDICT_FALSE_POS = "FALSE_POSITIVE"
VERDICT_MISSED    = "MISSED_ERROR"
VERDICT_UNSURE    = "UNSURE"

# ---------------------------------------------------------------------------
# DB BACKEND DETECTION
# ---------------------------------------------------------------------------

def get_db_path() -> str:
    env = os.environ.get("QC_TELEMETRY_DB", "").strip()
    if env:
        return env
    return str(Path(__file__).parent / "qc_telemetry.db")


def _is_postgres(path: str) -> bool:
    return path.startswith("postgresql://") or path.startswith("postgres://")


# ---------------------------------------------------------------------------
# SCHEMA (parametric — ? for SQLite, %s for PostgreSQL)
# ---------------------------------------------------------------------------

_SCHEMA_SQLITE = """
PRAGMA journal_mode=WAL;

CREATE TABLE IF NOT EXISTS runs (
    run_id          TEXT PRIMARY KEY,
    timestamp       TEXT NOT NULL,
    article_id      TEXT NOT NULL,
    article_type    TEXT NOT NULL,
    docx_filename   TEXT NOT NULL,
    docx_sha256     TEXT,
    engine_version  TEXT NOT NULL DEFAULT '1.0',
    editor_used     INTEGER NOT NULL DEFAULT 0,
    total_results   INTEGER NOT NULL DEFAULT 0,
    total_fails     INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS decisions (
    decision_id         TEXT PRIMARY KEY,
    run_id              TEXT NOT NULL,
    article_id          TEXT NOT NULL,
    engine              TEXT NOT NULL,
    rule_id             TEXT NOT NULL,
    status              TEXT NOT NULL,
    para_index          INTEGER,
    anchor_token        TEXT,
    message             TEXT,
    raw_text_snippet    TEXT,
    fix_applied         INTEGER NOT NULL DEFAULT 0,
    fix_original        TEXT,
    fix_proposed        TEXT,
    timestamp           TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS verdicts (
    verdict_id      TEXT PRIMARY KEY,
    decision_id     TEXT NOT NULL,
    run_id          TEXT NOT NULL,
    article_id      TEXT NOT NULL,
    rule_id         TEXT NOT NULL,
    verdict         TEXT NOT NULL,
    source          TEXT NOT NULL DEFAULT 'compare_final',
    annotator       TEXT,
    timestamp       TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_decisions_run     ON decisions(run_id);
CREATE INDEX IF NOT EXISTS idx_decisions_rule    ON decisions(rule_id);
CREATE INDEX IF NOT EXISTS idx_decisions_article ON decisions(article_id);
CREATE INDEX IF NOT EXISTS idx_verdicts_rule     ON verdicts(rule_id);
CREATE INDEX IF NOT EXISTS idx_verdicts_article  ON verdicts(article_id);
"""

_SCHEMA_PG = """
CREATE TABLE IF NOT EXISTS runs (
    run_id          TEXT PRIMARY KEY,
    timestamp       TEXT NOT NULL,
    article_id      TEXT NOT NULL,
    article_type    TEXT NOT NULL,
    docx_filename   TEXT NOT NULL,
    docx_sha256     TEXT,
    engine_version  TEXT NOT NULL DEFAULT '1.0',
    editor_used     BOOLEAN NOT NULL DEFAULT FALSE,
    total_results   INTEGER NOT NULL DEFAULT 0,
    total_fails     INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS decisions (
    decision_id         TEXT PRIMARY KEY,
    run_id              TEXT NOT NULL,
    article_id          TEXT NOT NULL,
    engine              TEXT NOT NULL,
    rule_id             TEXT NOT NULL,
    status              TEXT NOT NULL,
    para_index          INTEGER,
    anchor_token        TEXT,
    message             TEXT,
    raw_text_snippet    TEXT,
    fix_applied         BOOLEAN NOT NULL DEFAULT FALSE,
    fix_original        TEXT,
    fix_proposed        TEXT,
    timestamp           TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS verdicts (
    verdict_id      TEXT PRIMARY KEY,
    decision_id     TEXT NOT NULL,
    run_id          TEXT NOT NULL,
    article_id      TEXT NOT NULL,
    rule_id         TEXT NOT NULL,
    verdict         TEXT NOT NULL,
    source          TEXT NOT NULL DEFAULT 'compare_final',
    annotator       TEXT,
    timestamp       TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_decisions_run     ON decisions(run_id);
CREATE INDEX IF NOT EXISTS idx_decisions_rule    ON decisions(rule_id);
CREATE INDEX IF NOT EXISTS idx_decisions_article ON decisions(article_id);
CREATE INDEX IF NOT EXISTS idx_verdicts_rule     ON verdicts(rule_id);
CREATE INDEX IF NOT EXISTS idx_verdicts_article  ON verdicts(article_id);
"""

# ---------------------------------------------------------------------------
# CONNECTION WRAPPERS
# ---------------------------------------------------------------------------

class _SQLiteConn:
    """Thin wrapper so SQLite and PostgreSQL share the same API surface."""

    def __init__(self, path: str):
        import sqlite3
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        self._conn = sqlite3.connect(path, timeout=10)
        self._conn.row_factory = sqlite3.Row

    def execute(self, sql: str, params=()):
        sql_adapted = sql  # SQLite uses ? natively
        return self._conn.execute(sql_adapted, params)

    def executemany(self, sql: str, rows):
        return self._conn.executemany(sql, rows)

    def executescript(self, sql: str):
        return self._conn.executescript(sql)

    def fetchall(self, sql: str, params=()):
        return self.execute(sql, params).fetchall()

    def commit(self):
        self._conn.commit()

    def close(self):
        self._conn.close()

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self._conn.commit()
        self._conn.close()


class _PGConn:
    """Thin wrapper around psycopg2 to match _SQLiteConn surface."""

    def __init__(self, dsn: str):
        import psycopg2
        import psycopg2.extras
        self._conn = psycopg2.connect(dsn)
        self._conn.autocommit = False
        self._cursor_factory = psycopg2.extras.RealDictCursor

    def _adapt(self, sql: str) -> str:
        """Convert SQLite ? placeholders to PostgreSQL %s."""
        return sql.replace("?", "%s")

    def execute(self, sql: str, params=()):
        cur = self._conn.cursor(cursor_factory=self._cursor_factory)
        cur.execute(self._adapt(sql), params or None)
        return cur

    def executemany(self, sql: str, rows):
        cur = self._conn.cursor()
        cur.executemany(self._adapt(sql), rows)
        return cur

    def executescript(self, sql: str):
        """Execute multiple statements (schema creation)."""
        cur = self._conn.cursor()
        for statement in sql.split(";"):
            s = statement.strip()
            if s:
                try:
                    cur.execute(s)
                except Exception:
                    self._conn.rollback()
                    raise
        self._conn.commit()
        return cur

    def fetchall(self, sql: str, params=()):
        cur = self.execute(sql, params)
        rows = cur.fetchall()
        # Convert RealDictRow to plain dict for uniform access
        return [dict(r) for r in rows]

    def commit(self):
        self._conn.commit()

    def close(self):
        self._conn.close()

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self._conn.commit()
        self._conn.close()


def _connect(db_path: Optional[str] = None):
    path = db_path or get_db_path()
    if _is_postgres(path):
        return _PGConn(path)
    return _SQLiteConn(path)


# ---------------------------------------------------------------------------
# SCHEMA INIT
# ---------------------------------------------------------------------------

def init_db(db_path: Optional[str] = None) -> None:
    """Create tables if they don't exist. Safe to call on every startup."""
    path = db_path or get_db_path()
    schema = _SCHEMA_PG if _is_postgres(path) else _SCHEMA_SQLITE
    with _connect(path) as conn:
        conn.executescript(schema)


# ---------------------------------------------------------------------------
# HELPERS
# ---------------------------------------------------------------------------

def _sha256(path: str) -> str:
    try:
        h = hashlib.sha256()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()
    except Exception:
        return ""


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _article_id_from_path(docx_path: str) -> str:
    stem = Path(docx_path).stem
    stem = re.sub(r"_QC_comments_added$",   "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"_AuthorSummary_\d+$",   "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"_Finalized_Draft$",     "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"_Copy.*$",              "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"_R\d+$",               "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"R\d+$",                "", stem, flags=re.IGNORECASE)
    return stem.strip("_- ")


def _engine_from_rule(rule_id: str) -> str:
    prefix_map = {
        "S1": "structural", "S3": "text_hygiene",
        "U2": "unit",       "C4": "citation",
        "R5": "reference",  "REFERENCE": "reference",
        "P7": "protocol",
    }
    for prefix, engine in prefix_map.items():
        if rule_id.upper().startswith(prefix):
            return engine
    return "unknown"


def _snippet(text: Optional[str], width: int = 300) -> Optional[str]:
    if not text:
        return None
    t = text.strip()
    return t[:width] + ("…" if len(t) > width else "")


# Duck-typed accessors (same pattern as run_master_engine.py)
def _status(r: Any) -> str:
    s = getattr(r, "status", None)
    if s is not None: return s
    p = getattr(r, "passed", None)
    if p is True:  return "PASS"
    if p is False: return "FAIL"
    return "FAIL"

def _check(r: Any) -> str:
    for a in ("check", "rule", "rule_id", "name"):
        v = getattr(r, a, None)
        if v is not None: return v
    return "unknown"

def _msg(r: Any) -> str:
    for a in ("message", "details"):
        v = getattr(r, a, None)
        if v is not None: return v
    return ""

def _para_idx(r: Any) -> Optional[int]:
    for a in ("anchor_para_index", "paragraph_idx"):
        v = getattr(r, a, None)
        if v is not None: return v
    return None


# ---------------------------------------------------------------------------
# PUBLIC API
# ---------------------------------------------------------------------------

def log_run(
    docx_path: str,
    article_type: str,
    results: List[Any],
    editor_used: bool = False,
    db_path: Optional[str] = None,
    doc=None,
) -> str:
    """
    Log one complete QC run. Returns the run_id (UUID).
    Called at the end of run_master_engine.main().
    """
    init_db(db_path)

    run_id     = str(uuid.uuid4())
    article_id = _article_id_from_path(docx_path)
    ts         = _now()

    para_texts: dict = {}
    if doc is not None:
        try:
            for i, p in enumerate(doc.paragraphs):
                para_texts[i] = (p.text or "").strip()
        except Exception:
            pass

    fails = sum(1 for r in results if _status(r) == "FAIL")

    with _connect(db_path) as conn:
        conn.execute(
            """INSERT INTO runs
               (run_id, timestamp, article_id, article_type, docx_filename,
                docx_sha256, editor_used, total_results, total_fails)
               VALUES (?,?,?,?,?,?,?,?,?)""",
            (run_id, ts, article_id, article_type,
             os.path.basename(docx_path),
             _sha256(docx_path),
             1 if editor_used else 0,
             len(results), fails)
        )
        conn.commit()

        rows = []
        for r in results:
            rule_id    = _check(r)
            status     = _status(r)
            para_idx   = _para_idx(r)
            anchor_tok = getattr(r, "anchor_token", None)
            message    = _msg(r)
            engine     = _engine_from_rule(rule_id)

            snippet = None
            if para_idx is not None and para_idx in para_texts:
                snippet = _snippet(para_texts[para_idx])
            elif anchor_tok:
                snippet = _snippet(anchor_tok)

            rows.append((
                str(uuid.uuid4()), run_id, article_id, engine,
                rule_id, status, para_idx, anchor_tok, message,
                snippet, 0, None, None, ts,
            ))

        conn.executemany(
            """INSERT INTO decisions
               (decision_id, run_id, article_id, engine, rule_id, status,
                para_index, anchor_token, message, raw_text_snippet,
                fix_applied, fix_original, fix_proposed, timestamp)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            rows
        )
        conn.commit()

    return run_id


def log_fix(run_id: str, rule_id: str, para_index: int,
            original: str, proposed: str, db_path: Optional[str] = None) -> None:
    """Update decision row when editor engine injects a tracked change."""
    with _connect(db_path) as conn:
        conn.execute(
            """UPDATE decisions
               SET fix_applied=1, fix_original=?, fix_proposed=?
               WHERE run_id=? AND rule_id=? AND para_index=?""",
            (original, proposed, run_id, rule_id, para_index)
        )
        conn.commit()


def get_run_decisions(run_id: str, db_path: Optional[str] = None) -> list:
    with _connect(db_path) as conn:
        rows = conn.fetchall(
            "SELECT * FROM decisions WHERE run_id=? ORDER BY para_index",
            (run_id,)
        )
    return rows


def get_article_runs(article_id: str, db_path: Optional[str] = None) -> list:
    with _connect(db_path) as conn:
        rows = conn.fetchall(
            "SELECT * FROM runs WHERE article_id=? ORDER BY timestamp DESC",
            (article_id,)
        )
    return rows


def write_verdict(
    decision_id: str,
    run_id: str,
    article_id: str,
    rule_id: str,
    verdict: str,
    source: str = "compare_final",
    annotator: Optional[str] = None,
    db_path: Optional[str] = None,
) -> None:
    with _connect(db_path) as conn:
        conn.execute(
            """INSERT INTO verdicts
               (verdict_id, decision_id, run_id, article_id, rule_id,
                verdict, source, annotator, timestamp)
               VALUES (?,?,?,?,?,?,?,?,?)""",
            (str(uuid.uuid4()), decision_id, run_id, article_id,
             rule_id, verdict, source, annotator, _now())
        )
        conn.commit()


def get_db_backend(db_path: Optional[str] = None) -> str:
    """Returns 'postgresql' or 'sqlite' — useful for status/debug output."""
    path = db_path or get_db_path()
    return "postgresql" if _is_postgres(path) else "sqlite"
