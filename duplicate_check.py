"""
duplicate_check.py — warns when a manuscript has been processed before.

Matches on the *content* of the document text, not the filename, so a file
renamed between submissions is still caught. Every processed run is recorded
in the same SQLite database used by ai_review.py.

Fails open by design: if anything goes wrong, QC proceeds normally with no
warning rather than blocking an editor.
"""

import hashlib
import logging
import sqlite3
from datetime import datetime
from pathlib import Path

from docx import Document

logger = logging.getLogger(__name__)


def _ensure_table(conn):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS processed_runs (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            content_hash  TEXT,
            filename      TEXT,
            article_type  TEXT,
            timestamp     TEXT
        )
    """)
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_processed_hash ON processed_runs(content_hash)"
    )


def compute_hash(docx_path: str) -> str:
    """SHA-256 of the normalised body text — rename-proof, formatting-tolerant."""
    doc = Document(docx_path)
    text = "\n".join(p.text.strip() for p in doc.paragraphs if p.text.strip())
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    text += "\n" + cell.text.strip()
    normalised = " ".join(text.split()).lower()
    return hashlib.sha256(normalised.encode("utf-8")).hexdigest()


def check_duplicate(docx_path: str, db_path: str) -> dict:
    """
    Returns:
        {is_duplicate: bool, hash: str, previous: list[(filename, article_type, timestamp)]}
    """
    result = {"is_duplicate": False, "hash": "", "previous": []}
    try:
        content_hash = compute_hash(docx_path)
        result["hash"] = content_hash

        Path(db_path).parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(db_path)
        _ensure_table(conn)
        rows = conn.execute(
            "SELECT filename, article_type, timestamp FROM processed_runs "
            "WHERE content_hash = ? ORDER BY timestamp DESC LIMIT 5",
            (content_hash,),
        ).fetchall()
        conn.close()

        if rows:
            result["is_duplicate"] = True
            result["previous"] = rows
    except Exception as e:
        logger.warning(f"[Duplicate Check] Skipped: {e}")
    return result


def record_run(content_hash: str, filename: str, article_type: str, db_path: str):
    """Log this run so future submissions of the same content are flagged."""
    try:
        if not content_hash:
            return
        Path(db_path).parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(db_path)
        _ensure_table(conn)
        conn.execute(
            "INSERT INTO processed_runs (content_hash, filename, article_type, timestamp) "
            "VALUES (?, ?, ?, ?)",
            (content_hash, filename, article_type, datetime.utcnow().isoformat()),
        )
        conn.commit()
        conn.close()
    except Exception as e:
        logger.warning(f"[Duplicate Check] Could not record run: {e}")


def format_warning(dup: dict) -> str:
    if not dup.get("is_duplicate"):
        return ""
    lines = ["This manuscript has been processed before:"]
    for filename, article_type, ts in dup["previous"]:
        stamp = ts.split("T")[0] if "T" in ts else ts
        lines.append(f"  - {filename} ({article_type}) on {stamp}")
    lines.append("Check whether this is a resubmission before sending QC comments to the author.")
    return "\n".join(lines)
