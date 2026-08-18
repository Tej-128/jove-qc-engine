"""
ai_review.py — Layer 0 AI Comment Review
Reads balloon comments from a QC-commented .docx, calls OpenAI,
removes false positives, and logs every decision to SQLite.
"""

import os
import json
import shutil
import zipfile
import tempfile
import re
import sqlite3
import logging
from pathlib import Path
from datetime import datetime
from typing import Optional

logger = logging.getLogger(__name__)

try:
    from lxml import etree as ET
    LXML = True
except ImportError:
    import xml.etree.ElementTree as ET
    LXML = False

W   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WNS = f"{{{W}}}"

RULE_LIBRARY_PATH = Path(__file__).parent / "jove_rule_library_v2.md"


def _load_rule_library() -> str:
    if RULE_LIBRARY_PATH.exists():
        return RULE_LIBRARY_PATH.read_text(encoding="utf-8")
    return "No rule library found. Default to Keep when uncertain."


# =============================================================================
# STEP 1 — EXTRACT COMMENTS WITH CONTEXT
# =============================================================================

def _extract_comments_with_context(docx_path: str) -> list:
    comments = []
    with zipfile.ZipFile(docx_path, "r") as z:
        if "word/comments.xml" not in z.namelist():
            return []
        comments_xml = z.read("word/comments.xml")
        document_xml = z.read("word/document.xml")

    c_root = ET.fromstring(comments_xml)
    d_root = ET.fromstring(document_xml)

    comment_map = {}
    for el in c_root.findall(f".//{WNS}comment"):
        cid    = el.get(f"{WNS}id")
        texts  = el.findall(f".//{WNS}t")
        full   = "".join((t.text or "") for t in texts).strip()
        author = el.get(f"{WNS}author", "JoVE QC")
        comment_map[cid] = {"id": cid, "author": author, "text": full}

    if not comment_map:
        return []

    paragraphs = d_root.findall(f".//{WNS}p")
    para_texts = []
    for p in paragraphs:
        runs = p.findall(f".//{WNS}t")
        para_texts.append("".join((r.text or "") for r in runs).strip())

    comment_para_map = {}
    for i, p in enumerate(paragraphs):
        for ref in p.findall(f".//{WNS}commentRangeStart"):
            cid = ref.get(f"{WNS}id")
            if cid:
                comment_para_map[cid] = i

    for cid, meta in comment_map.items():
        para_idx = comment_para_map.get(cid)
        if para_idx is not None:
            start   = max(0, para_idx - 1)
            end     = min(len(para_texts), para_idx + 2)
            context = " | ".join(p for p in para_texts[start:end] if p)
        else:
            context = ""
        comments.append({
            "id":      cid,
            "author":  meta["author"],
            "text":    meta["text"],
            "context": context[:500],
        })

    return comments


# =============================================================================
# STEP 2 — CALL OPENAI
# =============================================================================

SYSTEM_PROMPT = """You are an expert editorial QC reviewer for JoVE (Journal of Visualized Experiments).

Your task is to review formatting comments automatically added to a manuscript by a rule-based QC engine.
For each comment decide:
- KEEP: The comment is correct and the author should address it
- REMOVE: The comment is a false positive and should be deleted

RULE LIBRARY:
{rule_library}

DECISION RULES:
1. Default to KEEP when uncertain. Only REMOVE when confident the flag is wrong.
2. Read the surrounding paragraph context carefully before deciding.
3. Use the false positive patterns documented in the rule library.
4. Editor override instructions (if any) take priority over the rule library.

{extra_block}

Return ONLY a valid JSON array. No preamble, no markdown. Example:
[
  {{"id": "1", "decision": "KEEP", "reason": "Title is 162 chars, exceeds 150 limit"}},
  {{"id": "2", "decision": "REMOVE", "reason": "nm is nanometer here (length context), not nanomolar"}}
]"""


def _call_openai(api_key: str, comments: list, extra_instructions: str = "", model: str = "gpt-4o") -> list:
    from openai import OpenAI
    client = OpenAI(api_key=api_key)

    rule_library = _load_rule_library()
    extra_block  = f"EDITOR OVERRIDE INSTRUCTIONS:\n{extra_instructions.strip()}" if extra_instructions.strip() else ""

    system = SYSTEM_PROMPT.format(rule_library=rule_library, extra_block=extra_block)

    lines = []
    for c in comments:
        lines.append(f"Comment ID {c['id']}:")
        lines.append(f"  Rule fired: {c['text']}")
        lines.append(f"  Context: {c['context'] or '(none)'}")
        lines.append("")
    user_msg = "\n".join(lines)

    response = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": system},
            {"role": "user",   "content": user_msg},
        ],
        temperature=0.1,
    )

    raw = response.choices[0].message.content.strip()
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, list):
            return parsed
        for key in ("decisions", "comments", "results", "data"):
            if key in parsed and isinstance(parsed[key], list):
                return parsed[key]
        return []
    except json.JSONDecodeError:
        match = re.search(r"\[.*\]", raw, re.DOTALL)
        if match:
            return json.loads(match.group(0))
        raise ValueError(f"Could not parse OpenAI response:\n{raw[:300]}")


# =============================================================================
# STEP 3 — REMOVE COMMENTS FROM DOCX
# =============================================================================

def _find_parent(root, child):
    if LXML:
        return child.getparent()
    parent_map = {c: p for p in root.iter() for c in p}
    return parent_map.get(child)


def _remove_comments_from_docx(docx_path: str, ids_to_remove: set, output_path: str):
    tmp = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            z.extractall(tmp)

        word_dir     = os.path.join(tmp, "word")
        comments_xml = os.path.join(word_dir, "comments.xml")
        document_xml = os.path.join(word_dir, "document.xml")

        if not os.path.exists(comments_xml):
            shutil.copy2(docx_path, output_path)
            return

        if LXML:
            c_tree = ET.parse(comments_xml)
            d_tree = ET.parse(document_xml)
        else:
            c_tree = ET.parse(comments_xml)
            d_tree = ET.parse(document_xml)

        c_root = c_tree.getroot()
        d_root = d_tree.getroot()

        for el in c_root.findall(f".//{WNS}comment"):
            if el.get(f"{WNS}id") in ids_to_remove:
                p = _find_parent(c_root, el)
                if p is not None:
                    p.remove(el)

        for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
            for el in d_root.findall(f".//{WNS}{tag}"):
                if el.get(f"{WNS}id") in ids_to_remove:
                    p = _find_parent(d_root, el)
                    if p is not None:
                        p.remove(el)

        if LXML:
            c_tree.write(comments_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
            d_tree.write(document_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
        else:
            c_tree.write(comments_xml, xml_declaration=True, encoding="UTF-8")
            d_tree.write(document_xml, xml_declaration=True, encoding="UTF-8")

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for root_dir, _, files in os.walk(tmp):
                for fname in files:
                    full    = os.path.join(root_dir, fname)
                    arcname = os.path.relpath(full, tmp)
                    zout.write(full, arcname)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# =============================================================================
# STEP 4 — LOG DECISIONS TO SQLITE
# =============================================================================

def _log_decisions_to_db(run_id: str, comments: list, decisions: list, db_path: str):
    """Log every AI Keep/Remove decision to SQLite for learning."""
    try:
        conn = sqlite3.connect(db_path)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS ai_review_log (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                run_id        TEXT,
                comment_id    TEXT,
                rule_text     TEXT,
                context       TEXT,
                decision      TEXT,
                reason        TEXT,
                timestamp     TEXT
            )
        """)

        comment_map  = {c["id"]: c for c in comments}
        decision_map = {str(d.get("id", "")): d for d in decisions}
        now          = datetime.utcnow().isoformat()

        rows = []
        for cid, comment in comment_map.items():
            d = decision_map.get(cid, {})
            rows.append((
                run_id,
                cid,
                comment.get("text", "")[:500],
                comment.get("context", "")[:500],
                d.get("decision", "KEEP"),
                d.get("reason", "No AI decision — defaulted to Keep")[:500],
                now,
            ))

        conn.executemany("""
            INSERT INTO ai_review_log
                (run_id, comment_id, rule_text, context, decision, reason, timestamp)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, rows)
        conn.commit()
        conn.close()
        logger.info(f"[AI Review] Logged {len(rows)} decisions to SQLite.")
    except Exception as e:
        logger.warning(f"[AI Review] Failed to log decisions: {e}")


# =============================================================================
# STEP 5 — VALIDATE XML
# =============================================================================

def _validate_docx(docx_path: str) -> bool:
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            for fname in ("word/comments.xml", "word/document.xml"):
                if fname in z.namelist():
                    ET.fromstring(z.read(fname))
        return True
    except Exception:
        return False


# =============================================================================
# MAIN ENTRY POINT
# =============================================================================

def run_ai_review(
    docx_path: str,
    api_key: str,
    extra_instructions: str = "",
    model: str = "gpt-4o",
    run_id: str = "",
    db_path: str = "",
) -> dict:
    """
    Main entry point called by pipeline.py.

    Returns:
        {
            output_path:   str  — path to cleaned docx,
            removed:       int  — comments removed,
            kept:          int  — comments kept,
            warning:       str  — non-empty if something went wrong,
            rollback_path: str  — pre-removal version always saved
        }
    """
    rollback_path = docx_path.replace(".docx", "_PRE_AI_ROLLBACK.docx")
    shutil.copy2(docx_path, rollback_path)

    result = {
        "output_path":   docx_path,
        "removed":       0,
        "kept":          0,
        "warning":       "",
        "rollback_path": rollback_path,
    }

    # Extract comments
    comments = _extract_comments_with_context(docx_path)
    if not comments:
        result["warning"] = "No comments found — AI review skipped."
        return result

    logger.info(f"[AI Review] {len(comments)} comment(s) found. Calling OpenAI...")

    # Call OpenAI
    try:
        decisions = _call_openai(api_key, comments, extra_instructions, model)
    except Exception as e:
        result["warning"] = f"OpenAI call failed: {e}. Original document returned."
        logger.error(f"[AI Review] OpenAI error: {e}")
        return result

    # Log to SQLite
    if db_path and os.path.exists(os.path.dirname(db_path)):
        _log_decisions_to_db(run_id, comments, decisions, db_path)

    # Determine IDs to remove
    ids_to_remove   = set()
    decision_map    = {str(d.get("id", "")): d for d in decisions}
    for c in comments:
        d = decision_map.get(c["id"], {})
        if d.get("decision", "KEEP").upper() == "REMOVE":
            ids_to_remove.add(c["id"])
            logger.info(f"  [REMOVE] {c['id']}: {d.get('reason','')}")
        else:
            result["kept"] += 1
            logger.info(f"  [KEEP]   {c['id']}: {d.get('reason', 'default Keep')}")

    result["removed"] = len(ids_to_remove)

    if not ids_to_remove:
        return result

    # Remove comments
    output_path = docx_path.replace(".docx", "_AI_reviewed.docx")
    try:
        _remove_comments_from_docx(docx_path, ids_to_remove, output_path)
    except Exception as e:
        result["warning"] = f"Comment removal failed: {e}. Original returned."
        return result

    # Validate
    if not _validate_docx(output_path):
        result["warning"] = "XML validation failed after removal. Pre-removal version returned."
        shutil.copy2(rollback_path, output_path)

    result["output_path"] = output_path
    logger.info(f"[AI Review] Done. {result['removed']} removed, {result['kept']} kept.")
    return result