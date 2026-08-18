# agent/compare_final.py
# =============================================================================
# Final Document Comparison — THE primary learning signal.
#
# Run this ONCE when a document reaches final approved status.
# It compares the Pre-QC flags (stored in telemetry) against the final
# approved document and writes verdicts back to the DB.
#
# Usage:
#   python compare_final.py --article-id 69633 --final-doc path/to/final.docx
#   python compare_final.py --article-id 69633 --final-doc path/to/final.docx --annotator "Sarah"
#
# Verdict logic:
#   Rule fired in Pre-QC  +  text FIXED in final    → CONFIRMED_CORRECT
#   Rule fired in Pre-QC  +  text UNCHANGED in final → FALSE_POSITIVE (tagged for review)
#   Text CHANGED in final +  no rule fired           → MISSED_ERROR (queued for pattern miner)
# =============================================================================

from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional, Tuple

try:
    from docx import Document
except ImportError:
    print("ERROR: python-docx not installed. Run: pip install python-docx")
    sys.exit(1)

# Allow running as standalone script from agent/ or parent folder
_HERE = Path(__file__).parent
sys.path.insert(0, str(_HERE))

from telemetry import (
    VERDICT_CORRECT, VERDICT_FALSE_POS, VERDICT_MISSED,
    get_article_runs, get_run_decisions, write_verdict, init_db, get_db_path
)


# ---------------------------------------------------------------------------
# PARAGRAPH FINGERPRINTING
# ---------------------------------------------------------------------------

def _normalize_text(text: str) -> str:
    """
    Normalise a paragraph's text for fingerprint comparison.
    - Unicode → NFC
    - Strip leading/trailing whitespace
    - Collapse internal whitespace
    - Remove (Instructions) template artifacts
    - Normalise heading colons: "TITLE:" → "TITLE"
    - Lowercase for comparison only
    """
    t = unicodedata.normalize("NFC", text or "")
    t = re.sub(r"\(Instructions\)", "", t, flags=re.IGNORECASE)
    t = t.strip().rstrip(":")          # strip trailing colon from headings
    t = re.sub(r"\s+", " ", t)        # collapse whitespace
    return t.lower()


def _fingerprint(text: str, width: int = 80) -> str:
    """First `width` chars of normalised text — stable across minor edits."""
    return _normalize_text(text)[:width]


def _build_fingerprint_map(doc) -> Dict[str, List[Tuple[int, str]]]:
    """
    Returns {fingerprint: [(para_index, full_text), ...]}
    Multiple paragraphs can share a fingerprint (rare but possible).
    """
    fmap: Dict[str, List[Tuple[int, str]]] = {}
    for i, p in enumerate(doc.paragraphs):
        raw = (p.text or "").strip()
        if not raw:
            continue
        fp = _fingerprint(raw)
        if fp not in fmap:
            fmap[fp] = []
        fmap[fp].append((i, raw))
    return fmap


# ---------------------------------------------------------------------------
# RULE-LEVEL CHANGE DETECTION
# ---------------------------------------------------------------------------

def _text_changed(original_text: str, final_text: str, anchor_token: Optional[str]) -> bool:
    """
    Did the relevant portion of the paragraph change between Pre-QC and final?

    If we have an anchor_token (the exact flagged text), check whether it
    still appears in the final version.  If no anchor_token, fall back to
    checking whether the paragraph text changed at all.
    """
    if anchor_token:
        norm_tok  = _normalize_text(anchor_token)
        norm_orig = _normalize_text(original_text)
        norm_fin  = _normalize_text(final_text)
        was_present = norm_tok in norm_orig
        still_present = norm_tok in norm_fin
        if was_present:
            return not still_present   # fixed = token removed
        # token wasn't findable in original — fall back to whole-para comparison
    norm_o = _normalize_text(original_text)
    norm_f = _normalize_text(final_text)
    return norm_o != norm_f


# ---------------------------------------------------------------------------
# MAIN COMPARISON LOGIC
# ---------------------------------------------------------------------------

def compare_final(
    article_id: str,
    final_docx_path: str,
    annotator: Optional[str] = None,
    db_path: Optional[str] = None,
    verbose: bool = True,
) -> Dict[str, int]:
    """
    Compare the earliest Pre-QC run for `article_id` against the final approved doc.

    Returns a summary dict:
        {"confirmed": N, "false_positive": N, "missed": N, "unmatched": N}
    """
    init_db(db_path)

    # ── Load final document ──────────────────────────────────────────────
    final_path = Path(final_docx_path)
    if not final_path.exists():
        raise FileNotFoundError(f"Final doc not found: {final_docx_path}")
    if final_path.suffix.lower() not in (".docx",):
        raise ValueError(f"Only .docx files supported (got: {final_path.suffix})")

    final_doc = Document(str(final_path))
    final_fmap = _build_fingerprint_map(final_doc)

    # Build flat lookup: fingerprint → first matching paragraph text in final
    final_by_fp: Dict[str, str] = {}
    for fp, matches in final_fmap.items():
        final_by_fp[fp] = matches[0][1]   # take first match if duplicates

    # ── Find the Pre-QC run ──────────────────────────────────────────────
    runs = get_article_runs(article_id, db_path)
    if not runs:
        print(f"[compare_final] No runs found for article_id='{article_id}'. "
              f"Run the QC engine on the submitted manuscript first.")
        return {"confirmed": 0, "false_positive": 0, "missed": 0, "unmatched": 0}

    # Use the EARLIEST run (Pre-QC baseline)
    pre_qc_run = runs[-1]
    run_id = pre_qc_run["run_id"]

    if verbose:
        print(f"\n[compare_final] Article: {article_id}")
        print(f"  Pre-QC run:  {run_id[:8]}… ({pre_qc_run['timestamp'][:19]})")
        print(f"  Final doc:   {final_path.name}")
        print(f"  Decisions to evaluate: {pre_qc_run['total_results']}\n")

    # ── Load Pre-QC decisions ────────────────────────────────────────────
    decisions = get_run_decisions(run_id, db_path)
    fail_decisions = [d for d in decisions if d["status"] == "FAIL"]

    counts = {"confirmed": 0, "false_positive": 0, "missed": 0, "unmatched": 0}

    # ── Track which final paragraphs were matched to a Pre-QC flag ──────
    matched_final_fps: set = set()

    for dec in fail_decisions:
        snippet   = dec["raw_text_snippet"] or ""
        anchor    = dec["anchor_token"]
        rule_id   = dec["rule_id"]
        dec_id    = dec["decision_id"]

        if not snippet:
            counts["unmatched"] += 1
            continue

        fp = _fingerprint(snippet)

        if fp in final_by_fp:
            # Paragraph found in final doc — check if the issue was fixed
            final_text = final_by_fp[fp]
            matched_final_fps.add(fp)
            changed = _text_changed(snippet, final_text, anchor)

            if changed:
                verdict = VERDICT_CORRECT
                counts["confirmed"] += 1
                tag = "✓ FIXED"
            else:
                verdict = VERDICT_FALSE_POS
                counts["false_positive"] += 1
                tag = "? UNCHANGED"
        else:
            # Paragraph not found in final doc at all —
            # paragraph was deleted or heavily rewritten
            verdict = VERDICT_CORRECT
            counts["confirmed"] += 1
            tag = "✓ REMOVED"

        write_verdict(
            decision_id=dec_id,
            run_id=run_id,
            article_id=article_id,
            rule_id=rule_id,
            verdict=verdict,
            source="compare_final",
            annotator=annotator,
            db_path=db_path,
        )

        if verbose:
            rule_short = rule_id[:40]
            snip_short = snippet[:60].replace("\n", " ")
            print(f"  [{tag}] {rule_short}")
            print(f"           snippet: «{snip_short}»")

    # ── Detect MISSED errors ────────────────────────────────────────────
    # Paragraphs in the final doc that changed vs. what we have in Pre-QC
    # snippets, but no rule fired on them.
    #
    # We detect this by checking final paragraphs whose fingerprint does NOT
    # appear in any Pre-QC snippet, and whose text differs from anything
    # logged in the Pre-QC run.  These are queued as MISSED_ERROR hints
    # for the pattern miner.
    #
    # We store them as verdict rows with decision_id = "NONE" (no matching decision).

    pre_qc_snippets_normalized = set()
    for dec in decisions:
        s = dec["raw_text_snippet"] or ""
        if s:
            pre_qc_snippets_normalized.add(_fingerprint(s))

    for fp, final_text in final_by_fp.items():
        if fp in matched_final_fps:
            continue   # already accounted for
        if fp in pre_qc_snippets_normalized:
            continue   # paragraph existed and was unchanged — ok
        # This paragraph either appeared new or changed substantially
        # and wasn't flagged by any rule → potential missed error
        write_verdict(
            decision_id="NONE",
            run_id=run_id,
            article_id=article_id,
            rule_id="UNCOVERED_CHANGE",
            verdict=VERDICT_MISSED,
            source="compare_final",
            annotator=annotator,
            db_path=db_path,
        )
        counts["missed"] += 1

    if verbose:
        print(f"\n[compare_final] Summary for {article_id}:")
        print(f"  ✓ Confirmed correct  : {counts['confirmed']}")
        print(f"  ? Possible false pos : {counts['false_positive']}")
        print(f"  ✗ Missed errors      : {counts['missed']}")
        print(f"  ~ Unmatched (no snip): {counts['unmatched']}")
        print(f"\n  Verdicts written to DB. Run confidence_tracker.py to update scores.")

    return counts


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def _cli():
    parser = argparse.ArgumentParser(
        description="Compare Pre-QC flags against the final approved document."
    )
    parser.add_argument("--article-id",  required=True,
                        help="Article ID, e.g. 69633 or JoVE71116")
    parser.add_argument("--final-doc",   required=True,
                        help="Path to the final approved .docx file")
    parser.add_argument("--annotator",   default=None,
                        help="Editor name (optional, for audit trail)")
    parser.add_argument("--db",          default=None,
                        help="Override DB path (default: agent/qc_telemetry.db)")
    parser.add_argument("--quiet",       action="store_true",
                        help="Suppress verbose output")
    args = parser.parse_args()

    compare_final(
        article_id=args.article_id,
        final_docx_path=args.final_doc,
        annotator=args.annotator,
        db_path=args.db,
        verbose=not args.quiet,
    )


if __name__ == "__main__":
    _cli()
