# agent/confidence_tracker.py
# =============================================================================
# Confidence Tracker — reads verdicts from telemetry and calculates per-rule
# accuracy scores.  These scores are used by run_master_engine.py to decide
# whether a rule fires as FAIL (hard error) or WARN (advisory only).
#
# The confidence score for a rule is:
#   confirmed_correct / (confirmed_correct + false_positives)
#
# Thresholds (configurable via env vars):
#   QC_CONFIDENCE_FAIL_THRESHOLD  — default 0.70  (below → WARN)
#   QC_CONFIDENCE_MIN_SAMPLES     — default 10     (below → use default FAIL)
#
# Usage:
#   from agent.confidence_tracker import get_rule_status, print_confidence_report
#
#   # In run_master_engine, after results are collected:
#   for r in results:
#       if r.status == "FAIL":
#           r.status = get_rule_status(r.check)   # may demote to "WARN"
#
#   # Standalone report:
#   python confidence_tracker.py
# =============================================================================

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Dict, Optional, Tuple

_HERE = Path(__file__).parent
sys.path.insert(0, str(_HERE))

from telemetry import VERDICT_CORRECT, VERDICT_FALSE_POS, get_db_path, _connect, init_db

# ---------------------------------------------------------------------------
# THRESHOLDS
# ---------------------------------------------------------------------------

FAIL_THRESHOLD  = float(os.environ.get("QC_CONFIDENCE_FAIL_THRESHOLD", "0.70"))
MIN_SAMPLES     = int(os.environ.get("QC_CONFIDENCE_MIN_SAMPLES", "10"))

# Rules that are CORE — they always fire as FAIL regardless of confidence.
# Loaded from rule_library.json at import time.
try:
    from rule_loader import get_core_rule_ids
    CORE_RULES: set = get_core_rule_ids()
except Exception:
    CORE_RULES: set = set()   # fallback: no rules locked — conservative


# ---------------------------------------------------------------------------
# SCORE CALCULATION
# ---------------------------------------------------------------------------

def calculate_scores(db_path: Optional[str] = None) -> Dict[str, dict]:
    """
    Query the verdicts table and return per-rule confidence scores.

    Returns:
        {
            "U2.1 Unit spacing": {
                "confirmed": 221,
                "false_positive": 13,
                "missed": 0,
                "total_fires": 234,
                "confidence": 0.944,
                "status": "FAIL",       # or "WARN"
                "samples_sufficient": True,
            },
            ...
        }
    """
    init_db(db_path)
    path = db_path or get_db_path()

    with _connect(path) as conn:
        rows = conn.execute(
            """
            SELECT rule_id,
                   SUM(CASE WHEN verdict='CONFIRMED_CORRECT' THEN 1 ELSE 0 END) AS confirmed,
                   SUM(CASE WHEN verdict='FALSE_POSITIVE'    THEN 1 ELSE 0 END) AS false_pos,
                   SUM(CASE WHEN verdict='MISSED_ERROR'      THEN 1 ELSE 0 END) AS missed,
                   COUNT(*) AS total
            FROM verdicts
            WHERE rule_id != 'UNCOVERED_CHANGE'
            GROUP BY rule_id
            ORDER BY rule_id
            """
        ).fetchall()

    scores: Dict[str, dict] = {}
    for row in rows:
        rule_id    = row["rule_id"]
        confirmed  = row["confirmed"]
        false_pos  = row["false_pos"]
        missed     = row["missed"]
        total      = row["total"]
        denominator = confirmed + false_pos

        if denominator == 0:
            confidence = None          # no signal yet
        else:
            confidence = confirmed / denominator

        sufficient = denominator >= MIN_SAMPLES

        # Determine effective status
        if rule_id in CORE_RULES:
            status = "FAIL"            # core rules always FAIL
        elif confidence is None or not sufficient:
            status = "FAIL"            # not enough data → keep as FAIL (conservative)
        elif confidence >= FAIL_THRESHOLD:
            status = "FAIL"
        else:
            status = "WARN"            # demoted — too many false positives

        scores[rule_id] = {
            "confirmed":         confirmed,
            "false_positive":    false_pos,
            "missed":            missed,
            "total_verdicts":    total,
            "confidence":        confidence,
            "samples_sufficient": sufficient,
            "status":            status,
        }

    return scores


# ---------------------------------------------------------------------------
# RUNTIME LOOKUP — used by run_master_engine.py
# ---------------------------------------------------------------------------

_SCORE_CACHE: Optional[Dict[str, dict]] = None


def _load_cache(db_path: Optional[str] = None) -> Dict[str, dict]:
    global _SCORE_CACHE
    if _SCORE_CACHE is None:
        try:
            _SCORE_CACHE = calculate_scores(db_path)
        except Exception:
            _SCORE_CACHE = {}
    return _SCORE_CACHE


def get_rule_status(rule_id: str, db_path: Optional[str] = None) -> str:
    """
    Returns "FAIL" or "WARN" for a given rule_id.

    If the rule has no telemetry data yet, returns "FAIL" (conservative default).
    CORE rules always return "FAIL".

    Called per-result in run_master_engine.py:
        r.status = get_rule_status(r.check)
    """
    if rule_id in CORE_RULES:
        return "FAIL"
    scores = _load_cache(db_path)
    entry = scores.get(rule_id)
    if entry is None:
        return "FAIL"   # no data → conservative
    return entry["status"]


def get_confidence(rule_id: str, db_path: Optional[str] = None) -> Optional[float]:
    """Returns the confidence score (0.0–1.0) or None if insufficient data."""
    scores = _load_cache(db_path)
    entry = scores.get(rule_id)
    if entry is None:
        return None
    return entry.get("confidence")


def invalidate_cache() -> None:
    """Call after compare_final writes new verdicts to force a recalculation."""
    global _SCORE_CACHE
    _SCORE_CACHE = None


# ---------------------------------------------------------------------------
# STANDALONE REPORT
# ---------------------------------------------------------------------------

def print_confidence_report(db_path: Optional[str] = None) -> None:
    scores = calculate_scores(db_path)

    if not scores:
        print("\n[confidence_tracker] No verdict data yet.")
        print("  Run compare_final.py on a finalized document first.")
        return

    # Group by status
    warns = {k: v for k, v in scores.items() if v["status"] == "WARN"}
    fails = {k: v for k, v in scores.items() if v["status"] == "FAIL"}

    print("\n" + "=" * 70)
    print(f"  RULE CONFIDENCE REPORT   (threshold: {FAIL_THRESHOLD:.0%}, min samples: {MIN_SAMPLES})")
    print("=" * 70)

    if warns:
        print(f"\n  ⚠  AUTO-DEMOTED TO WARN ({len(warns)} rules below threshold):")
        for rule_id, s in sorted(warns.items(), key=lambda x: x[1]["confidence"] or 0):
            conf = f"{s['confidence']:.1%}" if s["confidence"] is not None else "n/a"
            print(f"     {rule_id:<45} conf={conf}  "
                  f"[{s['confirmed']} correct / {s['false_positive']} FP]")

    print(f"\n  ✓  CONFIRMED AS FAIL ({len(fails)} rules at or above threshold):")
    for rule_id, s in sorted(fails.items(), key=lambda x: -(x[1]["confidence"] or 0)):
        if not s["samples_sufficient"]:
            note = f"  ← only {s['total_verdicts']} samples"
        else:
            note = ""
        conf = f"{s['confidence']:.1%}" if s["confidence"] is not None else "no data"
        print(f"     {rule_id:<45} conf={conf}{note}")

    # Missed errors summary
    total_missed = sum(s["missed"] for s in scores.values())
    if total_missed > 0:
        print(f"\n  ✗  POTENTIAL MISSED ERRORS: {total_missed} paragraphs changed in final docs")
        print(f"     that no rule fired on.  Run pattern_miner.py to investigate.")

    print()


def _cli():
    import argparse
    parser = argparse.ArgumentParser(description="Show rule confidence report.")
    parser.add_argument("--db", default=None, help="Override DB path")
    parser.add_argument("--threshold", type=float, default=None,
                        help="Fail threshold (default: 0.70)")
    args = parser.parse_args()

    if args.threshold is not None:
        import confidence_tracker as _self
        _self.FAIL_THRESHOLD = args.threshold

    print_confidence_report(args.db)


if __name__ == "__main__":
    _cli()
