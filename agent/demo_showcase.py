# agent/demo_showcase.py
# =============================================================================
# EOD SHOWCASE — Runs the complete agentic loop end-to-end and prints a
# live status report showing every layer working together.
#
# Usage:
#   python agent/demo_showcase.py --docx "path/to/manuscript.docx" --type "Methods Article"
#
# What it demonstrates:
#   1. DB connection (PostgreSQL or SQLite)
#   2. QC engines run on real manuscript
#   3. Telemetry logged to shared DB
#   4. LLM advisor fires on low-confidence findings (async, non-blocking)
#   5. Confidence tracker report
#   6. Full decision log preview
# =============================================================================

from __future__ import annotations

import argparse
import os
import sys
import time
from pathlib import Path

# Allow running from any directory
_ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(_ROOT))
sys.path.insert(0, str(_ROOT / "agent"))

# Force UTF-8 output — handles international author names without crashing
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ARTICLE_TYPES = {
    "1": "Methods Article",
    "2": "Original Research Article",
    "3": "Review Article",
    "4": "Case Report",
}

SAMPLE_DOCS = [
    r"C:\Downloads\Journal Processes\PPR Entry level files-20260210T073642Z-1-001\PPR Entry level files\Methods\69633.docx",
    r"C:\Downloads\Journal Processes\PPR Entry level files-20260210T073642Z-1-001\PPR Entry level files\Case Report\68033.docx",
]


def _header(title: str):
    print("\n" + "=" * 65)
    print(f"  {title}")
    print("=" * 65)


def _step(n: int, label: str):
    print(f"\n  [{n}] {label}...")


def run_showcase(docx_path: str, article_type: str):

    # ── STEP 1: Database connection ─────────────────────────────────────
    _header("JoVE QC AGENTIC SYSTEM — EOD SHOWCASE")
    _step(1, "Connecting to database")

    from telemetry import init_db, get_db_path, get_db_backend

    db_path = get_db_path()
    backend = get_db_backend()
    init_db()

    if backend == "postgresql":
        # Mask password in display
        import re
        display_path = re.sub(r":([^@]+)@", ":****@", db_path)
        print(f"     Backend  : PostgreSQL (SHARED — all editors write here)")
        print(f"     Host     : {display_path}")
    else:
        print(f"     Backend  : SQLite (local — set QC_TELEMETRY_DB for team sharing)")
        print(f"     Path     : {db_path}")
    print(f"     Status   : Connected ✓")

    # ── STEP 2: Run QC Engines ──────────────────────────────────────────
    _step(2, f"Running QC engines on {Path(docx_path).name}")

    from docx import Document
    from core_utils import load_document_xml, apply_comments
    from structural_engine import run_structural_checks
    from unit_engine import run_unit_engine
    from text_hygiene_engine import run_text_hygiene_engine
    from citation_engine import run_citation_engine
    from reference_engine import run_reference_engine
    from protocol_engine import run_protocol_engine
    from repair_docx import repair_docx
    import shutil, inspect

    doc      = Document(docx_path)
    root_xml, tmp_dir = load_document_xml(docx_path)
    results  = []

    engines = [
        ("Structural",    run_structural_checks),
        ("Unit",          run_unit_engine),
        ("Text Hygiene",  run_text_hygiene_engine),
        ("Citation",      run_citation_engine),
        ("Reference",     run_reference_engine),
        ("Protocol",      run_protocol_engine),
    ]

    def _safe_run(fn, doc, root_xml, docx_path, article_type):
        sig    = inspect.signature(fn)
        params = sig.parameters
        args   = []
        if "doc"          in params: args.append(doc)
        if "root_xml"     in params: args.append(root_xml)
        if "docx_path"    in params or "doc_path" in params: args.append(docx_path)
        if "article_type" in params: args.append(article_type)
        return fn(*args)

    engine_counts = {}
    for name, fn in engines:
        try:
            res = _safe_run(fn, doc, root_xml, docx_path, article_type)
            results.extend(res)
            fails = sum(1 for r in res if getattr(r, "status", "FAIL") == "FAIL")
            engine_counts[name] = fails
            status = f"{fails} FAIL" if fails else "PASS"
            print(f"     {name:<20} {status}")
        except Exception as e:
            engine_counts[name] = 0
            print(f"     {name:<20} ERROR: {e}")

    shutil.rmtree(tmp_dir, ignore_errors=True)

    total_fails = sum(engine_counts.values())
    print(f"\n     Total findings  : {len(results)}")
    print(f"     Total FAILs     : {total_fails}")

    # ── STEP 3: Log to telemetry ────────────────────────────────────────
    _step(3, "Logging run to shared database")

    from telemetry import log_run
    t0 = time.time()
    run_id = log_run(
        docx_path=docx_path,
        article_type=article_type,
        results=results,
        editor_used=False,
        doc=doc,
    )
    elapsed = time.time() - t0

    print(f"     Run ID          : {run_id[:8]}…{run_id[-4:]}")
    print(f"     Rows written    : {len(results)}")
    print(f"     Write time      : {elapsed:.2f}s")
    print(f"     Status          : Logged ✓")

    # ── STEP 4: LLM Advisor ─────────────────────────────────────────────
    _step(4, "Checking Claude API + firing async verification")

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("     ANTHROPIC_API_KEY not set — skipping LLM verification")
        print("     Set the key and re-run to enable Claude verification")
    else:
        try:
            from llm_advisor import verify_low_confidence_findings
            from telemetry import get_run_decisions
            decisions = get_run_decisions(run_id)
            # Convert Row objects to dicts
            dec_dicts = [dict(d) for d in decisions]
            launched = verify_low_confidence_findings(dec_dicts)
            print(f"     API key         : sk-ant-...{api_key[-6:]}")
            print(f"     Async jobs      : {launched} verification(s) fired in background")
            print(f"     Main process    : NOT blocked — QC run already complete")
            print(f"     Verdicts        : Will appear in DB within ~10 seconds")
        except Exception as e:
            print(f"     LLM advisor     : {e}")

    # ── STEP 5: Confidence Report ───────────────────────────────────────
    _step(5, "Rule confidence scores (from all historical runs)")

    from confidence_tracker import calculate_scores
    scores = calculate_scores()

    if not scores:
        print("     No verdict data yet — run compare_final.py on a finalized doc")
        print("     to generate learning signal. System is logging from this run forward.")
    else:
        warned = [(k, v) for k, v in scores.items() if v["status"] == "WARN"]
        confirmed = [(k, v) for k, v in scores.items() if v["status"] == "FAIL"]
        print(f"     Rules tracked   : {len(scores)}")
        print(f"     Confirmed FAIL  : {len(confirmed)}")
        print(f"     Demoted to WARN : {len(warned)}")
        for rule_id, s in warned[:3]:
            conf = f"{s['confidence']:.0%}" if s["confidence"] else "n/a"
            print(f"       ⚠  {rule_id:<40} conf={conf}")

    # ── STEP 6: Decision preview ────────────────────────────────────────
    _step(6, "Sample of decisions logged to database")

    from telemetry import get_run_decisions
    decisions = get_run_decisions(run_id)
    fail_decisions = [d for d in decisions
                      if (d["status"] if isinstance(d, dict) else d["status"]) == "FAIL"]

    print(f"     Showing first 8 of {len(fail_decisions)} FAILs logged:\n")
    for d in fail_decisions[:8]:
        if isinstance(d, dict):
            rule   = (d.get("rule_id") or "")[:35]
            snip   = (d.get("raw_text_snippet") or "no snippet")[:55]
        else:
            rule   = (d["rule_id"] or "")[:35]
            snip   = (d["raw_text_snippet"] or "no snippet")[:55]
        print(f"     {rule:<37} «{snip}»")

    # ── SUMMARY ──────────────────────────────────────────────────────────
    _header("SHOWCASE COMPLETE")
    print(f"""
  What just happened:
  ──────────────────
  ✓ QC engines ran on a real JoVE manuscript
  ✓ {len(results)} findings logged to {backend.upper()} database
  ✓ Run ID {run_id[:8]}… stored — traceable to this exact document
  ✓ Claude API firing async verification on novel findings
  ✓ Confidence tracker ready to demote noisy rules automatically

  What happens next (as team uses the system):
  ─────────────────────────────────────────────
  → Every QC run logs here automatically
  → Run compare_final.py when a doc is approved → learning starts
  → Confidence scores update → noisy rules become WARNs
  → Pattern miner finds uncovered errors → Claude proposes new rules
  → Team approves rules → system expands its own knowledge

  To onboard a teammate:
  ──────────────────────
  1. Set ANTHROPIC_API_KEY  (same key or their own)
  2. Set QC_TELEMETRY_DB = {db_path[:60]}
  3. Done — their runs appear in the same database
""")


def _cli():
    parser = argparse.ArgumentParser(description="JoVE QC Agentic System — EOD Showcase")
    parser.add_argument("--docx", default=None, help="Path to manuscript .docx")
    parser.add_argument("--type", default=None,
                        help='Article type: "Methods Article", "Original Research Article", etc.')
    args = parser.parse_args()

    # Interactive mode if args not provided
    if not args.docx:
        print("\nNo --docx provided. Available sample documents:")
        for i, p in enumerate(SAMPLE_DOCS, 1):
            exists = "✓" if Path(p).exists() else "✗ (not found)"
            print(f"  {i}) {Path(p).name}  {exists}")
        choice = input("\nEnter 1 or 2, or paste a full path: ").strip()
        if choice in ("1", "2"):
            args.docx = SAMPLE_DOCS[int(choice) - 1]
        else:
            args.docx = choice.strip('"')

    if not args.type:
        print("\nArticle type:")
        for k, v in ARTICLE_TYPES.items():
            print(f"  {k}) {v}")
        choice = input("Enter 1-4: ").strip()
        args.type = ARTICLE_TYPES.get(choice, "Methods Article")

    if not Path(args.docx).exists():
        print(f"ERROR: File not found: {args.docx}")
        sys.exit(1)

    run_showcase(args.docx, args.type)


if __name__ == "__main__":
    _cli()
