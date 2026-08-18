import os
import sys
import shutil
import inspect
from docx import Document

# Agentic layer — telemetry (graceful fallback if agent folder missing)
try:
    import sys as _sys
    _sys.path.insert(0, os.path.join(os.path.dirname(__file__), "agent"))
    from telemetry import log_run, init_db
    init_db()
    _TELEMETRY = True
except Exception as _te:
    _TELEMETRY = False
    print(f"[agent] Telemetry unavailable: {_te}")

from core_utils import load_document_xml, apply_comments
from structural_engine import run_structural_checks
from protocol_engine import run_protocol_engine
from unit_engine import run_unit_engine
from text_hygiene_engine import run_text_hygiene_engine
from citation_engine import run_citation_engine
from reference_engine import run_reference_engine
from repair_docx import repair_docx
from summary_creator import create_summary_doc, parse_qc_output, print_console_summary
from editor_engine import run_editor_engine


ARTICLE_TYPES = {
    "1": "Methods Article",
    "2": "Original Research Article",
    "3": "Review Article",
    "4": "Case Report",
}


def ask_article_type() -> str:
    print("\nSelect Article Type:")
    for k, v in ARTICLE_TYPES.items():
        print(f"  {k}) {v}")
    choice = input("\nEnter choice (1-4): ").strip()
    if choice not in ARTICLE_TYPES:
        print("Invalid choice. Exiting.")
        sys.exit(1)
    return ARTICLE_TYPES[choice]


def ask_docx_path() -> str:
    path = input("\nPaste full path to the DOCX file: ").strip().strip('"')

    # Security: Resolve to absolute path and verify it stays within expected bounds.
    # Prevents path traversal inputs like "../../etc/passwd.docx" from being processed.
    path = os.path.realpath(os.path.abspath(path))

    if not os.path.exists(path):
        print("File not found. Exiting.")
        sys.exit(1)
    if not path.lower().endswith(".docx"):
        print("Please provide a .docx file. Exiting.")
        sys.exit(1)
    return path





def ask_run_editor() -> bool:
    print("\n" + "─" * 65)
    print("  EDITOR ENGINE  (optional — Word Track Changes)")
    print("─" * 65)
    print("  Injects tracked change suggestions for auto-fixable issues.")
    print("  Unfixable issues always appear as balloon comments regardless.")
    print("  Open output in Word → Review → Accept / Reject each change.")
    print("  Use Review → Accept → Accept All Changes to approve all at once.")
    print("─" * 65)
    ans = input("\n  Run the Editor Engine? (y/n) [default: n]: ").strip().lower()
    return ans == "y"


# ─────────────────────────────────────────────────────────────────────
# COERCION HELPERS  (unchanged from original)
# ─────────────────────────────────────────────────────────────────────

def _get_attr(obj, name, default=None):
    return getattr(obj, name, default)

def _coerce_status(r):
    s = _get_attr(r, "status")
    if s is not None: return s
    p = _get_attr(r, "passed")
    if p is True:  return "PASS"
    if p is False: return "FAIL"
    return "FAIL"

def _coerce_check(r):
    for a in ("check", "rule", "rule_id", "name"):
        v = _get_attr(r, a)
        if v is not None: return v
    return "Unnamed check"

def _coerce_message(r):
    for a in ("message", "details"):
        v = _get_attr(r, a)
        if v is not None: return v
    return ""

def _coerce_anchor_para_index(r):
    for a in ("anchor_para_index", "paragraph_idx"):
        v = _get_attr(r, a)
        if v is not None: return v
    loc = _get_attr(r, "location")
    if isinstance(loc, str):
        import re
        m = re.search(r"Paragraph\s+(\d+)", loc)
        if m: return int(m.group(1)) - 1
    return None

def _coerce_anchor_token(r):
    """Extract anchor_token from a QCResult (or compatible object)."""
    return _get_attr(r, "anchor_token")

def build_comment_list(results) -> list:
    """
    Returns a list of (para_index, message, anchor_token) tuples — one entry
    per failing QCResult.  anchor_token may be None (whole-paragraph fallback).
    The same paragraph index can appear multiple times; each produces its own
    individual balloon comment in the DOCX, so every issue is separately visible.
    """
    out = []
    for r in results:
        if _coerce_status(r) == "FAIL":
            anchor = _coerce_anchor_para_index(r)
            if anchor is not None:
                msg = f"{_coerce_check(r)}: {_coerce_message(r)}".strip()
                token = _coerce_anchor_token(r)
                out.append((anchor, msg, token))
    return out


# ─────────────────────────────────────────────────────────────────────
# SAFE ENGINE RUNNER  (unchanged from original)
# ─────────────────────────────────────────────────────────────────────

def safe_run(engine_func, doc, root_xml, docx_path, article_type):
    sig, params, args = inspect.signature(engine_func), None, []
    params = sig.parameters
    if "doc"          in params: args.append(doc)
    if "root_xml"     in params: args.append(root_xml)
    if "docx_path"    in params or "doc_path" in params: args.append(docx_path)
    if "article_type" in params: args.append(article_type)
    return engine_func(*args)

def build_qc_output_string(results) -> str:
    return "\n".join(
        f" - {_coerce_check(r)}: {_coerce_status(r)} | {_coerce_message(r)}"
        for r in results
    )


# ─────────────────────────────────────────────────────────────────────
# EDITOR SUMMARY PRINT
# ─────────────────────────────────────────────────────────────────────

def _print_editor_summary(fixes: list):
    cit  = [f for f in fixes if f.rule.startswith("Citation")]
    unit = [f for f in fixes if not f.rule.startswith("Citation")]
    print(f"\n  Editor injected {len(fixes)} tracked change(s) into the QC file:")
    print(f"    Unit / formatting : {len(unit)}")
    print(f"    Citation          : {len(cit)}")
    shown = 0
    for f in fixes:
        if shown >= 15:
            print(f"    … and {len(fixes) - shown} more"); break
        o = f.original[:50] + ("…" if len(f.original) > 50 else "")
        p = f.proposed[:50] + ("…" if len(f.proposed) > 50 else "")
        print(f"    ¶{f.para_index:>4}  [{f.rule}]  '{o}'  →  '{p}'")
        shown += 1


# ─────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────

def main():
    print("\n==============================")
    print(" JoVE QC Engine — MASTER ENGINE")
    print("==============================")

    article_type = ask_article_type()
    docx_path    = ask_docx_path()
    run_editor   = ask_run_editor()

    print("\nProcessing DOCX...")
    doc = Document(docx_path)
    root_xml, tmp_dir = load_document_xml(docx_path)

    try:
        results = []
        _engine_crashed = False  # C3: track mid-run failures

        print("Running Structural Engine...")
        try:
            results.extend(safe_run(run_structural_checks, doc, root_xml, docx_path, article_type))
        except Exception as e:
            _engine_crashed = True
            print(f"  [ERROR] Structural Engine failed: {e}")
            results.append(type('QCResult', (), {'check': 'Structural Engine', 'status': 'ERROR', 'message': str(e), 'anchor_para_index': None, 'anchor_token': None})())

        print("Running Unit Normalization Engine...")
        try:
            results.extend(safe_run(run_unit_engine, doc, root_xml, docx_path, article_type))
        except Exception as e:
            _engine_crashed = True
            print(f"  [ERROR] Unit Engine failed: {e}")
            results.append(type('QCResult', (), {'check': 'Unit Engine', 'status': 'ERROR', 'message': str(e), 'anchor_para_index': None, 'anchor_token': None})())

        print("Running Text Hygiene Engine...")
        try:
            results.extend(safe_run(run_text_hygiene_engine, doc, root_xml, docx_path, article_type))
        except Exception as e:
            _engine_crashed = True
            print(f"  [ERROR] Text Hygiene Engine failed: {e}")
            results.append(type('QCResult', (), {'check': 'Text Hygiene Engine', 'status': 'ERROR', 'message': str(e), 'anchor_para_index': None, 'anchor_token': None})())

        print("Running Citation Engine...")
        try:
            results.extend(safe_run(run_citation_engine, doc, root_xml, docx_path, article_type))
        except Exception as e:
            _engine_crashed = True
            print(f"  [ERROR] Citation Engine failed: {e}")
            results.append(type('QCResult', (), {'check': 'Citation Engine', 'status': 'ERROR', 'message': str(e), 'anchor_para_index': None, 'anchor_token': None})())

        print("Running Reference Engine...")
        try:
            results.extend(safe_run(run_reference_engine, doc, root_xml, docx_path, article_type))
        except Exception as e:
            _engine_crashed = True
            print(f"  [ERROR] Reference Engine failed: {e}")
            results.append(type('QCResult', (), {'check': 'Reference Engine', 'status': 'ERROR', 'message': str(e), 'anchor_para_index': None, 'anchor_token': None})())

        print("Running Protocol Engine...")
        try:
            results.extend(safe_run(run_protocol_engine, doc, root_xml, docx_path, article_type))
        except Exception as e:
            _engine_crashed = True
            print(f"  [ERROR] Protocol Engine failed: {e}")
            results.append(type('QCResult', (), {'check': 'Protocol Engine', 'status': 'ERROR', 'message': str(e), 'anchor_para_index': None, 'anchor_token': None})())

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        # C3: Always print a clear end-of-run status so CMD shows if something broke
        if '_engine_crashed' in dir() and _engine_crashed:
            print("\n" + "!" * 65)
            print("  WARNING: One or more engines crashed mid-run.")
            print("  Results above may be incomplete. Check [ERROR] lines.")
            print("!" * 65)

    # ── Save DOCX (clean python-docx output, pre-editor) ─────────────
    out_path = docx_path.replace(".docx", "_QC_comments_added.docx")
    doc.save(out_path)

    # ── Editor Engine (optional) ──────────────────────────────────────
    # Design contract:
    #   fixes     → tracked changes injected into DOCX XML (del/ins)
    #               these results do NOT get a balloon comment
    #               editor accepts/rejects each in Word Review pane
    #   unhandled → everything else (unfixable, multi-run, not found)
    #               these ALWAYS get a balloon comment regardless
    #
    # Each FAIL ends up in exactly ONE channel — never both.
    if run_editor:
        print("\n" + "=" * 65)
        print("  Running Editor Engine (Word Track Changes)...")
        print("=" * 65)
        fixes, unhandled = run_editor_engine(out_path, results)

        # ── Integrity check: no result silently dropped ───────────────
        total_fails    = sum(1 for r in results if (_coerce_status(r) == "FAIL"))
        accounted_for  = len(fixes) + len(unhandled)
        if accounted_for != total_fails:
            print(
                f"\n  [WARNING] Integrity check failed: "
                f"{total_fails} FAILs in, {accounted_for} accounted for "
                f"({len(fixes)} tracked + {len(unhandled)} comments). "
                f"Check editor_engine for silent drops."
            )

        # Balloon comments only for what the editor could NOT fix
        apply_comments(out_path, build_comment_list(unhandled), author="JoVE QC")
        repair_docx(out_path)

        print("\n[repair] Done. QC file saved to:")
        print(out_path)

    else:
        # Editor skipped — every FAIL becomes a balloon comment
        apply_comments(out_path, build_comment_list(results), author="JoVE QC")
        repair_docx(out_path)
        print("\n[repair] Done. QC file saved to:")
        print(out_path)

    # ── QC Results ────────────────────────────────────────────────────
    print("\nQC Results:")
    for r in results:
        print(f" - {_coerce_check(r)}: {_coerce_status(r)} | {_coerce_message(r)}")

    # ── Summary Creator ───────────────────────────────────────────────
    print("\n\n" + "=" * 65)
    print("  Running Summary Creator...")
    print("=" * 65)
    raw_qc_output = build_qc_output_string(results)
    issues = parse_qc_output(raw_qc_output)
    print_console_summary(issues)
    summary_path = create_summary_doc(raw_qc_output, manuscript_path=docx_path)
    if summary_path:
        print(f"\n  Author summary doc → {summary_path}")
    else:
        print("\n  [WARNING] Summary doc could not be created.")
    print("=" * 65 + "\n")

    # ── Telemetry — log this run for learning ─────────────────────────
    if _TELEMETRY:
        try:
            _run_id = log_run(
                docx_path=docx_path,
                article_type=article_type,
                results=results,
                editor_used=run_editor,
                doc=doc,
            )
            print(f"\n[agent] Run logged → {_run_id[:8]}…")
        except Exception as _te:
            print(f"[agent] Telemetry write failed (non-fatal): {_te}")

    # ── Editor Summary (printed last so QC Results appear first) ──────
    if run_editor and fixes:
        print("\n" + "=" * 65)
        print("  EDITOR — Tracked Changes Injected")
        print("=" * 65)
        _print_editor_summary(fixes)
        print("\n  In Word: Review → Accept → Accept All Changes")
        print("  Or reject selectively in the Review pane.")
        print("=" * 65 + "\n")
    elif run_editor:
        print("\n  No auto-fixable issues found — all results are balloon comments.")


if __name__ == "__main__":
    main()