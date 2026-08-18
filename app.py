"""
app.py — JoVE QC Engine web interface (Gradio).

Mirrors run_master_engine.main() exactly, exposed as a web app:
  6 deterministic engines -> balloon comments -> optional Editor Engine
  (tracked changes) -> repair -> AI comment review (OpenAI, Keep/Remove)
  -> summary doc -> download.

Deployment: Hugging Face Spaces (free) or any host with Python 3.10+.
Secrets (set as environment variables / HF Space secrets):
  OPENAI_API_KEY      — enables the AI review layer (skipped gracefully if absent)
  QC_LLM_MODEL        — optional, defaults to gpt-4o
  LAYER1_WEBHOOK_URL  — optional, enables the Layer 1 checkbox
"""

import os
import shutil
import tempfile
import traceback
from pathlib import Path

import gradio as gr
from docx import Document

from core_utils import load_document_xml, apply_comments
from structural_engine import run_structural_checks
from unit_engine import run_unit_engine
from text_hygiene_engine import run_text_hygiene_engine
from citation_engine import run_citation_engine
from reference_engine import run_reference_engine
from protocol_engine import run_protocol_engine
from editor_engine import run_editor_engine
from repair_docx import repair_docx
from summary_creator import create_summary_doc, parse_qc_output
from duplicate_check import check_duplicate, record_run, format_warning

# Reuse the exact helpers from the master engine — no logic duplicated.
from run_master_engine import (
    safe_run,
    build_comment_list,
    build_qc_output_string,
    _coerce_status,
    _coerce_check,
    _coerce_message,
)

ARTICLE_TYPES = [
    "Methods Article",
    "Original Research Article",
    "Review Article",
    "Case Report",
]

ENGINES = [
    ("Structural Engine",   run_structural_checks),
    ("Unit Engine",         run_unit_engine),
    ("Text Hygiene Engine", run_text_hygiene_engine),
    ("Citation Engine",     run_citation_engine),
    ("Reference Engine",    run_reference_engine),
    ("Protocol Engine",     run_protocol_engine),
]

DATA_DIR = Path(__file__).parent / "data"
DATA_DIR.mkdir(exist_ok=True)


def _err_result(name, e):
    return type("QCResult", (), {
        "check": name, "status": "ERROR", "message": str(e),
        "anchor_para_index": None, "anchor_token": None,
    })()


def process_upload(file_obj, article_type, run_editor, extra_instructions,
                   send_to_layer1):
    """Streams status live, step by step, exactly like the original server app."""
    if file_obj is None:
        yield "Please upload a .docx file first.", None, ""
        return

    log = []

    def status():
        return "\n".join(log)

    try:
        # Work in a temp dir so concurrent users never collide.
        workdir = Path(tempfile.mkdtemp(prefix="jove_qc_"))
        src = Path(file_obj.name if hasattr(file_obj, "name") else file_obj)
        docx_path = workdir / src.name
        shutil.copy2(src, docx_path)
        docx_path = str(docx_path)

        # ── Duplicate detection (content hash, rename-proof) ─────────
        db_file = str(DATA_DIR / "qc_logs.db")
        log.append("Checking for previous submissions...")
        yield status(), None, ""
        dup = check_duplicate(docx_path, db_file)
        dup_msg = format_warning(dup)
        if dup_msg:
            log.append("  DUPLICATE: this manuscript was processed before.")
            yield status(), None, dup_msg

        doc = Document(docx_path)
        root_xml, tmp_dir = load_document_xml(docx_path)

        results = []
        try:
            for name, fn in ENGINES:
                log.append(f"Running {name}...")
                yield status(), None, dup_msg
                try:
                    results.extend(safe_run(fn, doc, root_xml, docx_path, article_type))
                except Exception as e:
                    log.append(f"  [ERROR] {name} failed: {e}")
                    results.append(_err_result(name, e))
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

        # ── Save DOCX (pre-editor) — identical to master engine ──────
        out_path = docx_path.replace(".docx", "_QC_comments_added.docx")
        doc.save(out_path)

        # ── Editor Engine (optional) — same one-channel contract ─────
        fixes = []
        if run_editor:
            log.append("Running Editor Engine (Word Track Changes)...")
            yield status(), None, dup_msg
            fixes, unhandled = run_editor_engine(out_path, results)
            total_fails = sum(1 for r in results if _coerce_status(r) == "FAIL")
            if len(fixes) + len(unhandled) != total_fails:
                log.append("  [WARNING] Integrity check: possible silent drop in editor_engine.")
            apply_comments(out_path, build_comment_list(unhandled), author="JoVE QC")
        else:
            apply_comments(out_path, build_comment_list(results), author="JoVE QC")

        log.append("Repairing document XML...")
        yield status(), None, dup_msg
        repair_docx(out_path)

        # ── AI Review (Layer 0) ──────────────────────────────────────
        api_key = os.environ.get("OPENAI_API_KEY", "")
        if api_key:
            log.append("Running AI comment review...")
            yield status(), None, dup_msg
            try:
                from ai_review import run_ai_review
                ai = run_ai_review(
                    docx_path=out_path,
                    api_key=api_key,
                    extra_instructions=extra_instructions or "",
                    model=os.environ.get("QC_LLM_MODEL", "gpt-4o"),
                    run_id=Path(docx_path).stem,
                    db_path=str(DATA_DIR / "qc_logs.db"),
                )
                if ai.get("warning"):
                    log.append(f"  [AI Review] {ai['warning']}")
                else:
                    reviewed = ai.get("output_path", out_path)
                    if reviewed != out_path and Path(reviewed).exists():
                        shutil.copy2(reviewed, out_path)
                    log.append(f"  AI review: {ai['kept']} kept, {ai['removed']} false positive(s) removed.")
            except Exception as e:
                log.append(f"  [AI Review] Non-fatal error: {e}")
        else:
            log.append("  [AI Review] OPENAI_API_KEY not set — skipped.")

        # ── Layer 1 (optional, off unless webhook configured) ────────
        if send_to_layer1:
            webhook = os.environ.get("LAYER1_WEBHOOK_URL", "")
            if webhook:
                log.append("Sending to Layer 1 Science Review Agent...")
                yield status(), None, dup_msg
                try:
                    import requests
                    d1 = Document(out_path)
                    text = "\n".join(p.text for p in d1.paragraphs if p.text.strip())
                    r = requests.post(webhook, json={
                        "filename": src.name,
                        "article_type": article_type,
                        "manuscript": text[:50000],
                    }, timeout=30)
                    log.append("Layer 1 triggered." if r.status_code == 200
                               else f"Layer 1 webhook returned {r.status_code}.")
                except Exception as e:
                    log.append(f"Layer 1 post failed (non-fatal): {e}")
            else:
                log.append("LAYER1_WEBHOOK_URL not set — Layer 1 skipped.")

        # ── Summary ──────────────────────────────────────────────────
        log.append("Building author summary...")
        yield status(), None, dup_msg
        raw = build_qc_output_string(results)
        summary_path = None
        try:
            parse_qc_output(raw)
            summary_path = create_summary_doc(raw, manuscript_path=docx_path)
        except Exception as e:
            log.append(f"[WARNING] Summary doc failed: {e}")

        log.append("")
        log.append("QC Results:")
        for r in results:
            log.append(f" - {_coerce_check(r)}: {_coerce_status(r)} | {_coerce_message(r)}")
        if run_editor and fixes:
            log.append("")
            log.append(f"Editor Engine injected {len(fixes)} tracked change(s). "
                       "In Word: Review → Accept All, or reject selectively.")

        files = [out_path]
        if summary_path and Path(summary_path).exists():
            files.append(summary_path)
        record_run(dup.get("hash", ""), src.name, article_type, db_file)

        log.append("")
        log.append("Done.")
        yield status(), files, dup_msg

    except Exception as e:
        yield f"FAILED:\n{e}\n\n{traceback.format_exc()}", None, ""


with gr.Blocks(title="JoVE QC Engine") as demo:
    gr.Markdown("# JoVE QC Engine\nUpload a manuscript `.docx` — get back a QC-commented file plus author summary.")
    with gr.Row():
        with gr.Column():
            file_input = gr.File(label="Manuscript (.docx)", file_types=[".docx"])
            article_type_input = gr.Dropdown(ARTICLE_TYPES, value=ARTICLE_TYPES[0], label="Article Type")
            editor_checkbox = gr.Checkbox(label="Run Editor Engine (Word tracked changes)", value=False)
            extra_instructions_box = gr.Textbox(
                label="Additional instructions for AI reviewer (optional)",
                placeholder='e.g. "Ignore all ml/mL flags"', lines=2)
            layer1_checkbox = gr.Checkbox(
                label="Send to Layer 1 (Science Review Agent)", value=False,
                info="Requires LAYER1_WEBHOOK_URL to be configured.")
            process_btn = gr.Button("Process", variant="primary")
        with gr.Column():
            status_output = gr.Textbox(label="Status / QC Results", lines=24)
            duplicate_warning = gr.Textbox(
                label="Duplicate submission warning", lines=4, visible=True,
                placeholder="No duplicate detected.")
            file_output = gr.Files(label="Download results")

    process_btn.click(
        fn=process_upload,
        inputs=[file_input, article_type_input, editor_checkbox,
                extra_instructions_box, layer1_checkbox],
        outputs=[status_output, file_output, duplicate_warning],
    )

if __name__ == "__main__":
    demo.launch(server_name="0.0.0.0", server_port=int(os.environ.get("PORT", 7860)))
