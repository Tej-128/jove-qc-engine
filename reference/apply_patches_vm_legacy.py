"""
Applies all patches to pipeline.py and app.py.
Run this on the server to update both files in one shot.
"""
import shutil
from pathlib import Path

BASE = Path("/home/tejendra_gor/jove_qc_agent")
PIPELINE = BASE / "server" / "pipeline.py"
APP      = BASE / "server" / "app.py"

def patch(filepath, find, replace, name):
    content = filepath.read_text(encoding="utf-8")
    if find not in content:
        print(f"  SKIP {name} — pattern not found (may already be patched)")
        return
    new_content = content.replace(find, replace, 1)
    filepath.write_text(new_content, encoding="utf-8")
    print(f"  OK   {name}")

print("Backing up files...")
shutil.copy2(str(PIPELINE), str(PIPELINE) + ".bak")
shutil.copy2(str(APP),      str(APP) + ".bak")
print("  Backups saved (.bak)")

print("\nPatching pipeline.py...")

patch(PIPELINE,
    'def process_document(\n    file_bytes: bytes,\n    original_filename: str,\n    article_type: str,\n    run_editor_engine: bool,\n):',
    'def process_document(\n    file_bytes: bytes,\n    original_filename: str,\n    article_type: str,\n    run_editor_engine: bool,\n    send_to_layer1: bool = False,\n    extra_instructions: str = "",\n):',
    "process_document signature"
)

patch(PIPELINE,
    '        # \u2500\u2500 Step 13: Write results to SQLite \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\n        proc_seconds = time.time() - start_time',
    '''        # \u2500\u2500 Step 12b: AI Review \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
        yield "Running AI comment review..."
        try:
            import os as _os
            _api_key = _os.environ.get("OPENAI_API_KEY", "")
            if _api_key:
                from ai_review import run_ai_review
                _db_path = str(BASE_DIR / "data" / "qc_logs.db")
                _ai_result = run_ai_review(
                    docx_path=str(out_path),
                    api_key=_api_key,
                    extra_instructions=extra_instructions,
                    model=_os.environ.get("QC_LLM_MODEL", "gpt-4o"),
                    run_id=run_id or "",
                    db_path=_db_path,
                )
                if _ai_result.get("warning"):
                    logger.warning(f"[AI Review] {_ai_result[\'warning\']}")
                else:
                    _reviewed = _ai_result.get("output_path", str(out_path))
                    if _reviewed != str(out_path) and Path(_reviewed).exists():
                        import shutil as _shutil
                        _shutil.copy2(_reviewed, str(out_path))
                    logger.info(f"[AI Review] {_ai_result[\'kept\']} kept, {_ai_result[\'removed\']} removed.")
                    yield (f"AI review complete \u2014 {_ai_result[\'kept\']} comments kept, {_ai_result[\'removed\']} false positive(s) removed.")
            else:
                logger.warning("[AI Review] No OPENAI_API_KEY \u2014 skipped.")
        except Exception as _ai_err:
            logger.warning(f"[AI Review] Non-fatal error: {_ai_err}")

        # \u2500\u2500 Step 12c: Send to Layer 1 (optional) \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
        if send_to_layer1:
            yield "Sending to Layer 1 Science Review Agent..."
            try:
                import requests as _req
                import os as _os2
                _webhook = _os2.environ.get("LAYER1_WEBHOOK_URL", "")
                if _webhook:
                    from docx import Document as _DocxDoc
                    _doc_l1  = _DocxDoc(str(out_path))
                    _text_l1 = "\\n".join(p.text for p in _doc_l1.paragraphs if p.text.strip())
                    _r = _req.post(_webhook, json={"filename": original_filename, "article_type": article_type, "manuscript": _text_l1[:50000]}, timeout=30)
                    if _r.status_code == 200:
                        yield "Layer 1 triggered successfully."
                    else:
                        logger.warning(f"Layer 1 webhook returned {_r.status_code}")
                else:
                    logger.warning("LAYER1_WEBHOOK_URL not set.")
            except Exception as _l1_err:
                logger.warning(f"Layer 1 post failed (non-fatal): {_l1_err}")

        # \u2500\u2500 Step 13: Write results to SQLite \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
        proc_seconds = time.time() - start_time''',
    "AI review + Layer 1 steps"
)

print("\nPatching app.py...")

patch(APP,
    'def process_upload(file_obj, article_type, run_editor, progress=gr.Progress()):',
    'def process_upload(file_obj, article_type, run_editor, send_to_layer1, extra_instructions, progress=gr.Progress()):',
    "process_upload signature"
)

patch(APP,
    '    for yielded in process_document(\n        file_bytes=file_bytes,\n        original_filename=filename,\n        article_type=article_type,\n        run_editor_engine=run_editor,\n    ):',
    '    for yielded in process_document(\n        file_bytes=file_bytes,\n        original_filename=filename,\n        article_type=article_type,\n        run_editor_engine=run_editor,\n        send_to_layer1=send_to_layer1,\n        extra_instructions=extra_instructions,\n    ):',
    "process_document call"
)

patch(APP,
    '                    process_btn = gr.Button("Process", variant="primary")',
    '''                    layer1_checkbox = gr.Checkbox(
                        label="Send to Layer 1 (Science Review Agent)",
                        value=False,
                        info="Posts manuscript to PPR AI Agent Google Sheet for science review.",
                    )
                    extra_instructions_box = gr.Textbox(
                        label="Additional instructions for AI reviewer (optional)",
                        placeholder=\'e.g. "Ignore all ml/mL flags"\',
                        lines=2,
                    )
                    process_btn = gr.Button("Process", variant="primary")''',
    "Layer 1 checkbox + extra instructions UI"
)

patch(APP,
    '            process_btn.click(\n                fn=process_upload,\n                inputs=[file_input, article_type_input, editor_checkbox],\n                outputs=[status_output, file_output, duplicate_warning, summary_output],\n            )',
    '            process_btn.click(\n                fn=process_upload,\n                inputs=[file_input, article_type_input, editor_checkbox, layer1_checkbox, extra_instructions_box],\n                outputs=[status_output, file_output, duplicate_warning, summary_output],\n            )',
    "process_btn inputs"
)

print("\nAll patches applied.")