---
title: JoVE QC Engine
emoji: 📄
colorFrom: blue
colorTo: indigo
sdk: gradio
sdk_version: "4.44.0"
app_file: app.py
pinned: false
---

# JoVE QC Engine

Automated manuscript QC for JoVE. Upload a `.docx`, get back a QC-commented
file (balloon comments + optional tracked changes) and an author summary doc.
An AI review layer (OpenAI) removes false-positive comments using
`jove_rule_library_v2.md` (defaults to Keep when uncertain).

## Free hosting (Hugging Face Spaces)
1. Push this repo to GitHub.
2. Create a Space at huggingface.co/new-space → SDK: **Gradio** → link the GitHub repo (or upload files).
3. In Space **Settings → Variables and secrets**, add secret `OPENAI_API_KEY`.
   Optional: `QC_LLM_MODEL` (default gpt-4o), `LAYER1_WEBHOOK_URL`.
4. Done — the Space builds and serves the app at a public URL. No VM, no GCP.

## Run locally
    pip install -r requirements.txt
    set OPENAI_API_KEY=sk-...
    python app.py

## Layout
- `app.py` — web UI (mirrors `run_master_engine.main()` exactly)
- 6 engines + `editor_engine.py` + `core_utils.py` — deterministic QC (do not modify core logic)
- `ai_review.py` + `jove_rule_library_v2.md` — Layer 0 AI review
- `agent/` — telemetry + advisor layer (optional at runtime)
- `reference/` — legacy VM patch script kept for audit only
