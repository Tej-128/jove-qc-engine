# JoVE QC Engine — Project Memory

This file is the single source of truth for all architectural decisions, constraints,
and workflow facts agreed upon in planning sessions. Read this before doing anything.
Update it whenever a new decision is locked in.

---

## What This System Is

**JoVE QC Engine** — Automated quality control for JoVE (Journal of Visualized
Experiments) academic manuscript `.docx` files. Currently a fully deterministic,
rule-based, offline Python system. Being upgraded to an agentic, autonomous,
self-learning system.

---

## Existing Engines (DO NOT MODIFY CORE LOGIC)

| File | Role |
|---|---|
| `structural_engine.py` | Script 1 — title, abstract, section order, author info, figure/table legends |
| `unit_engine.py` | Script 2 — unit normalization (18 rule types) |
| `text_hygiene_engine.py` | Script 3 — double spaces, punctuation, callouts, commercial terms |
| `citation_engine.py` | Script 4 — citation style, superscript, ranges, spacing |
| `reference_engine.py` | Script 5 — Vancouver-style reference validation |
| `protocol_engine.py` | Script 7 — protocol step numbering, spacing, ethics (Methods + Original Research only) |
| `editor_engine.py` | Transforms QCResult FAILs into Word tracked changes |
| `run_master_engine.py` | Master orchestrator — entry point for full pipeline |
| `core_utils.py` | Shared foundation: QCResult, namespaces, XML helpers |
| `repair_docx.py` | Post-processing: namespace repair, duplicate ID repair |
| `summary_creator.py` | Generates formatted Word author summary document |

All existing engines are **CORE tier** — immutable by the learning system.
New rules proposed by the system can NEVER modify, suppress, or override CORE rules.

---

## Editorial Workflow (CRITICAL — shapes all learning architecture)

```
A) Author submits manuscript
B) Editors run Pre-QC → identifies formatting issues → flags recorded in telemetry
C) Before going back to author → document goes to PEER REVIEW
D) Back from Peer Review → Author receives BOTH peer review comments AND Pre-QC comments
E) Author returns updated version (NOT all formatting issues may be fixed)
F) Multiple author rounds possible if many changes needed
   → Final QC pass → Final approved document
```

**Key implication:** Intermediate versions between Pre-QC and Final are NOISY.
Authors may not fix all flags. Intermediate runs cannot be used as learning signals.

**The ONLY reliable learning signal is:**
Pre-QC flags on submitted manuscript vs. Final approved document.

---

## Feedback / Learning Architecture (LOCKED DECISIONS)

### How the system learns — Final Doc Comparison

When a document reaches FINAL status, an editor runs:
```
python compare_final.py --article-id JoVE-2024-XXXX --final-doc final_approved.docx
```

The tool compares Pre-QC flags against the final approved document:
- Rule fired in Pre-QC, text FIXED in final → CONFIRMED CORRECT (+1 accuracy)
- Rule fired in Pre-QC, text UNCHANGED in final → potential FALSE POSITIVE (review tag)
- No rule fired, text CHANGED in final → MISSED ERROR → queued for pattern miner

Matching is done by **paragraph content fingerprint** (first 60 chars + section context),
NOT by paragraph index (peer review edits can shift indices).

### Multi-editor data model

**All editors share ONE central telemetry database. No isolation.**
Every editor's run feeds the same learning pool.
Collective intelligence — 5 editors × 20 docs = 100 data points per rule, not 20.

---

## Infrastructure Decisions (LOCKED)

### Online architecture — CONFIRMED

The team always has internet. No offline/hybrid compromise needed.

```
Editor machine (local):
  → QC engines run locally (manuscript never fully transmitted)
  → Telemetry syncs in real-time to central DB
  → Only flagged context (not full doc) sent to Claude API

Central server (team infrastructure):
  → central_telemetry.db (shared by all editors)
  → Pattern miner (continuous)
  → Confidence tracker (live)
  → Claude rule discovery (on-demand)
  → rule_library.json (single source of truth)
  → compare_final.py results

All editor machines:
  → Pull updated rule_library.json on startup
  → Confidence thresholds update in real-time
```

### Claude API — Context Tiers (NOT flat 150-char snippets)

What gets sent to Claude depends on the use case:

| Tier | Used For | What Gets Sent |
|---|---|---|
| TIER 1 — Snippet | Pattern clustering, frequency analysis | Flagged token + 80 chars either side |
| TIER 2 — Full paragraph | Ambiguity resolution, structural checks | Entire paragraph the flag fired in |
| TIER 3 — Full section | Reference block validation, protocol analysis | Full references section or protocol block |

**Never sent:** Full manuscript document.
**API tier:** Anthropic Enterprise — zero data retention guarantee.

---

## Rule Architecture (LOCKED)

### Rule tiers and promotion ladder

```
PROPOSED → EXPERIMENTAL → ACTIVE → TRUSTED → AUTO-FIX

PROPOSED:      Claude suggested, 0 confirmed runs
EXPERIMENTAL:  Human approved, fires as WARN only
ACTIVE:        50+ confirmed correct, 80%+ confidence, fires as FAIL
TRUSTED:       200+ confirmed correct, 95%+ confidence
AUTO-FIX:      500+ confirmed correct, 98%+ confidence, human explicitly unlocked
```

**Existing CORE engine rules start at TRUSTED tier from day one.**

### Rule conflict check

Before any proposed rule is approved:
- Automatic check: does this rule's regex overlap with any CORE rule trigger zone?
- If YES: flagged for human review, cannot be auto-approved
- If NO: safe to promote to EXPERIMENTAL

### Rule confidence scoring

```python
# Per-rule accuracy calculated from final doc comparison results:
confidence = confirmed_correct / total_fires

# Effect on output:
confidence < 0.70 → result demoted to WARN (advisory only)
confidence >= 0.70 → result stays as FAIL (hard error)
confidence >= 0.90 → rule eligible for TRUSTED promotion
```

---

## Known Rule Enhancement Opportunities (from code review)

### structural_engine.py
- `ABBR_WHITELIST` is too small — Claude can classify unknown abbreviations as
  domain-standard vs. requiring definition
- `ETHICS_PATTERN` is keyword-only — Claude can verify semantic completeness
- `FREE_EMAIL_DOMAINS` is frozen — Claude can classify unknown domains

### reference_engine.py
- `_AUTHOR_TOKEN_RE` fails on East Asian names and many multi-part surnames —
  LLM fallback when regex confidence is low
- Journal name validation is purely structural — Claude can sanity-check journal name fragment

### citation_engine.py
- Unicode superscript detection has a known gap (documented in code comments) —
  Claude handles edge cases the char-stream detector cannot reach

### text_hygiene_engine.py
- Commercial terms list (S3.6) is frozen — Claude can flag unknown commercial language

---

## Protocol Engine Rule (CRITICAL — DO NOT SKIP)

```
WRONG: "No numbered steps found → skip protocol engine"
CORRECT: "PROTOCOL section detected → ALWAYS run protocol engine"
```

The ABSENCE of numbered steps IS the violation (rule P7.1).
The document profiler must ensure protocol engine runs whenever a PROTOCOL section exists.
Skipping it = missing the flag. This is non-negotiable.

---

## Realistic Goals

**2-week sprint deliverable:** Working agentic system that:
- Logs every decision to telemetry (automatic, zero behavior change)
- Captures learning signal via final doc comparison (one command at end of process)
- Calibrates rule confidence from comparison results (automatic)
- Sends ambiguous findings to Claude for verification (Tier 1/2/3 context)
- Propagates rule updates to all editors in real time

**6-month target:**
- Reduce formatting QC review time to **10 minutes per document**
- Scientific content, methodology, clinical accuracy — OUT OF SCOPE, untouched

---

## Build Order (2-week sprint)

```
1. telemetry.py              ← SQLite schema, log_run(), article_id tracking
2. Wire telemetry            ← run_master_engine.py, 10-15 lines
3. compare_final.py          ← paragraph fingerprint matching, verdict writing
4. confidence_tracker.py     ← reads verdicts, outputs per-rule scores
5. llm_advisor.py            ← Claude API, Tier 1/2/3 context selection
6. doc_profiler.py           ← pre-run document analysis (protocol engine always runs)
7. agent_state.py            ← persisted knowledge, rule library reader
8. agent_loop.py             ← wraps existing engines, observe/plan/act/reflect
9. Refactor run_master_engine.py ← use AgentLoop, QC_AGENT_MODE env var
10. Central sync layer        ← push telemetry to central DB, pull rule updates
```

---

## What Does NOT Change

- Output format: `.docx` annotated file + summary document (identical to today)
- Engine logic: all 7 engines unchanged
- `QCResult` dataclass: unchanged (one optional `run_id` field added)
- `core_utils.py`: unchanged
- User-facing workflow: same command, same inputs, same outputs

---

## Document Corpus Analysis (from actual file review — March 2026)

### Confirmed Article Types and Sample Files

| Type | Sample Files | Notes |
|---|---|---|
| Case Report | 68033, 68877_R0, 69311_R1 | Has PROTOCOL with numbered steps |
| Methods | 66313_R1, 68116_R0, 68122_R1, 69633, 69994R1 | Fully decimal-numbered protocol |
| Original Research | 68787_R2.doc(!), 68880_R1, 69475, 69722R1 | Lowercase section headings, numbered subsections |
| Review | 69356_R2, 69440_R0, 69463 | REVIEW AND PERSPECTIVES section, no protocol |

### Naming Convention (article_id parsing)
- `{id}.docx` — initial submission
- `{id}_R0.docx` — Revision 0
- `{id}_R1.docx`, `{id}_R2.docx`, `{id}_R3.docx` — subsequent revisions
- `{id}_QC_comments_added.docx` — QC engine output
- `{id}_AuthorSummary_{timestamp}.docx` — summary_creator.py output
- `JoVE{id}.docx` — alternate naming variant (seen in test folder)
- `{id}_Finalized_Draft.docx` — final approved version

### CRITICAL BUG: Unicode/Encoding Crashes

Multiple files cause complete crashes due to non-ASCII characters in author
names, institutions, and content. Confirmed affected files:
- 68877_R0.docx — Chinese character `\uff1a` (Chinese colon in author/institution)
- 66313_R1.docx — Portuguese: é, ã, í (author names: Leônidas, Plínio, Paraíba)
- 69722R1_QC_comments_added.docx — Turkish: `\u011f` (ğ in author names)

**Impact:** System silently crashes on international author manuscripts.
**Fix required BEFORE any other work:** All print/output paths must use
`encoding='utf-8', errors='replace'`. File reading must use UTF-8.
This is a pre-requisite for the agentic layer — telemetry cannot log what crashes.

### Section Heading Inconsistencies Found in Real Docs

| Variation | Seen In | Impact |
|---|---|---|
| `TITLE:` vs `TITLE` (no colon) | 70479_R3_Finalized_Draft | Heading detection regex must handle both |
| `Corresponding Authors:` vs `CORRESPONDING AUTHOR:` | 69311_R1 vs 69633 | Case + plural variation |
| `FIGURES AND TABLES:` then `FIGURE AND TABLE LEGENDS:` | 69440_R0 (Review) | Two separate headings |
| `Summary` / `Abstract` lowercase | 68880_R1 (Original Research) | No all-caps headings in OR type |
| `Case Presentation:` subsection in Introduction | 69311_R1 | Case Report specific sub-section |
| `(Instructions)` text after heading | 68033 | Template artifact — must be ignored |

### Protocol Section Variations Found in Real Docs

| Pattern | Seen In | Protocol Engine Behavior Needed |
|---|---|---|
| Standard decimal (1.1, 1.2, 2.1...) | 68033 Case Report | ✓ Supported |
| Full decimal (1., 1.1, 1.1.1, 1.1.2) | 66313_R1 Methods | ✓ Supported |
| Non-numbered prose paragraphs with NOTE/CAUTION | 69633 Methods | Needs detection — P7.1 violation |
| Named sections + decimal sub-items (1.2.1) | 69311_R1 Case Report | Mixed — partial numbering |
| Ethics statement as first sub-section | 70479_R3 Methods | Detected separately |
| NOTE: and CAUTION: labels inline | Multiple files | Not violations — informational labels |

### Author Block Format Variations

| Format | Seen In |
|---|---|
| `Name1, Name2` with superscript numbers, affiliations below | 68033, 69633 |
| `Name1, MD; Name2, MD` with degree credentials and semicolons | 68880_R1 (OR) |
| `Name, Department, Institution...` all in one line per author | 69356_R2 (Review) |
| `Name*` with asterisk for corresponding author | 70479_R3 |
| Missing spaces after commas: `Zhu1,Jiang1,Chen1` | 69311_R1 |

### What QC Engine Currently Flags (from 70856_R1 — 63 comments observed)

Working correctly:
- Personal pronouns (we, you, our)
- "Protocol" in title
- Protocol step spacing (0 blank lines between steps)
- Missing ACKNOWLEDGEMENTS section
- En-dash for numeric ranges (4-12 → 4–12, "2 to 5" → 2–5)
- Temperature formatting (5°C → 5 °C)
- Time abbreviations (1 hour → 1 h, 5 minutes → 5 min)
- P-value formatting (P → p, italicization required)
- Citation spacing (space before superscript citation)

HIGH FALSE POSITIVE RISK identified:
- Reference author block: fires on ALL 13 references in 70856_R1 — East Asian
  and multi-part author names systematically fail `_AUTHOR_TOKEN_RE`
- Reference YVP pattern: fires on ALL 13 references — Nature-style format
  (Volume(Issue), Pages (Year)) is legitimate in some fields, not a universal error
- **These two reference rules likely have low real-world confidence — need monitoring**

### .doc Format Issue

- `68787_R2.doc` is old Word binary format — python-docx CANNOT open it
- Must be handled separately: either convert to docx first, or flag and skip with message
- This is a real-world edge case that will recur

### compare_final.py Critical Note

The finalized document (70479_R3_Finalized_Draft.docx) has section headings
WITHOUT colons while the submitted version may have colons. Paragraph fingerprinting
must normalize heading colons and strip "(Instructions)" template text before matching.

---

## Open Questions (not yet decided)

- Central server location: internal server vs. private cloud (AWS/Azure VPC)?
- Authentication for central DB: who manages editor access?
- `rule_library.json` ownership: who has write access to approve rules?
- Rollout plan: all editors at once vs. pilot with 1-2 editors first?
