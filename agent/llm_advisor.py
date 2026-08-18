# agent/llm_advisor.py
# =============================================================================
# LLM Advisor — Claude API integration.
# Runs ASYNC and NON-BLOCKING.  Never in the hot path of document processing.
#
# Responsibilities:
#   1. AMBIGUITY RESOLUTION — verify a specific finding when confidence is low
#      and the pattern is novel (not seen before in telemetry).
#   2. RULE DISCOVERY — given a cluster of uncovered patterns (from pattern_miner),
#      ask Claude to propose a new rule with regex and description.
#
# Context tiers (what gets sent to Claude — never the full manuscript):
#   TIER 1 — Snippet    : flagged token + 80 chars either side
#   TIER 2 — Paragraph  : full paragraph the flag fired in
#   TIER 3 — Section    : full section (references, protocol block)
#
# Setup:
#   Set env var ANTHROPIC_API_KEY with your API key.
#   Optionally set QC_LLM_MODEL (default: claude-sonnet-4-6)
#
# All Claude calls are logged to the verdicts table with source='llm_advisor'
# so humans can review and override AI verdicts in any feedback session.
# =============================================================================

from __future__ import annotations

import json
import os
import re
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

_HERE = Path(__file__).parent
sys.path.insert(0, str(_HERE))

from telemetry import (
    VERDICT_CORRECT, VERDICT_FALSE_POS, VERDICT_UNSURE,
    write_verdict, init_db, get_db_path
)

# ---------------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------------

MODEL       = os.environ.get("QC_LLM_MODEL", "claude-sonnet-4-6")
MAX_TOKENS  = 1024
TIMEOUT_SEC = 30

# Confidence threshold below which we ask Claude for verification
AMBIGUITY_THRESHOLD = float(os.environ.get("QC_AMBIGUITY_THRESHOLD", "0.70"))

# System prompt shared across all calls
_SYSTEM_PROMPT = """\
You are an expert scientific manuscript editor working for JoVE (Journal of \
Visualized Experiments). You review quality control findings on academic \
manuscripts and determine whether flagged issues are genuine errors or \
false positives. JoVE uses Vancouver citation style and strict SI unit formatting.

Be concise. Respond in valid JSON only. Never include markdown code fences."""


# ---------------------------------------------------------------------------
# CONTEXT TIER SELECTION
# ---------------------------------------------------------------------------

TIER_SNIPPET   = 1
TIER_PARAGRAPH = 2
TIER_SECTION   = 3


def _select_tier(rule_id: str) -> int:
    """
    Choose the appropriate context tier for a given rule.
    Sends the minimum context needed for accurate verification.
    """
    rule_upper = rule_id.upper()

    # Section-level context needed
    if any(rule_upper.startswith(p) for p in ("R5", "REFERENCE", "P7", "PROTOCOL")):
        return TIER_SECTION

    # Paragraph-level context needed
    if any(rule_upper.startswith(p) for p in ("S1", "STRUCTURAL", "C4", "CITATION")):
        return TIER_PARAGRAPH

    # Snippet is sufficient for unit/hygiene checks
    return TIER_SNIPPET


def _build_context(tier: int, snippet: Optional[str],
                   paragraph_text: Optional[str],
                   section_text: Optional[str]) -> str:
    """Return the appropriate text block for the chosen tier."""
    if tier == TIER_SECTION and section_text:
        return section_text[:3000]   # cap at 3000 chars — whole section
    if tier == TIER_PARAGRAPH and paragraph_text:
        return paragraph_text[:1000]
    if snippet:
        return snippet[:300]
    return paragraph_text[:500] if paragraph_text else ""


# ---------------------------------------------------------------------------
# CLAUDE API CLIENT
# ---------------------------------------------------------------------------

def _get_client():
    """Lazy-load the Anthropic client. Fails gracefully if not installed."""
    try:
        import anthropic
        api_key = os.environ.get("ANTHROPIC_API_KEY", "")
        if not api_key:
            raise RuntimeError("ANTHROPIC_API_KEY environment variable not set.")
        return anthropic.Anthropic(api_key=api_key)
    except ImportError:
        raise RuntimeError(
            "anthropic package not installed. Run: pip install anthropic"
        )


def _call_claude(prompt: str, system: Optional[str] = None) -> str:
    """Make a synchronous Claude API call. Returns raw text response."""
    client = _get_client()
    response = client.messages.create(
        model=MODEL,
        max_tokens=MAX_TOKENS,
        system=system or _SYSTEM_PROMPT,
        messages=[{"role": "user", "content": prompt}],
    )
    return response.content[0].text.strip()


# ---------------------------------------------------------------------------
# AMBIGUITY RESOLUTION
# ---------------------------------------------------------------------------

_VERIFY_PROMPT_TEMPLATE = """\
A QC rule fired on a manuscript passage. Determine if this is a genuine error \
or a false positive.

RULE:     {rule_id}
MESSAGE:  {message}
CONTEXT ({tier_label}):
---
{context}
---

Respond with exactly this JSON:
{{
  "verdict": "CORRECT" | "FALSE_POSITIVE" | "UNSURE",
  "confidence": 0.0-1.0,
  "reasoning": "one sentence"
}}"""


def verify_finding_async(
    decision_id: str,
    run_id: str,
    article_id: str,
    rule_id: str,
    message: str,
    snippet: Optional[str] = None,
    paragraph_text: Optional[str] = None,
    section_text: Optional[str] = None,
    db_path: Optional[str] = None,
) -> None:
    """
    Fire-and-forget: verify a finding in a background thread.
    Result is written to the verdicts table with source='llm_advisor'.
    The main QC run is NOT blocked.
    """
    def _worker():
        try:
            tier = _select_tier(rule_id)
            context = _build_context(tier, snippet, paragraph_text, section_text)

            tier_labels = {
                TIER_SNIPPET:   "Snippet (~160 chars)",
                TIER_PARAGRAPH: "Full paragraph",
                TIER_SECTION:   "Full section",
            }

            prompt = _VERIFY_PROMPT_TEMPLATE.format(
                rule_id=rule_id,
                message=message,
                tier_label=tier_labels[tier],
                context=context,
            )

            raw = _call_claude(prompt)

            # Parse JSON response
            # Strip any accidental markdown fences
            raw_clean = re.sub(r"```[a-z]*", "", raw).strip()
            data = json.loads(raw_clean)

            verdict_map = {
                "CORRECT":       VERDICT_CORRECT,
                "FALSE_POSITIVE": VERDICT_FALSE_POS,
                "UNSURE":        VERDICT_UNSURE,
            }
            verdict = verdict_map.get(data.get("verdict", "UNSURE"), VERDICT_UNSURE)

            write_verdict(
                decision_id=decision_id,
                run_id=run_id,
                article_id=article_id,
                rule_id=rule_id,
                verdict=verdict,
                source="llm_advisor",
                annotator=f"claude/{MODEL}",
                db_path=db_path,
            )

        except Exception as e:
            # Never crash the main process — just log silently
            _log_error(f"verify_finding_async failed for {rule_id}: {e}")

    t = threading.Thread(target=_worker, daemon=True, name=f"llm-verify-{rule_id[:20]}")
    t.start()


# ---------------------------------------------------------------------------
# RULE DISCOVERY
# ---------------------------------------------------------------------------

_RULE_DISCOVERY_PROMPT = """\
You are helping build an automated QC system for JoVE (Journal of Visualized \
Experiments) academic manuscripts. The following text snippets were all \
manually flagged as errors by editors, but no existing QC rule caught them.

ARTICLE TYPE: {article_type}
FLAGGED SNIPPETS ({count} examples):
---
{snippets}
---

Analyse the pattern across these snippets and propose a new QC rule.

Respond with exactly this JSON (no markdown):
{{
  "rule_name": "Short descriptive name",
  "description": "What the rule checks for",
  "example_error": "Example of violating text",
  "example_correct": "Example of correct text",
  "regex_pattern": "Python regex pattern to detect the issue",
  "regex_flags": "re.IGNORECASE" or "",
  "applicable_sections": ["PROTOCOL", "INTRODUCTION", ...] or ["ALL"],
  "confidence": 0.0-1.0,
  "reasoning": "Why these examples share a common rule"
}}"""


def propose_rule(
    snippets: List[str],
    article_type: str = "Methods Article",
) -> Optional[Dict[str, Any]]:
    """
    Given a cluster of uncovered error snippets, ask Claude to propose a new rule.
    Returns a dict with rule details, or None if the call fails.

    This is called by pattern_miner.py — always human-reviewed before activation.
    """
    if not snippets:
        return None

    formatted = "\n".join(f"{i+1}. «{s[:200]}»" for i, s in enumerate(snippets))

    prompt = _RULE_DISCOVERY_PROMPT.format(
        article_type=article_type,
        count=len(snippets),
        snippets=formatted,
    )

    try:
        raw = _call_claude(prompt)
        raw_clean = re.sub(r"```[a-z]*", "", raw).strip()
        data = json.loads(raw_clean)
        data["status"]     = "PROPOSED"
        data["confidence"] = 0.0
        data["source"]     = f"llm_advisor/claude/{MODEL}"
        return data
    except Exception as e:
        _log_error(f"propose_rule failed: {e}")
        return None


# ---------------------------------------------------------------------------
# BATCH VERIFICATION HELPER (for post-run review sessions)
# ---------------------------------------------------------------------------

def verify_low_confidence_findings(
    decisions: list,
    confidence_threshold: float = AMBIGUITY_THRESHOLD,
    db_path: Optional[str] = None,
) -> int:
    """
    Given a list of decision dicts (from telemetry), fire async verification
    for any decision whose rule_id has confidence below the threshold.

    Returns number of async jobs launched.

    Called optionally at end of a QC run (non-blocking — all fire in background).
    """
    from confidence_tracker import get_confidence

    launched = 0
    for dec in decisions:
        rule_id = dec.get("rule_id", "")
        if not rule_id or dec.get("status") != "FAIL":
            continue

        conf = get_confidence(rule_id, db_path)
        # Only verify if we have some data but confidence is borderline,
        # OR if we've never seen this pattern before (conf is None → novel)
        if conf is not None and conf >= confidence_threshold:
            continue

        snippet   = dec.get("raw_text_snippet")
        anchor    = dec.get("anchor_token")
        message   = dec.get("message", "")

        verify_finding_async(
            decision_id=dec["decision_id"],
            run_id=dec["run_id"],
            article_id=dec["article_id"],
            rule_id=rule_id,
            message=message,
            snippet=snippet,
            paragraph_text=snippet,   # same for tier selection
            db_path=db_path,
        )
        launched += 1

    return launched


# ---------------------------------------------------------------------------
# INTERNAL LOGGING
# ---------------------------------------------------------------------------

def _log_error(msg: str) -> None:
    """Write to stderr — never raises, never blocks."""
    try:
        print(f"[llm_advisor] ERROR: {msg}", file=sys.stderr)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# QUICK TEST (run directly to verify API connectivity)
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    print("[llm_advisor] Testing Claude API connectivity...")
    try:
        result = _call_claude(
            "Reply with exactly this JSON: {\"status\": \"ok\", \"model\": \"" + MODEL + "\"}"
        )
        print(f"  Response: {result}")
        print("  ✓ API connection successful.")
    except Exception as e:
        print(f"  ✗ Failed: {e}")
        print("  Make sure ANTHROPIC_API_KEY is set and anthropic package is installed.")
