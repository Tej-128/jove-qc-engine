"""
editor_engine.py — JoVE QC Editor Engine
=========================================

Transforms QCResult FAILs from the detection engines into Word tracked
changes (<w:del> / <w:ins>) injected directly into the DOCX XML.

DESIGN CONTRACT — inviolable:
  ─ Zero detection logic. Every fix is derived solely from
    QCResult.message + QCResult.anchor_token exactly as emitted by
    the other engines.  Nothing is re-detected here.
  ─ Each FAIL becomes either a tracked change OR a balloon comment,
    NEVER both.
  ─ Highlights are completely ignored. The editor searches paragraph
    XML fresh, independent of whether highlight_token() split runs
    correctly (it often doesn't — that is fine).
  ─ Graceful fallback on every failure path: the result moves to
    `unhandled` (balloon comment) without raising an exception.
  ─ Revision author = per-rule label so Word's Review pane lets an
    editor choose "Accept All Changes By <rule>" in one click.

Entry point:
    fixes, unhandled = run_editor_engine(docx_path, results)

    fixes     — List[EditorFix]  tracked changes successfully injected;
                                 suppressed from balloon comments.
    unhandled — List[QCResult]   to be passed to apply_comments() in
                                 run_master_engine.
"""

import copy
import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from typing import List, Optional, Tuple

try:
    from lxml import etree as LET
    _LXML = True
except ImportError:
    _LXML = False

from core_utils import QCResult


# ─────────────────────────────────────────────────────────────────────────────
# XML / namespace constants
# ─────────────────────────────────────────────────────────────────────────────

_W_NS     = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_XML_NS   = "http://www.w3.org/XML/1998/namespace"
_REV_DATE = "2026-01-01T00:00:00Z"


def _w(tag: str) -> str:
    return f"{{{_W_NS}}}{tag}"


# ─────────────────────────────────────────────────────────────────────────────
# Ambiguous unit pairs — editor skips these for "Unit case normalization".
# Comparison uses .lower() on both sides so Unicode case is handled correctly.
# Example: "µM".lower() == "µm", so the tuple stored is ("um", "µm").
# ─────────────────────────────────────────────────────────────────────────────

_AMBIGUOUS_PAIRS: frozenset = frozenset()
# Ambiguous-pair guard removed — editors review and reject incorrect suggestions.


# ─────────────────────────────────────────────────────────────────────────────
# Fixable check whitelist
# All names are POST-stripping (QCResult.__post_init__ removes "X0.0 " prefix).
#
# EXCLUDED by design (comment-only):
#   "Centrifugation format"                  U2.17 — needs RCF value
#   "P-Value Format"                         U2.10 — italic = run property
#   "Commercial/proprietary term…"           S3.6  — too risky, small list
#   "Protocol lettered pointers"             S3.8  — structural
#   All S1.x structural checks               — no deterministic text swap
#   All P7.x protocol checks                 — structural
#   All reference formatting checks          — multi-field logic
#   "Citation spacing"                       — deferred (run reordering)
#   "Citations before punctuation"           — deferred (run reordering)
#   "Abstract contains NO citations"         — structural
#   "Deduplicate citations per paragraph"    — cannot auto-deduplicate
#   "Superscript numeric citations only"     — bracket style, structural
# ─────────────────────────────────────────────────────────────────────────────

_FIXABLE: frozenset = frozenset({
    # ── Unit engine ──────────────────────────────────────────────────────────
    "Unit spacing",                             # U2.1
    "Unit case normalization",                  # U2.2  (ambiguous pairs removed — editors reject)
    "Units written in full after numeral",      # U2.3
    "Percent spacing",                          # U2.4
    "Temperature formatting",                   # U2.5
    "Time abbreviations",                       # U2.6
    "Definition operator spacing",              # U2.10 spacing
    "p-value formatting",                       # U2.10 spacing (NOT italic fix)
    "En-dash for numeric ranges",               # U2.11
    "Operator spacing (entity modifier)",       # U2.12
    "Chemical dot notation (use middle dot)",   # U2.13
    "Magnification",                            # U2.14
    "Slash unit formatting",                    # U2.15
    "Trademark symbol",                         # U2.18 pure deletion
    # ── Text hygiene engine ──────────────────────────────────────────────────
    # "Double spaces detected"  REMOVED — too noisy, not flagged as tracked change
    "Space before punctuation",                 # S3.2
    "Missing space after punctuation",          # S3.3 (comma/colon/semicolon)
    "Missing space after period",               # S3.3 (sentence boundary)
    # "Centrifugation rpm format"  REMOVED — leave as balloon comment
    "Figure callout formatting",                # S3.5
    "Table callout formatting",                 # S3.5
    "Repeated word",                            # S3.7
    # ── Citation engine ──────────────────────────────────────────────────────
    "Citation spacing",                         # space between word and sup — cross-run handler
    "Citations before punctuation",             # sup before punct — cross-run handler
    "Citation format (No spaces)",              # cluster space removal
    "Citation format (Comma separation)",       # missing comma insertion
    # "Citation range format (…)"  — dynamic name: matched via startswith()
})


# ─────────────────────────────────────────────────────────────────────────────
# EditorFix — immutable record of one successfully injected tracked change
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class EditorFix:
    para_index:   int
    rule:         str   # stripped check name used as Word revision author label
    original:     str   # text placed inside <w:del>
    proposed:     str   # text placed inside <w:ins>  ("" = pure deletion)
    anchor_token: str   # QCResult.anchor_token that was searched for


# ─────────────────────────────────────────────────────────────────────────────
# Fix parser
# Derives (original, proposed) exclusively from QCResult.message and
# QCResult.anchor_token.  Zero document re-detection happens here.
# Returns (None, None) when a precise safe fix cannot be determined.
# ─────────────────────────────────────────────────────────────────────────────

def _parse_fix(result: QCResult) -> Tuple[Optional[str], Optional[str]]:
    """
    Returns (original, proposed) or (None, None).
    original — exact string to wrap in <w:del>
    proposed — replacement for <w:ins>; "" = pure deletion (no <w:ins>)
    """
    msg   = result.message      or ""
    token = result.anchor_token or ""
    check = result.check        or ""

    # ─── U2.2  Unit case normalization ────────────────────────────────────────
    # MUST be first: message uses "Expected unit:" not "Expected:" so it
    # must not accidentally fall through to Pattern 1.
    # Message:      "Expected unit: 'mL' (found 'ml')"
    # anchor_token: full original match e.g. "10 ml²" (number + unit + exponent)
    if check == "Unit case normalization":
        m = re.search(r"Expected unit:\s*'(.+?)'\s*\(found\s*'(.+?)'\)", msg)
        if not m:
            return None, None
        proposed_unit = m.group(1)   # e.g. "mL"
        found_unit    = m.group(2)   # e.g. "ml"
        # Guard: skip ambiguous case flips that change physical meaning
        if (found_unit.lower(), proposed_unit.lower()) in _AMBIGUOUS_PAIRS:
            return None, None
        if not token:
            return None, None
        # Reconstruct proposed preserving the numeric prefix and any exponent.
        # token format: "{num}[sep]{found_unit}[exp]"  e.g. "10 ml²"
        nm = re.match(r"^(\d+(?:\.\d+)?)\s*", token)
        if not nm:
            return None, None
        rest = token[nm.end():]          # e.g. "ml²" or "ml"
        if rest.startswith(found_unit):
            exp = rest[len(found_unit):]  # e.g. "²" or ""
            return token, f"{nm.group(1)} {proposed_unit}{exp}"
        return None, None

    # ─── S3.4  Centrifugation rpm format ──────────────────────────────────────
    # Three distinct sub-messages from _rule_centrifugation_rpm.
    if check == "Centrifugation rpm format":
        if not token:
            return None, None
        if "Missing space before rpm" in msg:
            # anchor e.g. "1500rpm" → "1500 rpm"
            m = re.match(r"^(\d+(?:\.\d+)?)(?:r\.?p\.?m\.?|rpm|RPM)\b", token, re.I)
            if m:
                return token, f"{m.group(1)} rpm"
        elif "lowercase" in msg:
            # anchor e.g. "RPM" → "rpm"
            return token, "rpm"
        elif "without periods" in msg:
            # anchor e.g. "r.p.m." → "rpm"
            return token, "rpm"
        return None, None

    # ─── Pattern 1: "Expected: 'proposed' (found 'original')" ─────────────────
    # Engines: U2.1 U2.3 U2.4 U2.5 U2.6 U2.10(def) U2.10(pval) U2.15
    m = re.search(r"Expected:\s*'(.+?)'\s*\(found\s*'(.+?)'\)", msg)
    if m:
        return m.group(2), m.group(1)   # (found=original, Expected=proposed)

    # ─── Pattern 2: "Use/Remove …: 'proposed' (found 'original')" ─────────────
    # Engines: U2.11 U2.12 U2.13 U2.14
    # [^:]* safely consumes descriptive text between "Use/Remove" and ":" that
    # does not itself contain a colon (e.g. "Use middle dot for chemical dot-adducts/hydrates").
    m = re.search(r"(?:Use|Remove)[^:]*:\s*'(.+?)'\s*\(found\s*'(.+?)'\)", msg)
    if m:
        return m.group(2), m.group(1)

    # ─── Pattern 3: Figure / Table callout ────────────────────────────────────
    # Message: "Non-standard figure callout 'Fig. 1'. Use 'Figure 1'."
    # Message: "Non-standard table callout 'Tab. 1'. Use 'Table 1'."
    m = re.search(
        r"Non-standard (?:figure|table) callout '(.+?)'\.\s*Use '(.+?)'",
        msg, re.DOTALL
    )
    if m:
        return m.group(1), m.group(2)

    # ─── Pattern 4: Trademark removal ─────────────────────────────────────────
    # Message: "Trademark symbol ('™') found — kindly remove."
    m = re.search(r"Trademark symbol \('(.+?)'\)", msg)
    if m:
        return m.group(1), ""   # proposed="" → pure deletion, no <w:ins>

    # ─── Pattern 5: Citation range hyphen → en dash ───────────────────────────
    # Message: "Citation range '¹-³' uses a hyphen. Replace '-' with an en dash '–' → '¹–³'."
    # anchor_token: the cluster containing the hyphen (e.g. "¹-³")
    m = re.search(r"Replace\s+'-'\s+with an en dash[^→]*→\s*'(.+?)'", msg)
    if m and token:
        corrected = m.group(1)
        if corrected != token:
            return token, corrected
        return None, None

    # ─── Pattern 6: Citation cluster "e.g., 'X' instead of 'Y'" ──────────────
    # "Citation format (No spaces)":       "Remove spaces … (e.g., '1,2' instead of '1, 2')."
    # "Citation format (Comma separation)":"Multiple … comma separated (e.g., '1,2' instead of '12')."
    # anchor_token: cl["raw_cluster"] — exact text from document, used as search target
    m = re.search(r"e\.g\.,\s*'(.+?)'\s+instead of\s*'(.+?)'", msg)
    if m and token:
        proposed_form = m.group(1)
        # Use anchor_token as the search string (matches what's in the doc exactly)
        return token, proposed_form

    # ─── Pattern 7: Repeated word ─────────────────────────────────────────────
    # Message:      "Repeated word detected (e.g., 'the the')."
    # anchor_token: e.g. "the the" — keep first word, delete the duplicate
    if "Repeated word" in msg and token:
        words = token.split()
        if len(words) >= 2 and words[0].lower() == words[-1].lower():
            return token, words[0]

    # ─── Pattern 8: Space before punctuation ──────────────────────────────────
    # Message:      "Found a space before punctuation/closing bracket. Remove the space."
    # anchor_token: e.g. " ,"  " ;"  " )"  — leading whitespace + punct char
    if "space before punctuation" in msg.lower() and token and token[0] == " ":
        return token, token.lstrip()

    # ─── Pattern 9: Missing space after punctuation (2-char anchor) ───────────
    # Message:      "Missing space after punctuation (e.g., 'word,word' -> 'word, word')."
    # anchor_token: e.g. ",w"  ":3"  (punct char + first char of next word)
    if "missing space after punctuation" in msg.lower() and token and len(token) == 2:
        return token, f"{token[0]} {token[1]}"

    # ─── Pattern 10: Missing space after period ────────────────────────────────
    # Message:      "Missing space after period at sentence boundary."
    # anchor_token: e.g. "method.The"  "results.We"  "1.The"
    if "missing space after period" in msg.lower() and token:
        dot = token.find(".")
        if 0 < dot < len(token) - 1:
            return token, f"{token[:dot + 1]} {token[dot + 1:]}"

    # ─── Pattern 11: Citation spacing ────────────────────────────────────────
    # ALWAYS return (None, None) — forces routing to _fix_citation_spacing_cross_run.
    #
    # WHY: _inject_tracked_change would find "word " in a single run and wrap the
    # ENTIRE word+space in del+ins — showing as ~~word~~ word in Word.
    # _fix_citation_spacing_cross_run deletes ONLY the space character, leaving
    # the word untouched. This is the correct surgical fix.
    if check == "Citation spacing":
        return None, None

    # ─── Pattern 12: Citations before punctuation ─────────────────────────────
    # Message:      "Superscript citation appears before punctuation…"
    # anchor_token: citation_text + punct_char e.g. "³."  "¹²,"
    # Requires cross-run node surgery — standard inject always fails,
    # cross-run handler _fix_citation_before_punct() does the real work.
    if check == "Citations before punctuation":
        if not token or len(token) < 2:
            return None, None
        # Return swapped form so no-op guard is not triggered
        return token, token[-1] + token[:-1]   # e.g. "³." → ".³"

    return None, None


# ─────────────────────────────────────────────────────────────────────────────
# XML helpers
# ─────────────────────────────────────────────────────────────────────────────

def _collect_active_runs(elem) -> list:
    """
    Return all <w:r> elements inside `elem` that are NOT already inside an
    existing <w:del> or <w:ins> tracked change.
    Descends into hyperlinks, SDT content controls, etc.
    """
    result = []

    def _walk(node, in_change: bool) -> None:
        local = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if local in ("del", "ins"):
            for child in node:
                _walk(child, True)
            return
        if local == "r" and not in_change:
            result.append(node)
            return
        for child in node:
            _walk(child, in_change)

    _walk(elem, False)
    return result


def _build_run_text_map(runs: list) -> Tuple[str, list]:
    """
    Build (full_text, [(run, start_pos, end_pos), ...]).
    Concatenates the <w:t> text of each active run in order.
    """
    parts, run_map, pos = [], [], 0
    for r in runs:
        t    = r.find(_w("t"))
        text = (t.text or "") if t is not None else ""
        run_map.append((r, pos, pos + len(text)))
        parts.append(text)
        pos += len(text)
    return "".join(parts), run_map


def _normalize_for_search(s: str) -> str:
    """
    Normalize Unicode variants so token search is robust across encoding
    differences between what the engine stored and raw XML characters.
    All substitutions are strictly 1:1 in character length (preserves offsets).
    """
    return (
        s.replace("\u03BC", "\u00B5")   # Greek mu → micro sign
         .replace("\u2212", "-")         # true minus sign → hyphen-minus
         .replace("\u00A0", " ")         # non-breaking space → regular space
         .replace("\u2009", " ")         # thin space → regular space
         .replace("\u202F", " ")         # narrow non-breaking space → regular space
    )


def _find_token_in_run_map(
    full_text: str,
    run_map:   list,
    token:     str,
) -> Tuple[Optional[object], int, Optional[str]]:
    """
    Locate `token` within `full_text`, with Unicode-normalized fallback.

    Returns (run, offset_in_run, actual_doc_text) when token falls entirely
    within a single run.

    Returns (None, -1, None) when:
      • token is not found anywhere in the paragraph, OR
      • token spans multiple runs (safe fallback: emit balloon comment)
    """
    norm_full = _normalize_for_search(full_text)

    for candidate in (token, _normalize_for_search(token)):
        norm_cand = _normalize_for_search(candidate)
        for haystack, needle in (
            (norm_full, norm_cand),   # normalized search first
            (full_text, candidate),   # raw search as fallback
        ):
            idx = haystack.find(needle)
            if idx == -1:
                continue
            end_idx     = idx + len(candidate)
            actual_text = full_text[idx:end_idx]   # exact bytes in document

            for run, rs, re_ in run_map:
                if rs <= idx and end_idx <= re_:
                    return run, idx - rs, actual_text

            # Spans multiple runs — cannot safely split → fall back to comment
            return None, -1, None

    return None, -1, None


def _make_run_with_text(rPr_elem, text: str):
    """Build a new <w:r> with an optional copied <w:rPr> and the given text."""
    r = LET.Element(_w("r"))
    if rPr_elem is not None:
        r.append(copy.deepcopy(rPr_elem))
    t = LET.SubElement(r, _w("t"))
    t.text = text
    if text != text.strip() or text.startswith(" ") or text.endswith(" "):
        t.set(f"{{{_XML_NS}}}space", "preserve")
    return r


def _inject_single_run_change(
    para_elem,
    run,
    run_text:        str,
    offset:          int,
    tok_len:         int,
    actual_original: str,
    proposed:        str,
    rule:            str,
    rev_ids:         list,
) -> bool:
    """
    Atomically replace `run_text[offset : offset+tok_len]` with
    <w:del actual_original> + optional <w:ins proposed>.

    `rev_ids` is a single-element mutable list used as a shared counter.
    Returns True on success; False if the parent element is inaccessible.
    """
    before_text = run_text[:offset]
    after_text  = run_text[offset + tok_len:]
    rPr         = run.find(_w("rPr"))
    parent      = run.getparent()
    if parent is None:
        return False

    insert_pos = list(parent).index(run)
    elems      = []
    author     = f"JoVE QC \u2014 {rule}"

    # 1 — before-text run (text preceding the match in this run)
    if before_text:
        elems.append(_make_run_with_text(rPr, before_text))

    # 2 — <w:del> wrapping the original (deleted) text
    del_el = LET.Element(_w("del"))
    del_el.set(_w("id"),     str(rev_ids[0]));  rev_ids[0] += 1
    del_el.set(_w("author"), author)
    del_el.set(_w("date"),   _REV_DATE)
    del_r  = LET.SubElement(del_el, _w("r"))
    if rPr is not None:
        del_r.append(copy.deepcopy(rPr))
    del_t  = LET.SubElement(del_r, _w("delText"))
    del_t.text = actual_original
    del_t.set(f"{{{_XML_NS}}}space", "preserve")
    elems.append(del_el)

    # 3 — <w:ins> wrapping the proposed replacement (omitted for pure deletions)
    if proposed:
        ins_el = LET.Element(_w("ins"))
        ins_el.set(_w("id"),     str(rev_ids[0]));  rev_ids[0] += 1
        ins_el.set(_w("author"), author)
        ins_el.set(_w("date"),   _REV_DATE)
        ins_r  = LET.SubElement(ins_el, _w("r"))
        if rPr is not None:
            ins_r.append(copy.deepcopy(rPr))
        ins_t  = LET.SubElement(ins_r, _w("t"))
        ins_t.text = proposed
        if proposed != proposed.strip() or proposed.startswith(" ") or proposed.endswith(" "):
            ins_t.set(f"{{{_XML_NS}}}space", "preserve")
        elems.append(ins_el)

    # 4 — after-text run (text following the match in this run)
    if after_text:
        elems.append(_make_run_with_text(rPr, after_text))

    # Replace original run atomically
    parent.remove(run)
    for i, el in enumerate(elems):
        parent.insert(insert_pos + i, el)

    return True


def _inject_tracked_change(
    para_elem,
    original: str,
    proposed: str,
    rule:     str,
    rev_ids:  list,
) -> bool:
    """
    Find `original` text in para_elem's active runs and wrap it in a tracked
    change.  Searches fresh from XML — highlight state is irrelevant.
    Returns True if injection was successful.
    """
    runs               = _collect_active_runs(para_elem)
    full_text, run_map = _build_run_text_map(runs)

    run, offset, actual = _find_token_in_run_map(full_text, run_map, original)
    if run is None:
        return False

    t        = run.find(_w("t"))
    run_text = (t.text or "") if t is not None else ""

    return _inject_single_run_change(
        para_elem, run, run_text,
        offset, len(actual),
        actual, proposed,
        rule, rev_ids,
    )


def _fix_one_double_space(
    para_elem,
    rule:    str,
    rev_ids: list,
) -> bool:
    """
    Find and fix the first intra-run double space in `para_elem`.
    Returns True if a tracked change was injected, False otherwise.

    Cross-run double spaces (trailing space on one run + leading space on next)
    are not handled — they stay as balloon comments.
    """
    for run in list(_collect_active_runs(para_elem)):
        t = run.find(_w("t"))
        if t is None or not t.text:
            continue
        text = t.text
        idx  = text.find("  ")
        if idx == -1:
            continue
        return _inject_single_run_change(
            para_elem, run, text,
            idx, 2,
            "  ", " ",
            rule, rev_ids,
        )
    return False


def _fix_double_spaces_in_paragraph(
    para_elem,
    rule:    str,
    rev_ids: list,
) -> int:
    """
    Fix ALL intra-run double spaces in the paragraph by looping
    _fix_one_double_space until no more remain.
    Returns the count of tracked changes injected.
    """
    total = 0
    while _fix_one_double_space(para_elem, rule, rev_ids):
        total += 1
    return total


# ─────────────────────────────────────────────────────────────────────────────
# Superscript run detector (shared by cross-run handlers)
# ─────────────────────────────────────────────────────────────────────────────

_UNICODE_SUP_DIGITS = set("⁰¹²³⁴⁵⁶⁷⁸⁹")
_SUP_HYPHEN_CHARS   = {"-", "\u2013", "\u2010", "\u2011", "\u2212"}


def _is_superscript_run(run) -> bool:
    """
    Return True when the run carries superscript formatting OR contains
    only Unicode superscript digits (Pattern A citations use normal runs
    with Unicode characters rather than the vertAlign property).
    """
    rpr = run.find(_w("rPr"))
    if rpr is not None:
        vert = rpr.find(_w("vertAlign"))
        if vert is not None and vert.get(_w("val")) == "superscript":
            return True
    t = run.find(_w("t"))
    if t is not None and t.text and t.text.strip():
        if all(c in _UNICODE_SUP_DIGITS for c in t.text.strip()):
            return True
    return False


# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citation spacing  (word ³  →  word³)
# ─────────────────────────────────────────────────────────────────────────────

def _next_content_idx(runs: list, from_idx: int) -> int:
    """Return index of first run with non-empty text at or after from_idx. -1 if none."""
    for j in range(from_idx, len(runs)):
        t = runs[j].find(_w("t"))
        if t is not None and t.text and t.text.strip():
            return j
    return -1


def _prev_content_idx(runs: list, from_idx: int) -> int:
    """Return index of first run with non-empty text at or before from_idx. -1 if none."""
    for j in range(from_idx, -1, -1):
        t = runs[j].find(_w("t"))
        if t is not None and t.text and t.text.strip():
            return j
    return -1


def _fix_citation_spacing_cross_run(
    para_elem,
    anchor_token: str,
    rule:         str,
    rev_ids:      list,
) -> bool:
    """
    Remove the space between a word and its superscript citation.

    ROOT CAUSE DISCOVERED: Word inserts 10-25 empty runs (proofErr, language,
    spell-check markers) between the word run and the citation run. All pattern
    checks MUST use _next_content_idx / _prev_content_idx to skip past these.

    Pattern 1 (SA1) - trailing space on the word run:
        Run_word("strategies ") | [0-N empty runs] | Run_sup("3")
        Fix: delete trailing space(s) from Run_word.

    Pattern 2 (SA3) - leading space on the sup run:
        Run_word("strategies") | [0-N empty runs] | Run_sup(" 3")
        Fix: delete leading space from Run_sup.

    Pattern 3 (SA2) - standalone space run between word and sup:
        Run_word("well-being") | Run_space(" ") | [0-N empty runs] | Run_sup("2")
        Fix: delete the standalone space run entirely.
    """
    runs      = _collect_active_runs(para_elem)
    norm_anch = _normalize_for_search(anchor_token or "")

    for i, run in enumerate(runs):
        t = run.find(_w("t"))
        if t is None or not t.text:
            continue
        text      = t.text
        norm_text = _normalize_for_search(text)

        # Pattern 1 (SA1): word run ends with trailing space
        if not _is_superscript_run(run) and text[-1] in "    ":
            if not anchor_token or norm_text.rstrip("    ").endswith(norm_anch):
                nxt_idx = _next_content_idx(runs, i + 1)
                if nxt_idx != -1 and _is_superscript_run(runs[nxt_idx]):
                    stripped    = text.rstrip("    ")
                    space_start = len(stripped)
                    trailing    = text[space_start:]
                    if trailing:
                        return _inject_single_run_change(
                            para_elem, run, text,
                            space_start, len(trailing),
                            trailing, "",
                            rule, rev_ids,
                        )

        # Pattern 2 (SA3): sup run has leading space
        if _is_superscript_run(run) and text[0] in "    ":
            prev_idx = _prev_content_idx(runs, i - 1)
            if prev_idx != -1 and not _is_superscript_run(runs[prev_idx]):
                prev_t    = runs[prev_idx].find(_w("t"))
                prev_text = (prev_t.text or "") if prev_t is not None else ""
                if not anchor_token or _normalize_for_search(prev_text).rstrip(" ").endswith(norm_anch):
                    return _inject_single_run_change(
                        para_elem, run, text,
                        0, 1,
                        text[0], "",
                        rule, rev_ids,
                    )

        # Pattern 3 (SA2): standalone whitespace run between word and sup
        if text.strip() == "" and not _is_superscript_run(run):
            nxt_idx  = _next_content_idx(runs, i + 1)
            prev_idx = _prev_content_idx(runs, i - 1)
            if (nxt_idx != -1 and prev_idx != -1
                    and _is_superscript_run(runs[nxt_idx])
                    and not _is_superscript_run(runs[prev_idx])):
                prev_t    = runs[prev_idx].find(_w("t"))
                prev_text = (prev_t.text or "") if prev_t is not None else ""
                if not anchor_token or _normalize_for_search(prev_text).rstrip(" ").endswith(norm_anch):
                    return _inject_single_run_change(
                        para_elem, run, text,
                        0, len(text),
                        text, "",
                        rule, rev_ids,
                    )

    return False
# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citation format (Comma separation)  (⁶ ⁷  →  ⁶,⁷)
# ─────────────────────────────────────────────────────────────────────────────

def _fix_citation_comma_cross_run(
    para_elem,
    anchor_token: str,
    rule:         str,
    rev_ids:      list,
) -> bool:
    """
    Fix a space between two consecutive superscript citation runs by:
      1. Deleting the standalone space run (or trailing/leading space).
      2. Inserting a comma immediately after the first sup run.

    anchor_token = "6 7"  (the raw cluster text including the space)
    proposed     = "6,7"  (derived by citation engine: remove space, add comma)

    Structure handled:
      SUP("6") | SPACE_RUN(" ") | [0-N empty runs] | SUP("7")
    Fix:
      SUP("6") | del(SPACE_RUN) | ins(",") | SUP("7")
    """
    if not anchor_token:
        return False

    runs = _collect_active_runs(para_elem)
    author = f"JoVE QC — {rule}"

    for i, run in enumerate(runs):
        t = run.find(_w("t"))
        if t is None or not t.text:
            continue
        text = t.text

        # This must be a superscript run (the first citation in the pair)
        if not _is_superscript_run(run):
            continue

        # The anchor_token starts with this run's text
        norm_text = _normalize_for_search(text)
        norm_anch = _normalize_for_search(anchor_token)
        if not norm_anch.startswith(norm_text.strip()):
            continue

        # Find the next content run — must be a sup run (the second citation)
        nxt_idx = _next_content_idx(runs, i + 1)
        if nxt_idx == -1 or not _is_superscript_run(runs[nxt_idx]):
            continue

        # There must be a whitespace-only run between them
        space_run = None
        for j in range(i + 1, nxt_idx):
            sp_t = runs[j].find(_w("t"))
            if sp_t is not None and sp_t.text is not None and sp_t.text.strip() == "":
                space_run = runs[j]
                break

        if space_run is None:
            # No standalone space — check if first sup ends with space
            if text.endswith(" "):
                # SA1-style: strip trailing space, insert comma after stripped run
                parent = run.getparent()
                if parent is None:
                    continue
                insert_pos = list(parent).index(run)
                # del(trailing space) 
                result = _inject_single_run_change(
                    para_elem, run, text,
                    len(text.rstrip(" ")), len(text) - len(text.rstrip(" ")),
                    text[len(text.rstrip(" ")):], ",",
                    rule, rev_ids,
                )
                return result
            continue

        # Delete the space run and insert comma after first sup
        sp_t = space_run.find(_w("t"))
        sp_text = sp_t.text if sp_t is not None else " "
        parent = space_run.getparent()
        if parent is None:
            continue

        rpr = run.find(_w("rPr"))  # use first sup's formatting for comma
        insert_pos = list(parent).index(space_run)

        # del(space_run)
        del_el = LET.Element(_w("del"))
        del_el.set(_w("id"),     str(rev_ids[0])); rev_ids[0] += 1
        del_el.set(_w("author"), author)
        del_el.set(_w("date"),   _REV_DATE)
        del_r = LET.SubElement(del_el, _w("r"))
        if rpr is not None:
            del_r.append(copy.deepcopy(rpr))
        del_t = LET.SubElement(del_r, _w("delText"))
        del_t.text = sp_text
        del_t.set(f"{{{_XML_NS}}}space", "preserve")

        # ins(",")
        ins_el = LET.Element(_w("ins"))
        ins_el.set(_w("id"),     str(rev_ids[0])); rev_ids[0] += 1
        ins_el.set(_w("author"), author)
        ins_el.set(_w("date"),   _REV_DATE)
        ins_r = LET.SubElement(ins_el, _w("r"))
        if rpr is not None:
            ins_r.append(copy.deepcopy(rpr))
        ins_t = LET.SubElement(ins_r, _w("t"))
        ins_t.text = ","

        parent.remove(space_run)
        parent.insert(insert_pos, ins_el)
        parent.insert(insert_pos, del_el)

        return True

    return False


# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citations before punctuation  (word³.  →  word.³)
# ─────────────────────────────────────────────────────────────────────────────

def _fix_citation_before_punct(
    para_elem,
    anchor_token: str,
    rule:         str,
    rev_ids:      list,
) -> bool:
    """
    Move a superscript citation from before a punctuation mark to after it.
    anchor_token = citation_text + punct_char  e.g. "³."  "¹²,"

    Tracked-change representation:
      <w:del>citation</w:del>         at original position
      In the following run:
        <w:del>punct</w:del>
        <w:ins>punct + citation (superscript)</w:ins>
    """
    if not anchor_token or len(anchor_token) < 2:
        return False

    punct_char = anchor_token[-1]
    cit_text   = anchor_token[:-1]
    norm_cit   = _normalize_for_search(cit_text)
    author     = f"JoVE QC \u2014 {rule}"

    runs = _collect_active_runs(para_elem)

    for i, run in enumerate(runs):
        t = run.find(_w("t"))
        if t is None or not t.text:
            continue
        if _normalize_for_search(t.text) != norm_cit:
            continue
        if not _is_superscript_run(run):
            continue

        # Next run must start with punct_char
        if i + 1 >= len(runs):
            continue
        next_run = runs[i + 1]
        nt = next_run.find(_w("t"))
        if nt is None or not nt.text or not nt.text.startswith(punct_char):
            continue

        parent      = run.getparent()
        next_parent = next_run.getparent()
        if parent is None or next_parent is None:
            return False

        rpr      = run.find(_w("rPr"))
        next_rpr = next_run.find(_w("rPr"))
        run_idx  = list(parent).index(run)
        next_idx = list(next_parent).index(next_run)

        # Step 1: wrap citation run in <w:del>
        del1 = LET.Element(_w("del"))
        del1.set(_w("id"),     str(rev_ids[0])); rev_ids[0] += 1
        del1.set(_w("author"), author)
        del1.set(_w("date"),   _REV_DATE)
        del1_r = LET.SubElement(del1, _w("r"))
        if rpr is not None:
            del1_r.append(copy.deepcopy(rpr))
        del1_t = LET.SubElement(del1_r, _w("delText"))
        del1_t.text = t.text
        del1_t.set(f"{{{_XML_NS}}}space", "preserve")

        parent.remove(run)
        parent.insert(run_idx, del1)

        # Step 2: in next_run replace leading punct with del(punct) + ins(punct + citation)
        next_text   = nt.text
        after_punct = next_text[len(punct_char):]

        del2 = LET.Element(_w("del"))
        del2.set(_w("id"),     str(rev_ids[0])); rev_ids[0] += 1
        del2.set(_w("author"), author)
        del2.set(_w("date"),   _REV_DATE)
        del2_r = LET.SubElement(del2, _w("r"))
        if next_rpr is not None:
            del2_r.append(copy.deepcopy(next_rpr))
        del2_t = LET.SubElement(del2_r, _w("delText"))
        del2_t.text = punct_char

        ins = LET.Element(_w("ins"))
        ins.set(_w("id"),     str(rev_ids[0])); rev_ids[0] += 1
        ins.set(_w("author"), author)
        ins.set(_w("date"),   _REV_DATE)
        # punct in normal formatting
        ins_r1 = LET.SubElement(ins, _w("r"))
        if next_rpr is not None:
            ins_r1.append(copy.deepcopy(next_rpr))
        ins_t1 = LET.SubElement(ins_r1, _w("t"))
        ins_t1.text = punct_char
        # citation in superscript formatting
        ins_r2 = LET.SubElement(ins, _w("r"))
        if rpr is not None:
            ins_r2.append(copy.deepcopy(rpr))
        ins_t2 = LET.SubElement(ins_r2, _w("t"))
        ins_t2.text = t.text

        next_parent.remove(next_run)
        elems = [del2, ins]
        if after_punct:
            elems.append(_make_run_with_text(next_rpr, after_punct))
        for j, el in enumerate(elems):
            next_parent.insert(next_idx + j, el)

        return True

    return False


# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citation range Pattern A  (¹-⁵ across 3 runs  →  ¹–⁵)
# ─────────────────────────────────────────────────────────────────────────────

def _fix_citation_range_cross_run(
    para_elem,
    anchor_token: str,
    rule:         str,
    rev_ids:      list,
) -> bool:
    """
    Handle Pattern A citation ranges where anchor_token spans 3 runs:
      Run_A (normal): ends with Unicode sup digits e.g. "...importance¹"
      Run_B (sup):    contains only a hyphen/dash  e.g. "-"
      Run_C (normal): starts with Unicode sup digits e.g. "⁵. Ureteroscopy…"

    The fix targets Run_B only — replace hyphen with en-dash.
    Run_A and Run_C are not modified.
    """
    if not anchor_token:
        return False

    # Parse anchor_token e.g. "¹-⁵" → a_chars="¹", mid="-", b_chars="⁵"
    a_chars = ""
    for ch in anchor_token:
        if ch in _UNICODE_SUP_DIGITS:
            a_chars += ch
        else:
            break
    if not a_chars or len(a_chars) >= len(anchor_token):
        return False

    mid_char = anchor_token[len(a_chars)]
    if mid_char not in _SUP_HYPHEN_CHARS:
        return False
    if mid_char == "\u2013":
        return False  # already en-dash

    b_chars = anchor_token[len(a_chars) + 1:]
    if not b_chars:
        return False

    runs = _collect_active_runs(para_elem)

    for i in range(1, len(runs) - 1):
        run_mid = runs[i]
        t_mid   = run_mid.find(_w("t"))
        if t_mid is None or not t_mid.text:
            continue

        mid_stripped = t_mid.text.strip()
        if mid_stripped not in _SUP_HYPHEN_CHARS or mid_stripped == "\u2013":
            continue

        # Prev run must end with a_chars
        t_prev = runs[i - 1].find(_w("t"))
        if t_prev is None or not t_prev.text or not t_prev.text.endswith(a_chars):
            continue

        # Next run must start with b_chars
        t_next = runs[i + 1].find(_w("t"))
        if t_next is None or not t_next.text or not t_next.text.startswith(b_chars):
            continue

        # Fix: replace the hyphen in Run_B with en-dash
        offset = t_mid.text.find(mid_stripped)
        return _inject_single_run_change(
            para_elem, run_mid, t_mid.text,
            offset, len(mid_stripped),
            mid_stripped, "\u2013",
            rule, rev_ids,
        )

    return False
# ─────────────────────────────────────────────────────────────────────────────
# Superscript run detector (shared by all cross-run citation handlers)
# ─────────────────────────────────────────────────────────────────────────────

_UNICODE_SUP_DIGITS = set("⁰¹²³⁴⁵⁶⁷⁸⁹")
_SUP_HYPHEN_CHARS   = {"-", "–", "‐", "‑", "−"}


def _is_superscript_run(run) -> bool:
    """
    Return True when the run has superscript formatting OR contains only
    Unicode superscript digits (Pattern A citations use normal runs with
    Unicode chars rather than the vertAlign property).
    """
    rpr = run.find(_w("rPr"))
    if rpr is not None:
        vert = rpr.find(_w("vertAlign"))
        if vert is not None and vert.get(_w("val")) == "superscript":
            return True
    t = run.find(_w("t"))
    if t is not None and t.text and t.text.strip():
        if all(c in _UNICODE_SUP_DIGITS for c in t.text.strip()):
            return True
    return False


# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citation spacing  (word ³  →  word³)
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citations before punctuation  (word³.  →  word.³)
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# Cross-run fix: Citation range Pattern A  (¹-⁵ across 3 runs  →  ¹–⁵)
# ─────────────────────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────────────────────
# Revision ID scanner
# ─────────────────────────────────────────────────────────────────────────────

def _get_max_revision_id(doc_xml_path: str) -> int:
    """
    Return max(existing w:id values) + 1 as the starting revision ID counter.
    Falls back to 200 when lxml is unavailable or parsing fails.
    """
    if not _LXML or not os.path.exists(doc_xml_path):
        return 200
    try:
        tree   = LET.parse(doc_xml_path)
        wid    = _w("id")
        max_id = 0
        for tag in ("del", "ins", "rPrChange", "pPrChange", "sectPrChange",
                    "tblPrChange", "trPrChange", "tcPrChange"):
            for el in tree.findall(f".//{_w(tag)}"):
                try:
                    max_id = max(max_id, int(el.get(wid, 0)))
                except (ValueError, TypeError):
                    pass
        return max_id + 1
    except Exception:
        return 200


# ─────────────────────────────────────────────────────────────────────────────
# Main entry point
# ─────────────────────────────────────────────────────────────────────────────

def run_editor_engine(
    docx_path: str,
    results:   List[QCResult],
) -> Tuple[List[EditorFix], List[QCResult]]:
    """
    Consume QCResult FAILs from detection engines; inject tracked changes.

    For each fixable FAIL:
      1. Check name is in _FIXABLE whitelist (or starts with "Citation range format").
      2. Parse (original, proposed) from QCResult.message + .anchor_token only.
      3. Locate token in raw paragraph XML — independent of highlight state.
      4. Inject <w:del> / <w:ins> tracked change.
      5. Record in `fixes` — result is SUPPRESSED from balloon comments.

    All other results go to `unhandled` for balloon comment injection.

    CALL ORDER: must be called BEFORE apply_comments() in run_master_engine
    so each FAIL lands in exactly one output channel.

    Args:
        docx_path : Path to saved DOCX (after doc.save(), before apply_comments).
        results   : All QCResult objects from all detection engines.

    Returns:
        (fixes, unhandled)
        fixes     : List[EditorFix]  — tracked changes successfully injected.
        unhandled : List[QCResult]   — to be passed to apply_comments().
    """
    if not _LXML:
        print(
            "[editor] lxml not available — tracked changes skipped.\n"
            "         Install with: pip install lxml"
        )
        return [], list(results)

    fixes:     List[EditorFix] = []
    unhandled: List[QCResult]  = []

    tmp = tempfile.mkdtemp(prefix="jove_editor_")
    try:
        # ── Unpack DOCX ───────────────────────────────────────────────────────
        with zipfile.ZipFile(docx_path, "r") as z:
            z.extractall(tmp)

        doc_xml = os.path.join(tmp, "word", "document.xml")
        if not os.path.exists(doc_xml):
            return [], list(results)

        parser = LET.XMLParser(remove_blank_text=False)
        tree   = LET.parse(doc_xml, parser)
        body   = tree.find(f".//{_w('body')}")
        if body is None:
            return [], list(results)

        # Body paragraph list: direct <w:p> children of <w:body>.
        # Matches doc.paragraphs order used by iter_all_paragraphs() in the
        # detection engines. anchor_para_index is always an index into this list.
        # Text-box / SDT paragraphs share the anchor body paragraph index;
        # if a token lives inside a text box the search will fail and the
        # result falls back to a balloon comment — the safe behaviour.
        paragraphs = body.findall(_w("p"))

        # Shared revision-ID counter (single-element list for in-place mutation)
        rev_ids = [_get_max_revision_id(doc_xml)]

        # ── Process results ───────────────────────────────────────────────────
        for r in results:
            status = (r.status or "").upper()

            # Non-FAIL results carry no issue — skip entirely, do NOT comment
            if status != "FAIL":
                continue

            check = r.check or ""

            # ── Fixable-whitelist gate ─────────────────────────────────────────
            is_fixable = (
                check in _FIXABLE
                or check.startswith("Citation range format")
            )
            if not is_fixable:
                unhandled.append(r)
                continue

            # ── Paragraph anchor validation ────────────────────────────────────
            para_idx = r.anchor_para_index
            if para_idx is None or not (0 <= para_idx < len(paragraphs)):
                unhandled.append(r)
                continue

            para_elem = paragraphs[para_idx]

            # ── Parse fix exclusively from engine output ───────────────────────
            original, proposed = _parse_fix(r)

            if original is None:
                # _parse_fix returned None.
                # Citation spacing always returns None — route directly to cross-run handler.
                # Other rules with no match fall to balloon comment.
                cross_ok = False
                if check == "Citation spacing":
                    cross_ok = _fix_citation_spacing_cross_run(
                        para_elem, r.anchor_token or "", check, rev_ids
                    )
                if cross_ok:
                    fixes.append(EditorFix(
                        para_index   = para_idx,
                        rule         = check,
                        original     = r.anchor_token or "",
                        proposed     = "",
                        anchor_token = r.anchor_token or "",
                    ))
                else:
                    unhandled.append(r)
                continue

            if original == proposed:
                # No-op guard — should not occur if engines are correct
                unhandled.append(r)
                continue

            # ── Standard single-token tracked change ───────────────────────────
            ok = _inject_tracked_change(
                para_elem, original, proposed, check, rev_ids
            )

            if ok:
                fixes.append(EditorFix(
                    para_index   = para_idx,
                    rule         = check,
                    original     = original,
                    proposed     = proposed,
                    anchor_token = r.anchor_token or original,
                ))
            else:
                # ── Cross-run fallbacks for structural citation fixes ──────────
                cross_ok = False

                if check == "Citation spacing":
                    cross_ok = _fix_citation_spacing_cross_run(
                        para_elem, r.anchor_token or "", check, rev_ids
                    )
                elif check == "Citation format (Comma separation)":
                    cross_ok = _fix_citation_comma_cross_run(
                        para_elem, r.anchor_token or "", check, rev_ids
                    )
                elif check == "Citations before punctuation":
                    cross_ok = _fix_citation_before_punct(
                        para_elem, r.anchor_token or "", check, rev_ids
                    )
                elif check.startswith("Citation range format"):
                    cross_ok = _fix_citation_range_cross_run(
                        para_elem, r.anchor_token or "", check, rev_ids
                    )

                if cross_ok:
                    fixes.append(EditorFix(
                        para_index   = para_idx,
                        rule         = check,
                        original     = original,
                        proposed     = proposed,
                        anchor_token = r.anchor_token or original,
                    ))
                else:
                    # Genuinely unresolvable → balloon comment
                    unhandled.append(r)

        # ── Write DOCX only if at least one change was injected ───────────────
        if fixes:
            tree.write(
                doc_xml,
                xml_declaration = True,
                encoding        = "UTF-8",
                standalone      = True,
            )
            tmp_out = docx_path + ".editor.tmp"
            with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
                for root_dir, _, files in os.walk(tmp):
                    for fname in files:
                        full    = os.path.join(root_dir, fname)
                        arcname = os.path.relpath(full, tmp)
                        zout.write(full, arcname)
            os.replace(tmp_out, docx_path)

    except Exception as e:
        print(f"[editor] CRITICAL FAILURE: {e}")
        import traceback
        traceback.print_exc()
        return [], list(results)

    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print(
        f"\n[editor] {len(fixes)} tracked change(s) injected | "
        f"{len(unhandled)} result(s) → balloon comments."
    )
    return fixes, unhandled