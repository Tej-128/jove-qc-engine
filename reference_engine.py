# reference_engine.py
# ==========================================================
# SCRIPT 5 — REFERENCE ENGINE (JoVE QC Rulebook v1.0)
# Owns ONLY: REFERENCES section validation (strict Vancouver / ICMJE-NLM pattern)
#
# MUST handle references that appear in:
#   - Body paragraphs
#   - Tables
#   - Text boxes / shapes (w:txbxContent)
#   - SDT-wrapped bibliographies (Mendeley/Zotero) (w:sdt / w:sdtContent)
#
# IMPORTANT LIMITATION (Word comments):
# References inside textboxes/SDTs may not map cleanly to a body paragraph index.
# This engine anchors such findings to the REFERENCES heading paragraph index in the body
# (or paragraph 0 if no heading anchor exists) so comments still get written.
#
# Returns: List[QCResult]
# Does NOT modify the document directly.
# ==========================================================

from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

from docx import Document

from core_utils import (
    QCResult,
    normalize_heading,
    is_probable_heading,
    W_NS,
)

# -----------------------------
# CONFIG
# -----------------------------
MIN_REFERENCES = 10

# If >= this fraction of entries have explicit leading numbers in TEXT, enforce strict numbering rules.
# Otherwise, do NOT fail numbering (because Word list numbering is often stored in XML, not in text).
EXPLICIT_NUMBER_ENFORCE_RATIO = 0.70

# _W_NS_URI used for direct string-format xpath calls in SDT extraction
_W_NS_URI = W_NS
_W_NS = {"w": W_NS}

# -----------------------------
# REGEX
# -----------------------------

# Explicit numbering present in TEXT (not Word list numbering)
# Accept:
#   1.  /  1)  / [1]  / (1)  / 1
_REF_LEAD_RE = re.compile(r"^\s*(?:\[|\()?\s*(\d{1,4})\s*(?:\]|\)|\.)?\s+(?P<rest>.+?)\s*$")

# Strict Vancouver fingerprint for JOURNAL articles:
#   Year;Volume(Issue):Pages
# Issue optional. Page range required.
_VANCOUVER_YVP_RE = re.compile(
    r"\b(?P<year>(?:19|20)\d{2})\s*;\s*"
    r"(?P<vol>\d{1,6})"
    r"(?:\s*\(\s*(?P<issue>[^)]+?)\s*\))?\s*"
    r":\s*(?P<pages>\d{1,6}\s*[–-]\s*\d{1,6})\b"
)

# Nature-like:
#   Volume (Issue), pages (Year)
_NATURE_LIKE_RE = re.compile(
    r"\b(?P<vol>\d{1,6})\s*\(\s*(?P<issue>[^)]+?)\s*\)\s*,\s*"
    r"(?P<pages>\d{1,6}\s*[–-]\s*\d{1,6})\s*\(\s*(?P<year>(?:19|20)\d{2})\s*\)"
)

# Generic year
_YEAR_RE = re.compile(r"\b(?:19|20)\d{2}\b")

# Page range (for fingerprinting)
_PAGE_RANGE_RE = re.compile(r"\b\d{1,6}\s*[–-]\s*\d{1,6}\b")

# DOI / doi.org
_DOI_RE = re.compile(r"\b(?:doi\s*:?\s*|https?://doi\.org/)\S+", re.IGNORECASE)

# URL (for online sources)
_URL_RE = re.compile(r"\bhttps?://\S+", re.IGNORECASE)

# A conservative author block heuristic (surname + initials somewhere early)
# Examples it tends to match:
#   "Smith JA" "van den Berg J" "O'Neil T" "García M"
_AUTHOR_TOKEN_RE = re.compile(
    r"\b[A-Z][A-Za-zÀ-ÖØ-öø-ÿ'\-]+"
    r"(?:\s+(?:van|von|de|del|der|den|da|di))?"
    r"(?:\s+[A-Z][A-Za-zÀ-ÖØ-öø-ÿ'\-]+)?"
    r"\s+[A-Z]{1,3}\b"
)

# Rough journal-ish token heuristic (some alphabetic content after title-ish segments)
_JOURNAL_TOKEN_RE = re.compile(r"\b[A-Za-z][A-Za-z\.\-&]{1,}\b")

# Vancouver-ish author punctuation (commas/periods typical)
_AUTHOR_PUNCT_RE = re.compile(r"[A-Za-z].*,.*\b[A-Z]\b|et al\.?", re.IGNORECASE)

# ----------------------------------------------------------
# QCResult construction (tolerant to QCResult variants)
# ----------------------------------------------------------

def _mk_result(
    *,
    check: str,
    status: str,
    message: str,
    anchor_para_index: Optional[int],
) -> QCResult:
    """
    Create QCResult while tolerating QCResult implementation differences.
    Master engine reads: status, check, message, anchor_para_index.
    """
    try:
        return QCResult(check=check, status=status, message=message, anchor_para_index=anchor_para_index)  # type: ignore
    except TypeError:
        r = QCResult()  # type: ignore
        try:
            setattr(r, "check", check)
            setattr(r, "status", status)
            setattr(r, "message", message)
            setattr(r, "anchor_para_index", anchor_para_index)
        except Exception:
            pass
        return r


# ==========================================================
# Text extraction utilities
# ==========================================================

def _safe_text_from_docx_paragraph(p: Any) -> str:
    try:
        return ((getattr(p, "text", "") or "")).strip()
    except Exception:
        return ""


def _extract_text_from_w_p(w_p) -> str:
    """
    Extract visible text from an XML <w:p> node by concatenating all <w:t> nodes.
    Note: Word list numbering is NOT stored as text; "1." may be absent even if visible.
    """
    try:
        parts = []
        for tnode in w_p.findall(".//w:t", _W_NS):
            if tnode.text:
                parts.append(tnode.text)
        return "".join(parts).strip()
    except Exception:
        return ""


def _iter_table_paragraphs(doc: Document) -> List[Any]:
    paras: List[Any] = []
    try:
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        paras.append(p)
    except Exception:
        pass
    return paras


def _iter_textbox_w_paragraphs(root_xml) -> List[Any]:
    if root_xml is None:
        return []
    try:
        return root_xml.findall(".//w:txbxContent//w:p", _W_NS)
    except Exception:
        return []


def _build_textbox_stream(root_xml) -> List[Dict[str, Any]]:
    """
    Textboxes are outside normal doc.paragraphs ordering.
    We return a stream with anchor=None; findings will be anchored to REFERENCES heading.
    """
    out: List[Dict[str, Any]] = []
    for w_p in _iter_textbox_w_paragraphs(root_xml):
        txt = _extract_text_from_w_p(w_p)
        if txt:
            out.append({"text": txt, "anchor": None, "source": "textbox"})
    return out


def _build_table_stream(doc: Document) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for p in _iter_table_paragraphs(doc):
        txt = _safe_text_from_docx_paragraph(p)
        if txt:
            out.append({"text": txt, "anchor": None, "source": "table"})
    return out


# ==========================================================
# SDT (Mendeley/Zotero) extraction after REFERENCES heading
# ==========================================================

def _iter_body_children(doc: Document) -> List[Any]:
    try:
        return list(doc.element.body)
    except Exception:
        return []


def _child_tag_localname(el) -> str:
    try:
        t = el.tag
        return t.split("}")[-1] if "}" in t else t
    except Exception:
        return ""


def _is_references_heading_text(txt: str) -> bool:
    if not txt:
        return False
    if normalize_heading(txt) == "REFERENCES":
        return True
    if "references" in txt.lower() and is_probable_heading(txt):
        return True
    return False


def _find_references_heading_body_idx(doc: Document) -> Optional[int]:
    for i, p in enumerate(doc.paragraphs):
        txt = _safe_text_from_docx_paragraph(p)
        if _is_references_heading_text(txt):
            return i
    return None


def _extract_sdt_paragraph_texts_after_heading(doc: Document, ref_heading_body_idx: int) -> List[str]:
    """
    Crawl SDTs *after* the REFERENCES heading in body XML.
    Bibliographies from Mendeley/Zotero are often inside <w:sdt><w:sdtContent><w:p>...</w:p>.
    """
    body_children = _iter_body_children(doc)

    # Map doc.paragraph index -> body child index position
    para_counter = 0
    refs_body_child_idx = None

    for child_idx, child in enumerate(body_children):
        tag = _child_tag_localname(child)

        if tag == "p":
            if para_counter == ref_heading_body_idx:
                refs_body_child_idx = child_idx
                break
            para_counter += 1

        elif tag == "sdt":
            # Count inner <w:p> as paragraphs in the "logical" paragraph stream
            inner_ps = child.findall(".//{%s}p" % _W_NS_URI)
            inner_count = len(inner_ps)
            if para_counter + inner_count > ref_heading_body_idx:
                # The heading is inside this SDT (rare), but we treat this SDT as containing/at heading.
                refs_body_child_idx = child_idx
                break
            para_counter += inner_count

    if refs_body_child_idx is None:
        return []

    texts: List[str] = []
    for child_idx in range(refs_body_child_idx + 1, len(body_children)):
        child = body_children[child_idx]
        tag = _child_tag_localname(child)
        if tag != "sdt":
            continue

        # Extract all visible texts from SDT inner paragraphs
        for p_el in child.findall(".//{%s}p" % _W_NS_URI):
            parts = [t_el.text for t_el in p_el.findall(".//{%s}t" % _W_NS_URI) if t_el.text]
            txt = "".join(parts).strip()
            if txt:
                texts.append(txt)

    return texts


# ==========================================================
# Section boundaries (body)
# ==========================================================

def _is_section_stop_heading(txt: str) -> bool:
    """
    Conservative: stop on probable headings (but never treat a reference-number line as a heading).
    """
    if not txt:
        return False
    if is_probable_heading(txt):
        if _REF_LEAD_RE.match(txt):
            return False
        return True
    return False


def _extract_body_section_after_heading(doc: Document, heading_idx: int) -> List[Dict[str, Any]]:
    """
    Extract body paragraphs after REFERENCES heading until next heading.
    Anchor for each record is the body paragraph index.
    """
    out: List[Dict[str, Any]] = []
    for i in range(heading_idx + 1, len(doc.paragraphs)):
        txt = _safe_text_from_docx_paragraph(doc.paragraphs[i])
        if not txt:
            continue
        if _is_section_stop_heading(txt):
            break
        out.append({"text": txt, "anchor": i, "source": "body"})
    return out


# ==========================================================
# Reference entry detection & merging (bulletproof)
# ==========================================================

def _parse_explicit_ref_number(txt: str) -> Optional[int]:
    m = _REF_LEAD_RE.match(txt or "")
    if not m:
        return None
    try:
        return int(m.group(1))
    except Exception:
        return None


def _strip_explicit_lead(txt: str) -> str:
    m = _REF_LEAD_RE.match(txt or "")
    if not m:
        return (txt or "").strip()
    return (m.group("rest") or "").strip()


def _looks_like_author_block(rest: str) -> bool:
    head = rest.split(".", 1)[0].strip()
    if not head:
        return False
    # Either a token like "Smith JA" or punctuation pattern like "Surname, I."
    return bool(_AUTHOR_TOKEN_RE.search(head) or _AUTHOR_PUNCT_RE.search(head))


def _has_journalish_tail(rest: str) -> bool:
    parts = rest.split(".")
    if len(parts) < 2:
        return False
    tail = ".".join(parts[1:]).strip()
    return bool(_JOURNAL_TOKEN_RE.search(tail))


def _is_reference_start_line(txt: str) -> bool:
    """
    Detect the START of a reference entry robustly, even when numbering is not in text.
    Start if:
      - explicit number appears in text, OR
      - contains year + page range, OR
      - contains DOI/doi.org (common in wrapped refs), OR
      - contains year + strong authorish beginning
    """
    s = (txt or "").strip()
    if not s:
        return False

    if _parse_explicit_ref_number(s) is not None:
        return True

    has_year = bool(_YEAR_RE.search(s))
    has_pages = bool(_PAGE_RANGE_RE.search(s))

    if has_year and has_pages:
        return True

    if _DOI_RE.search(s):
        return True

    # Authorish + year (fallback)
    if has_year:
        rest = _strip_explicit_lead(s)
        if _looks_like_author_block(rest):
            return True

    return False


def _is_continuation_line(txt: str) -> bool:
    """
    Continuation lines commonly include DOI/URL or trailing fragments (journal abbreviations, etc).
    """
    s = (txt or "").strip()
    if not s:
        return False
    if _DOI_RE.search(s) or _URL_RE.search(s):
        return True
    # Often wrapped lines begin with punctuation or lowercase continuation tokens
    if s[:1] in ",;:.)]":
        return True
    if s.lower().startswith(("doi", "available", "retrieved", "accessed", "from ")):
        return True
    return False


def _merge_reference_entries(
    raw_lines: List[Dict[str, Any]],
    section_anchor: Optional[int],
) -> List[Dict[str, Any]]:
    """
    Merge a stream of raw lines into reference entries.

    - New entry starts when _is_reference_start_line(line) is True.
    - Lines that are not starts may append if they look like continuation AND we already started an entry.
    - Stray lines before first entry are ignored (prevents false positives).
    """
    merged: List[Dict[str, Any]] = []

    cur_text = ""
    cur_anchor = None
    cur_source = None

    def flush():
        nonlocal cur_text, cur_anchor, cur_source
        if cur_text.strip():
            merged.append({
                "text": cur_text.strip(),
                "anchor": cur_anchor if cur_anchor is not None else section_anchor,
                "source": cur_source or "unknown",
            })
        cur_text = ""
        cur_anchor = None
        cur_source = None

    for rec in raw_lines:
        txt = (rec.get("text") or "").strip()
        if not txt:
            continue

        if _is_section_stop_heading(txt):
            break

        if _is_reference_start_line(txt):
            flush()
            cur_text = txt
            cur_anchor = rec.get("anchor", None)
            cur_source = rec.get("source", None)
            continue

        if cur_text:
            # Only append if it plausibly continues current reference
            if _is_continuation_line(txt) or not _is_reference_start_line(txt):
                cur_text += " " + txt
            continue

        # Stray line before first detected entry -> ignore

    flush()
    return merged


# ==========================================================
# Numbering rules (conditional)
# ==========================================================

def _enforce_numbering_if_explicit(entries: List[Dict[str, Any]], section_anchor: Optional[int]) -> List[QCResult]:
    """
    Enforce numbering ONLY if explicit numbers are present in the majority of entries.
    """
    results: List[QCResult] = []
    nums: List[int] = []
    for e in entries:
        n = _parse_explicit_ref_number(e["text"])
        if n is not None:
            nums.append(n)

    if not entries:
        return results

    ratio = (len(nums) / max(1, len(entries)))
    if ratio < EXPLICIT_NUMBER_ENFORCE_RATIO:
        # Do not enforce numbering; likely Word list numbering / SDT / textbox numbering not in text.
        return results

    nums_set = set(nums)

    if not nums:
        return results

    if min(nums) != 1:
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Reference numbering does not start at 1 (starts at {min(nums)}).",
            anchor_para_index=section_anchor
        ))

    dupes = sorted({n for n in nums if nums.count(n) > 1})
    if dupes:
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Duplicate reference number(s) detected: {', '.join(map(str, dupes))}.",
            anchor_para_index=section_anchor
        ))

    expected = list(range(1, max(nums) + 1))
    missing = [n for n in expected if n not in nums_set]
    if missing:
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Reference numbering has gaps. Missing numbers: {', '.join(map(str, missing[:50]))}.",
            anchor_para_index=section_anchor
        ))

    if nums != sorted(nums):
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message="Reference entries are not in ascending numeric order as they appear in the document.",
            anchor_para_index=section_anchor
        ))

    return results


# ==========================================================
# Per-entry Vancouver validation
# ==========================================================

def _validate_reference_vancouver(
    entry_text: str,
    ref_label: str,
    anchor: Optional[int],
) -> List[QCResult]:
    """
    Strict Vancouver validation (journal pattern). We give clearer messaging for Nature-like formatting.
    """
    results: List[QCResult] = []
    rest = _strip_explicit_lead(entry_text)

    if not _YEAR_RE.search(rest):
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Reference {ref_label} appears to be missing a 4-digit publication year.",
            anchor_para_index=anchor
        ))

    if not _has_journalish_tail(rest):
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Reference {ref_label} appears to be missing a journal name/abbreviation segment.",
            anchor_para_index=anchor
        ))

    if not _looks_like_author_block(rest):
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Reference {ref_label} author block does not look like Vancouver style (Surname + Initials).",
            anchor_para_index=anchor
        ))

    # Strict Vancouver fingerprint
    if _VANCOUVER_YVP_RE.search(rest):
        return results

    if _NATURE_LIKE_RE.search(rest):
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=(
                f"Reference {ref_label} uses 'Volume(Issue), Pages (Year)' formatting. "
                f"Strict Vancouver requires 'Year;Volume(Issue):Pages'."
            ),
            anchor_para_index=anchor
        ))
    else:
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=(
                f"Reference {ref_label} does not match strict Vancouver journal-article pattern "
                f"'Year;Volume(Issue):Pages'."
            ),
            anchor_para_index=anchor
        ))

    return results


# ==========================================================
# Engine entrypoint
# ==========================================================

def run_reference_engine(
    doc: Document,
    root_xml,
    doc_path: str,
    article_type: str
) -> List[QCResult]:
    """
    Script 5 entrypoint.
    Bulletproof detection across:
      - body
      - SDT bibliography after heading
      - tables
      - textboxes

    NOTE: We intentionally DO NOT implement "references present but not cited in text" yet.
    """
    results: List[QCResult] = []

    # Anchor for comments (prefer body REFERENCES heading)
    ref_heading_body_idx = _find_references_heading_body_idx(doc)
    section_anchor = ref_heading_body_idx if ref_heading_body_idx is not None else (0 if doc.paragraphs else None)

    # If we cannot find REFERENCES at all, fail
    if ref_heading_body_idx is None:
        # Try to detect REFERENCES heading inside textbox/table streams as last resort
        # (still anchor to 0 so comments get written)
        txtbx_stream = _build_textbox_stream(root_xml)
        tbl_stream = _build_table_stream(doc)

        found_elsewhere = False
        for rec in (txtbx_stream + tbl_stream):
            if _is_references_heading_text(rec["text"]):
                found_elsewhere = True
                break

        if not found_elsewhere:
            results.append(_mk_result(
                check="REFERENCE_RULE",
                status="FAIL",
                message="REFERENCES section not found.",
                anchor_para_index=section_anchor
            ))
            return results

        # We found a REFERENCES heading outside body; proceed with best-effort extraction from those sources.
        # (This is rare but possible.)
        raw_lines: List[Dict[str, Any]] = []
        # collect everything after first heading occurrence in those streams
        def collect_after_heading(stream: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
            started = False
            out: List[Dict[str, Any]] = []
            for r in stream:
                t = r["text"]
                if not started:
                    if _is_references_heading_text(t):
                        started = True
                    continue
                if _is_section_stop_heading(t):
                    break
                out.append(r)
            return out

        raw_lines.extend(collect_after_heading(txtbx_stream))
        raw_lines.extend(collect_after_heading(tbl_stream))

        entries = _merge_reference_entries(raw_lines, section_anchor)
        if not entries:
            results.append(_mk_result(
                check="REFERENCE_RULE",
                status="FAIL",
                message="REFERENCES section found but contains no reference entries.",
                anchor_para_index=section_anchor
            ))
            return results

        # min references
        if len(entries) < MIN_REFERENCES:
            results.append(_mk_result(
                check="REFERENCE_RULE",
                status="FAIL",
                message=f"Minimum references requirement not met. Found {len(entries)} references (minimum {MIN_REFERENCES}).",
                anchor_para_index=section_anchor
            ))

        # numbering (conditional)
        results.extend(_enforce_numbering_if_explicit(entries, section_anchor))

        # per-entry validation
        for idx, e in enumerate(entries, start=1):
            n = _parse_explicit_ref_number(e["text"])
            label = str(n) if n is not None else str(idx)
            anchor = e.get("anchor", None) if e.get("anchor", None) is not None else section_anchor
            results.extend(_validate_reference_vancouver(e["text"], label, anchor))

        return results

    # ------------------------------------------------------
    # Standard path: REFERENCES heading in BODY
    # ------------------------------------------------------

    # Body lines after heading
    body_lines = _extract_body_section_after_heading(doc, ref_heading_body_idx)

    # SDT bibliography lines after heading (Mendeley/Zotero)
    sdt_texts = _extract_sdt_paragraph_texts_after_heading(doc, ref_heading_body_idx)
    sdt_lines = [{"text": t, "anchor": None, "source": "sdt"} for t in sdt_texts if t]

    # Textbox & tables: we include them as fallback if body/sdt produce nothing.
    tbl_lines = _build_table_stream(doc)
    txtbx_lines = _build_textbox_stream(root_xml)

    # First: prefer body + SDT (these are the canonical places for references)
    primary_raw = body_lines + sdt_lines
    entries = _merge_reference_entries(primary_raw, section_anchor)

    # If still empty, try adding tables and textboxes (some templates put refs in a box/table)
    if not entries:
        expanded_raw = primary_raw + tbl_lines + txtbx_lines
        entries = _merge_reference_entries(expanded_raw, section_anchor)

    if not entries:
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message="REFERENCES section found but contains no reference entries.",
            anchor_para_index=section_anchor
        ))
        return results

    # Min references (count entries, independent of visible numbering)
    if len(entries) < MIN_REFERENCES:
        results.append(_mk_result(
            check="REFERENCE_RULE",
            status="FAIL",
            message=f"Minimum references requirement not met. Found {len(entries)} references (minimum {MIN_REFERENCES}).",
            anchor_para_index=section_anchor
        ))

    # Numbering rules (conditional on explicit text numbering)
    results.extend(_enforce_numbering_if_explicit(entries, section_anchor))

    # Per-entry strict Vancouver validation
    for idx, e in enumerate(entries, start=1):
        n = _parse_explicit_ref_number(e["text"])
        label = str(n) if n is not None else str(idx)
        anchor = e.get("anchor", None) if e.get("anchor", None) is not None else section_anchor
        results.extend(_validate_reference_vancouver(e["text"], label, anchor))

    return results