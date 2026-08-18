import re
from typing import List, Optional
from docx import Document
from core_utils import QCResult, normalize_heading, is_probable_heading, highlight_entire_paragraph, highlight_token, is_references_kill_switch, normalize_ws, iter_all_paragraphs, get_paragraph_text


# =========================================================
# CONSTANTS
# =========================================================

NUMBER = r"\d+(?:\.\d+)?"


# =========================================================
# UNICODE NORMALIZATION
# =========================================================

def _normalize_ws(s: str) -> str:
    # Delegates to the centralised version in core_utils (M1 fix).
    return normalize_ws(s)


def _fail(doc: Document, check: str, message: str, para_index: int, anchor_text: str, anchor_token: str = None) -> QCResult:
    # Use targeted run highlighting when we have the exact token, full paragraph otherwise
    if anchor_token:
        highlight_token(doc, para_index, anchor_token)
    else:
        highlight_entire_paragraph(doc, para_index)
    return QCResult(check, "FAIL", message, para_index, anchor_text, anchor_token=anchor_token)


# =========================================================
# IGNORE ZONES
# =========================================================

# FIXED: Added Review and Case Presentation targets to prevent blind spots
_MAJOR_SECTION_TARGETS = {
    "SUMMARY", "ABSTRACT", "INTRODUCTION", "PROTOCOL",
    "METHODS", "RESULTS", "DISCUSSION",
    "MATERIALS", "MATERIALS AND METHODS",
    "REVIEW AND PERSPECTIVES", "REVIEW", "CASE PRESENTATION"
}


def _find_content_start(paragraphs) -> int:
    for i, p in enumerate(paragraphs):
        t = (p.text or "").strip()
        if not t:
            continue
        if normalize_heading(t).rstrip(":") in _MAJOR_SECTION_TARGETS:
            return i
    return 0


def _is_heading_paragraph(p) -> bool:
    try:
        style_name = (p.style.name or "").lower()
        if "heading" in style_name:
            return True
    except Exception:
        pass

    t = (p.text or "").strip()
    if t and len(t) <= 60 and t.upper() == t and re.search(r"[A-Z]", t):
        return True

    return False


def _is_paragraph_in_table(paragraph) -> bool:
    try:
        parent = paragraph._p
        while parent is not None:
            if getattr(parent, "tag", "").endswith("}tbl"):
                return True
            parent = parent.getparent()
    except Exception:
        return False
    return False


# =========================================================
# RULE S3.1 — Double Spaces
# =========================================================

_DOUBLE_SPACE_RE = re.compile(r"(?<!^)\s{2,}")

def _looks_like_alignment(text: str) -> bool:
    if "\t" in text:
        return True
    runs = len(re.findall(r" {2,}", text))
    return runs >= 3 and len(text) > 30


def _rule_double_space(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    if _looks_like_alignment(text):
        return results

    clean_text = text.strip(" ")

    if _DOUBLE_SPACE_RE.search(clean_text):
        results.append(_fail(
            doc,
            "S3.1 Double spaces detected",
            "Detected consecutive spaces (2+). Replace with a single space where not intentionally aligned.",
            idx,
            raw
            # No anchor_token — double spaces are invisible whitespace, whole-paragraph highlight is correct
        ))
    return results


# =========================================================
# RULE S3.2 — Space Before Punctuation
# =========================================================

_SPACE_BEFORE_PUNCT_RE = re.compile(r"\s+([,\.;:\?\!])")
_SPACE_BEFORE_CLOSER_RE = re.compile(r"\s+([\)\]\}])")

_W_NS_FULL = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _extract_full_paragraph_text(doc: Document, para_idx: int) -> Optional[str]:
    """
    Extract the COMPLETE visible text of a paragraph by walking the XML tree
    in document order.  Captures text from ALL sources:

    Has <w:t>:  superscript, SDT (Mendeley/Zotero), field codes (EndNote),
                hyperlinks, tracked changes (<w:ins>), cross-references.

    No <w:t>:   footnoteReference, endnoteReference, sym (special symbols).
                These elements take up visible space but store no text —
                we inject a placeholder character so the gap is filled.

    This is the TRUE text as it appears on screen.
    paragraph.text only includes direct <w:r> children and misses all of the above.

    Returns None if extraction fails (caller should fall back to paragraph.text).
    """
    try:
        para = doc.paragraphs[para_idx]
        p_elem = para._element
        ns = f"{{{_W_NS_FULL}}}"

        parts = []
        # Walk ALL elements in document order
        for elem in p_elem.iter():
            tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag

            # Standard text nodes
            if tag == "t" and elem.text:
                parts.append(elem.text)

            # Footnote reference — auto-generated number, no <w:t>
            # Inject placeholder so gap between "word" and "." is filled
            elif tag == "footnoteReference":
                parts.append("\u00B9")  # superscript 1 as placeholder

            # Endnote reference — same as footnote
            elif tag == "endnoteReference":
                parts.append("\u00B9")

            # Symbol character — stored as font+char attribute, no <w:t>
            elif tag == "sym":
                parts.append("\u2022")  # bullet as placeholder

            # Tab character
            elif tag == "tab":
                parts.append("\t")

            # Line break
            elif tag == "br":
                parts.append(" ")

            # Drawing/image — takes visual space
            elif tag == "drawing":
                parts.append(" ")  # space placeholder for images

        return "".join(parts) if parts else None
    except Exception:
        return None


def _rule_space_before_punct(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []

    # Extract FULL paragraph text (includes SDT/field/citation content).
    # This is the actual text as it appears in the document.
    # If a citation sits between "word" and ".", the full text reads "word4."
    # (no space), while paragraph.text reads "word ." (phantom space).
    full_text = _extract_full_paragraph_text(doc, idx)
    if full_text is None:
        full_text = raw  # fallback to paragraph.text if extraction fails

    text = _normalize_ws(full_text)

    # Check space before closing brackets first (no exemptions needed)
    m_closer = _SPACE_BEFORE_CLOSER_RE.search(text)

    # Check space before punctuation with exemptions
    m_punct = None
    for candidate in _SPACE_BEFORE_PUNCT_RE.finditer(text):
        punct = candidate.group(1)
        start = candidate.start()
        end   = candidate.end()

        # Exemption: decimal number
        # e.g. "±0 .5°C" → the ".5" is a decimal, not sentence punctuation
        if punct == "." and end < len(text) and text[end].isdigit():
            continue

        # Exemption: stripped superscript citation (digit/range before space)
        # Even in full text, superscript "4" extracts as "4" so "word 4 ." can appear.
        # If char before space is a digit or dash (citation range), skip.
        if start > 0 and (text[start - 1].isdigit() or text[start - 1] in '-–'):
            continue

        m_punct = candidate
        break  # flag on first genuine match

    m = m_closer or m_punct
    if m:
        results.append(_fail(
            doc,
            "S3.2 Space before punctuation",
            "Found a space before punctuation/closing bracket. Remove the space.",
            idx,
            raw,
            anchor_token=m.group(0)
        ))
    return results


# =========================================================
# RULE S3.3 — Missing Space After Punctuation
# =========================================================

_MISSING_SPACE_AFTER_PUNCT_RE = re.compile(r"([,;:])([A-Za-z])|(?<!\d)([,;:])(\d)")

# FIXED: Crash-proof regex for missing space after period
_PERIOD_CATCHER_RE = re.compile(r"([a-zA-Z]+|\b[A-Z]|\d)\.([A-Z])")

# Scientific ratio / cycle notation exemption — colon used as separator, not punctuation
# Matches patterns like: h:10, min:30, light:dark, on:off, 14h:10h
_RATIO_NOTATION_RE = re.compile(
    r"\b(?:h|min|s|d|w|hz|khz|mhz)\s*:\s*\d"   # time unit : number  (h:10, min:30)
    r"|\b\w+:\w+\b",                              # word:word  (light:dark, on:off)
    re.IGNORECASE
)

def _rule_missing_space_after_punct(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    m = _MISSING_SPACE_AFTER_PUNCT_RE.search(text)
    if m:
        # Check ratio notation using a window around the match — the match itself
        # is only 2 chars (e.g. ':1') but ratio context is in surrounding text
        window_start = max(0, m.start() - 5)
        window_end   = min(len(text), m.end() + 5)
        window = text[window_start:window_end]
        if not _RATIO_NOTATION_RE.search(window):
            results.append(_fail(
                doc,
                "S3.3 Missing space after punctuation",
                "Missing space after punctuation (e.g., 'word,word' -> 'word, word').",
                idx,
                raw,
                anchor_token=m.group(0)
            ))

    # Safely evaluate periods without brittle lookbehinds
    for m in _PERIOD_CATCHER_RE.finditer(text):
        prefix = m.group(1)

        # Exempt standard abbreviations (including 'al' from 'et al.')
        if prefix in {"Fig", "Figs", "Dr", "Mr", "Ms", "al", "vs", "Inc", "Corp"}:
            continue

        # Exempt middle initials (e.g., A.B.)
        if len(prefix) == 1 and prefix.isupper():
            continue

        results.append(_fail(
            doc,
            "S3.3 Missing space after period",
            "Missing space after period at sentence boundary.",
            idx,
            raw,
            anchor_token=m.group(0)
        ))

    return results


# =========================================================
# RULE S3.4 — Centrifugation rpm format
# =========================================================

_RPM_ANY = re.compile(r"\b(r\.?p\.?m\.?|RPM|rpm)\b")
_RPM_NO_SPACE = re.compile(rf"({NUMBER})(rpm|RPM)\b")
_RPM_DOTTED = re.compile(r"\br\.p\.m\.?\b", re.IGNORECASE)
_RPM_UPPER = re.compile(r"\bRPM\b")

def _rule_centrifugation_rpm(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    if not _RPM_ANY.search(text):
        return results

    m = _RPM_NO_SPACE.search(text)
    if m:
        results.append(_fail(
            doc,
            "S3.4 Centrifugation rpm format",
            "Missing space before rpm. Use '<number> rpm'.",
            idx,
            raw,
            anchor_token=m.group(0)
        ))

    m = _RPM_UPPER.search(text)
    if m:
        results.append(_fail(
            doc,
            "S3.4 Centrifugation rpm format",
            "Use lowercase 'rpm' with space after number.",
            idx,
            raw,
            anchor_token=m.group(0)
        ))

    m = _RPM_DOTTED.search(text)
    if m:
        results.append(_fail(
            doc,
            "S3.4 Centrifugation rpm format",
            "Use 'rpm' without periods.",
            idx,
            raw,
            anchor_token=m.group(0)
        ))

    return results


# =========================================================
# RULE S3.5 — Figure/Table Callouts (List & Range Safe)
# =========================================================

# FIXED: Now safely captures complex lists like "1, 2, and 3" or "1A-C"
_FIG_LAX = re.compile(
    r"\b(fig(?:ure)?s?)\s*\.?\s*(\d+[A-Za-z]?(?:\s*(?:,|and|&|–|-)\s*\d+[A-Za-z]?)*)\b",
    re.IGNORECASE
)

_TAB_LAX = re.compile(
    r"\b(table)s?\s*\.?\s*(\d+[A-Za-z]?(?:\s*(?:,|and|&|–|-)\s*\d+[A-Za-z]?)*)\b",
    re.IGNORECASE
)

def _rule_figure_table_callouts(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    for m in _FIG_LAX.finditer(text):
        match_str = m.group(0).strip()
        word = m.group(1).lower()
        numbers = m.group(2)
        
        # Determine if it's plural based on the presence of lists/ranges
        is_plural = any(char in numbers for char in [",", "&", "-", "–"]) or "and" in numbers
        correct_word = "Figures" if is_plural else "Figure"
        preferred = f"{correct_word} {numbers}"

        if match_str == preferred:
            continue

        results.append(_fail(
            doc,
            "S3.5 Figure callout formatting",
            f"Non-standard figure callout '{match_str}'. Use '{preferred}'.",
            idx,
            raw,
            anchor_token=match_str
        ))

    for m in _TAB_LAX.finditer(text):
        match_str = m.group(0).strip()
        word = m.group(1).lower()
        numbers = m.group(2)
        
        is_plural = any(char in numbers for char in [",", "&", "-", "–"]) or "and" in numbers
        correct_word = "Tables" if is_plural else "Table"
        preferred = f"{correct_word} {numbers}"

        if match_str == preferred:
            continue

        results.append(_fail(
            doc,
            "S3.5 Table callout formatting",
            f"Non-standard table callout '{match_str}'. Use '{preferred}'.",
            idx,
            raw,
            anchor_token=match_str
        ))

    return results


# =========================================================
# RULE S3.6 — Commercial Terms
# =========================================================

_BRAND_CANONICAL = {
    "milli-q": "Milli-Q",
    "milli q": "Milli-Q",
    "mitotracker": "MitoTracker",
    "prolytix": "Prolytix",
    "invitrogen": "Invitrogen",
    "beckman coulter": "Beckman Coulter",
}

def _rule_commercial_terms(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    for k, canonical in _BRAND_CANONICAL.items():
        # FIXED: Standard \b boundary allows safe matching inside hyphenated strings (e.g., Invitrogen-123)
        pat = re.compile(rf"\b{re.escape(k)}\b", re.IGNORECASE)
        for m in pat.finditer(text):
            if m.group(0) != canonical:
                results.append(_fail(
                    doc,
                    "S3.6 Commercial/proprietary term capitalization",
                    f"Use '{canonical}' (found '{m.group(0)}').",
                    idx,
                    raw,
                    anchor_token=m.group(0)
                ))

    return results


# =========================================================
# RULE S3.7 — Repeated Word
# =========================================================

_REPEAT_WORD_RE = re.compile(r"\b([A-Za-z]{2,})\s+\1\b", re.IGNORECASE)

def _rule_repeated_word(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    m = _REPEAT_WORD_RE.search(text)
    if m:
        results.append(_fail(
            doc,
            "S3.7 Repeated word",
            "Repeated word detected (e.g., 'the the').",
            idx,
            raw,
            anchor_token=m.group(0)
        ))
    return results


# =========================================================
# RULE S3.8 — Protocol Lettered Pointers
# =========================================================

_LETTER_POINTER = re.compile(r"^\s*\(?[A-Za-z]{1,2}\)?[.)]\s+", re.IGNORECASE)
_ROMAN_POINTER = re.compile(r"^\s*\(?(?:i|ii|iii|iv|v|vi|vii|viii|ix|x)\)?[.)]\s+", re.IGNORECASE)

def _rule_protocol_pointers(doc: Document, idx: int, raw: str) -> List[QCResult]:
    results = []
    text = _normalize_ws(raw)

    m = _LETTER_POINTER.search(text) or _ROMAN_POINTER.search(text)
    if m:
        results.append(_fail(
            doc,
            "S3.8 Protocol lettered pointers",
            "Lettered or Roman numeral pointers are not allowed in protocol steps. Please use standard numbering.",
            idx,
            raw,
            anchor_token=m.group(0).strip()
        ))
    return results


# =========================================================
# MAIN ENGINE
# =========================================================

def run_text_hygiene_engine(doc: Document, doc_path=None, article_type=None) -> List[QCResult]:
    results: List[QCResult] = []
    paragraphs = list(doc.paragraphs)

    content_start_idx = _find_content_start(paragraphs)

    proto_start = None
    proto_end = None

    for i, p in enumerate(paragraphs):
        if normalize_heading((p.text or "").strip()).rstrip(":") == "PROTOCOL":
            proto_start = i + 1
            continue
        if proto_start is not None and proto_end is None:
            if normalize_heading((p.text or "").strip()).rstrip(":") in _MAJOR_SECTION_TARGETS:
                proto_end = i

    if proto_start is not None and proto_end is None:
        proto_end = len(paragraphs)

    # NOTE: pre-scan uses list(doc.paragraphs) with stable indices for
    # content_start_idx, proto_start/end detection — intentionally NOT using
    # iter_all_paragraphs here so those index comparisons stay correct.
    # iter_all_paragraphs is used only in the main processing loop below.

    in_refs = False  # The robust Kill-Switch flag

    # S3.1 double-space hits collected separately so we can cap at first + last only
    double_space_hits: List[QCResult] = []

    for i, p in iter_all_paragraphs(doc):
        raw = get_paragraph_text(p)
        txt = raw.strip()

        if not txt:
            continue

        if _is_paragraph_in_table(p):
            continue

        # Engage the Kill-Switch to perfectly blind the engine to the bibliography
        if is_references_kill_switch(raw):
            in_refs = True

        if in_refs:
            continue

        if i < content_start_idx:
            continue

        if _is_heading_paragraph(p):
            continue

        raw_norm = _normalize_ws(raw)

        # S3.1 — collect into separate list; capped below after full scan
        double_space_hits.extend(_rule_double_space(doc, i, raw_norm))

        results.extend(_rule_space_before_punct(doc, i, raw_norm))
        results.extend(_rule_missing_space_after_punct(doc, i, raw_norm))
        # S3.4 centrifugation rpm: REMOVED from this loop — U2.17 in unit_engine
        # handles centrifugation more thoroughly and avoids duplicate comments.
        results.extend(_rule_figure_table_callouts(doc, i, raw_norm))
        results.extend(_rule_commercial_terms(doc, i, raw_norm))
        results.extend(_rule_repeated_word(doc, i, raw_norm))

        # S3.8 protocol lettered pointers: REMOVED from this loop — P7.1 in
        # protocol_engine handles this with consolidation (one flag with count)
        # instead of one comment per pointer. Avoids duplicate comments.

    # S3.1 cap: emit only first and last instance to avoid flooding the document
    # This prevents a document with 20 double-space issues from generating 20 balloons.
    if len(double_space_hits) == 1:
        results.extend(double_space_hits)
    elif len(double_space_hits) >= 2:
        first = double_space_hits[0]
        last  = double_space_hits[-1]
        results.append(QCResult(
            first.check, first.status,
            f"{first.message} (First instance — check full document for more.)",
            first.anchor_para_index, first.anchor_preview, first.anchor_token
        ))
        results.append(QCResult(
            last.check, last.status,
            f"{last.message} (Last instance found in document.)",
            last.anchor_para_index, last.anchor_preview, last.anchor_token
        ))

    return results