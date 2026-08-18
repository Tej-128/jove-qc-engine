import os
import shutil
import tempfile
import zipfile
import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
import xml.etree.ElementTree as ET
try:
    from lxml import etree as LET
    _LXML = True
except ImportError:
    _LXML = False

# ==========================================================
# NAMESPACES
# ==========================================================

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

# Hardcode every namespace Word ever emits so ET never renames them to ns0/ns1/etc.
# This is the root cause of the "unreadable content" error on write-back.
_WORD_NAMESPACES = {
    "wpc":  "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "mc":   "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "o":    "urn:schemas-microsoft-com:office:office",
    "r":    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "m":    "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v":    "urn:schemas-microsoft-com:vml",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wp":   "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "w10":  "urn:schemas-microsoft-com:office:word",
    "w":    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14":  "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15":  "http://schemas.microsoft.com/office/word/2012/wordml",
    "w16":  "http://schemas.microsoft.com/office/word/2018/wordml",
    "w16se":"http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "w16cid":"http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "w16cex":"http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "wpg":  "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi":  "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne":  "http://schemas.microsoft.com/office/word/2006/wordml",
    "wps":  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "a":    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "a14":  "http://schemas.microsoft.com/office/drawing/2010/main",
    "pic":  "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "rel":  "http://schemas.openxmlformats.org/package/2006/relationships",
}
for _pfx, _uri in _WORD_NAMESPACES.items():
    ET.register_namespace(_pfx, _uri)

# Standard namespace map for lxml/xpath operations.
# Exported so all engines share one definition — no local redeclarations needed.
NSMAP = {
    "w": W_NS,
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}


def normalize_ws(s: str) -> str:
    """
    Centralised whitespace normalizer used by all engines.
    Handles: NBSP (\\u00A0), thin space (\\u2009), narrow NBSP (\\u202F),
    zero-width space (\\u200B), word joiner (\\u2060), BOM (\\uFEFF).
    Also collapses multiple consecutive spaces into one.
    """
    if not s:
        return s
    for ch in "\u00A0\u2009\u202F\u200B\u2060\uFEFF":
        s = s.replace(ch, " ")
    return re.sub(r"\s+", " ", s)


def _register_all_namespaces(xml_path: str):
    """Scan the XML file for any additional xmlns: declarations and register them.
    Uses iterparse (no byte limit) to catch every namespace in the document."""
    try:
        for _, (prefix, uri) in ET.iterparse(xml_path, events=["start-ns"]):
            ET.register_namespace(prefix, uri)
    except Exception:
        pass

# ==========================================================
# QC RESULT MODEL
# ==========================================================

@dataclass
class QCResult:
    check: str
    status: str
    message: str
    anchor_para_index: Optional[int] = None
    anchor_preview: Optional[str] = None   # full raw paragraph text (legacy)
    anchor_token: Optional[str] = None     # exact matched substring — used for targeted highlighting

    def __post_init__(self):
        # Strip rule-code prefixes (e.g. "S1.8 ", "U2.1 ", "P7.0 ", "S3.4 ")
        # from the check name so they never appear in Word comment balloons or console output.
        # All engines benefit automatically — no per-engine changes needed.
        self.check = re.sub(r"^[A-Z]\d+\.\d+[a-z]?\s+", "", self.check)


# ==========================================================
# BASIC HELPERS & HARDENED FUZZY HEADING RECOGNITION (V3)
# ==========================================================

def safe_word_count(text: str) -> int:
    if not text:
        return 0
    return len(re.findall(r"\b[\w'-]+\b", text))


# Template noise phrases commonly found in JoVE author templates.
# NOTE: This list is intentionally conservative and only targets "instructional" debris.
_TEMPLATE_NOISE_RE = re.compile(
    r"(?i)\b("
    r"instructions?"
    r"|delete\s+as\s+appropriate"
    r"|remove\s+this\s+text"
    r"|replace\s+with"
    r"|please\s+(?:insert|add|provide|enter|update)"
    r"|template"
    r")\b"
)

_EMAIL_RE = re.compile(r"(?i)\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b")
# ORCID formats: 0000-0002-1825-0097 (or spaced)
_ORCID_RE = re.compile(r"\b\d{4}[-\s]?\d{4}[-\s]?\d{4}[-\s]?\d{3}[\dX]\b")

# Degrees / titles that often appear in author lines and should not be treated as headings.
_DEGREE_RE = re.compile(
    r"(?i)\b("
    r"ph\.?\s*d\.?|m\.?\s*d\.?|m\.?\s*s\.?|b\.?\s*s\.?|m\.?\s*sc\.?"
    r"|d\.?\s*phil\.?|mph|mba|msc|bsc|ms|bs"
    r")\b"
)

# Common author/affiliation indicators.
_AUTHOR_LINE_HINT_RE = re.compile(
    r"(?i)\b("
    r"corresponding\s+author"
    r"|author(?:s)?\b"
    r"|affiliations?\b"
    r"|department\s+of\b"
    r"|university\b"
    r"|hospital\b"
    r"|college\b"
    r"|institute\b"
    r"|tel\b|phone\b|fax\b|email\b"
    r")\b"
)

# References kill-switch: accept all of these (and more) robustly:
# "Reference", "References", "Reference:", "References:", "REFERENCE", "REFERENCES"
# Also tolerate template debris like "(Instructions)" or trailing punctuation/space.
_REFERENCE_HEADING_RE = re.compile(
    r"(?i)^\s*referen(?:ce|ces)\s*:?\s*(?:[\(\[].*?[\)\]]\s*)*\s*$"
)

_CENTROID_MAP = {
    # LOCKED DOWN: Exact matches for single-word headings to prevent sentence-bleeding
    r"^abstract$": "ABSTRACT",
    r"\baffiliations?\b|\bauthors?\s+and\s+affiliations?\b|\bauthors?\b.*\baffiliations?\b": "AFFILIATIONS",
    r"^summary$": "SUMMARY",
    r"^introduction$": "INTRODUCTION",
    r"^protocol$": "PROTOCOL",
    r"^results$": "RESULTS",
    r"^discussion$": "DISCUSSION",
    r"^acknowledgements?$|^acknowledgments?$": "ACKNOWLEDGEMENTS",
    r"^disclosures?$|^\bconflicts?\s+of\s+interest$": "DISCLOSURES",
    r"^data\s+availability$": "DATA_AVAILABILITY",
    r"^author\s+contributions?$": "AUTHOR_CONTRIBUTIONS",
    r"^review\s+and\s+perspectives?$": "REVIEW_AND_PERSPECTIVES",
    r"^conclusions?$": "CONCLUSIONS",
    r"^case\s+presentation$": "CASE_PRESENTATION",
    
    # LOOSE: Safe to leave multi-word patterns fuzzy
    r"\bdiagnosis\b.*\bplan\b": "DIAGNOSIS_ASSESSMENT_AND_PLAN",
    r"\b(figure|table)s?\b.*\blegends?\b": "FIGURE_AND_TABLE_LEGENDS",
    r"\bsupplementary\s+(figure|table)s?\b": "FIGURE_AND_TABLE_LEGENDS",
}

# Canonical section keys accepted as true headings for structural section finding.
# IMPORTANT: This is used to prevent styled "Heading" lines (e.g., addresses, reagent lines)
# from being treated as document sections.
_CANONICAL_SECTIONS = {
    "TITLE",
    "AFFILIATIONS",
    "SUMMARY",
    "ABSTRACT",
    "INTRODUCTION",
    "PROTOCOL",
    "RESULTS",
    "DISCUSSION",
    "ACKNOWLEDGEMENTS",
    "DISCLOSURES",
    "REFERENCES",
    "DATA_AVAILABILITY",
    "AUTHOR_CONTRIBUTIONS",
    "REVIEW_AND_PERSPECTIVES",
    "CONCLUSIONS",
    "CASE_PRESENTATION",
    "DIAGNOSIS_ASSESSMENT_AND_PLAN",
    "FIGURE_AND_TABLE_LEGENDS",
}


def _strip_template_noise(text: str) -> str:
    """
    Removes template/instructional debris while preserving meaningful heading content.
    Designed to be safe: it only strips bracketed segments if they contain instruction-like tokens.
    """
    if not text:
        return ""
    t = (text or "").strip()

    # Remove bracketed segments ONLY if they appear instructional.
    def _clean_brackets(m: re.Match) -> str:
        inside = m.group(0)
        return "" if _TEMPLATE_NOISE_RE.search(inside) else inside

    t = re.sub(r"[\(\[].*?[\)\]]", _clean_brackets, t)
    # Collapse whitespace and strip trailing separators
    t = re.sub(r"\s+", " ", t).strip()
    return t


def normalize_heading(text: str) -> str:
    """
    Fuzzy Centroid Mapping: Maps variations to standard JoVE keys safely.
    Hardened V3:
    - Removes template noise such as "(Instructions)" without forcing heading=True
    - Handles numbering prefixes ("1.", "IV.", "2.1", etc.)
    - Normalizes punctuation/whitespace for reliable centroid matching
    """
    if not text:
        return ""

    t = _strip_template_noise(text).strip().lower()

    # Strip section numbering (1., 1.2, IV., etc.)
    t = re.sub(r"^(?:\d+(?:\.\d+)*\.?|[ivxlc]+\.?)\s+", "", t, flags=re.IGNORECASE)

    # Normalize punctuation
    t = re.sub(r"\s+", " ", t).strip()
    t = t.strip(": .-–—\t")

    # Special-case: References kill-switch canonicalization
    if _REFERENCE_HEADING_RE.match(t):
        return "REFERENCES"

    for pattern, canonical in _CENTROID_MAP.items():
        if re.search(pattern, t, flags=re.IGNORECASE):
            # Guard against internal subheadings like "Representative Results"
            if canonical == "RESULTS" and "representative" in t:
                continue
            return canonical

    # Fallback for unknown headings
    return re.sub(r"[^A-Za-z0-9\s]", "", t).strip().upper()


def is_probable_heading(text: str, style_name: str = "") -> bool:
    """
    Hardened heading detection (V3).
    Key goals:
    - Reject author blocks, emails, degrees, and comma-heavy name lists.
    - Do NOT treat "(Instructions)" as a positive signal; it must be stripped.
    - Still accept genuine headings via style, colon, ALL CAPS, and strong Title Case.
    """
    # Word style is the strongest signal (but still not absolute).
    # FIX: Styled "Heading" is no longer an unconditional pass.
    # We only accept styled headings if they canonicalize to a known JoVE section heading.
    if style_name and "heading" in style_name.lower():
        t0 = (text or "").strip()
        if not t0:
            return False
        if _EMAIL_RE.search(t0) or _ORCID_RE.search(t0) or _DEGREE_RE.search(t0):
            return False
        cleaned = _strip_template_noise(t0)
        canon = normalize_heading(cleaned)
        if canon in _CANONICAL_SECTIONS:
            return True
        return False

    t = (text or "").strip()
    if not t:
        return False

    # Strip template noise for evaluation
    eval_t = _strip_template_noise(t)

    # Hard veto: emails / ORCID / explicit contact lines are never headings
    if _EMAIL_RE.search(eval_t):
        return False
    if _ORCID_RE.search(eval_t):
        return False

    # Hard veto: very long lines are rarely headings
    # (Keep conservative, but not too tight; some headings can be long.)
    if len(eval_t) > 140:
        return False

    # Remove leading numbering for heuristics (but keep original for length)
    clean_t = re.sub(r"^(?:\d+(?:\.\d+)*\.?)\s*", "", eval_t).strip()

    wc = safe_word_count(clean_t)
    if wc == 0:
        return False

    # Hard veto: obvious author/affiliation/contact cues combined with high punctuation density
    # (Prevents author blocks being treated as headings.)
    comma_count = clean_t.count(",")
    semi_count = clean_t.count(";")
    at_count = clean_t.count("@")
    punct_markers = comma_count + semi_count + at_count

    # Degree tokens strongly indicate author lists.
    if _DEGREE_RE.search(clean_t):
        return False

    # If the line has multiple semicolons/commas relative to word count, it's likely an author list.
    if wc > 0 and (punct_markers / wc) >= 0.20 and (comma_count + semi_count) >= 1:
        return False

    # If it contains many superscript-like footnote digits embedded in names (e.g., Hu1, Ji2)
    # treat as not a heading.
    if re.search(r"\b[A-Za-z][A-Za-z'\-]*\d{1,3}\b", clean_t) and (comma_count + semi_count) >= 1:
        return False

    # Hard veto: contact/affiliation descriptors that are NOT known headings
    # (We still allow "Authors and Affiliations" etc via centroid mapping.)
    if _AUTHOR_LINE_HINT_RE.search(clean_t):
        # If centroid resolves to an actual section, let it pass
        canon = normalize_heading(clean_t)
        if canon in _CANONICAL_SECTIONS:
            return True
        # Otherwise, contact lines like "Tel:" "Email:" should not be headings.
        if re.search(r"(?i)\b(tel|phone|fax|email)\b", clean_t):
            return False

    # If it resolves cleanly to a known canonical section, accept it.
    canon = normalize_heading(clean_t)
    if canon in _CANONICAL_SECTIONS:
        return True

    # Heuristic: very long "heading candidates" must end with ":" or be ALL CAPS
    if wc > 15:
        if clean_t.endswith(":"):
            return True
        if clean_t.isupper() and re.search(r"[A-Z]", clean_t):
            return True
        return False

    # Colon is a strong indicator for headings
    if clean_t.endswith(":"):
        return True

    # ALL CAPS (with at least one letter) is a strong heading indicator
    if clean_t.isupper() and re.search(r"[A-Z]", clean_t):
        return True

    # Reject short sentences ending with a period, unless known heading words appear
    if clean_t.endswith(".") and not re.search(r"(?i)\b(abstract|summary|introduction|reference|references|methods|results|discussion)\b", clean_t):
        return False

    # Title Case heuristic
    words = [w for w in clean_t.split() if re.search(r"[A-Za-z]", w)]
    if words:
        cap_words = [w for w in words if w[0].isupper()]
        if len(words) >= 2 and (len(cap_words) / len(words)) >= 0.75:
            return True

    return False


def is_references_kill_switch(text: str) -> bool:
    """
    Robust references kill-switch (V3).
    Must catch:
    “Reference”
    “References”
    “Reference:”
    “References:”
    “REFERENCE”
    “REFERENCES”
    and tolerate template debris like "(Instructions)".
    """
    if not text:
        return False

    # Quick path: match the dedicated heading pattern after stripping template noise.
    cleaned = _strip_template_noise(text)

    # If it looks like a reference heading even without being detected as heading, stop anyway.
    # This prevents bypass due to heading heuristics failure.
    if _REFERENCE_HEADING_RE.match(cleaned):
        return True

    # Otherwise, require it to be a probable heading + canonical "REFERENCES"
    if not is_probable_heading(cleaned):
        return False
    return normalize_heading(cleaned) == "REFERENCES"


# ==========================================================
# HIGHLIGHTING
# ==========================================================

def highlight_entire_paragraph(doc: Document, idx: int):
    if idx is None:
        return
    try:
        p = doc.paragraphs[idx]
        for r in p.runs:
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    except IndexError:
        pass


def highlight_token(doc: Document, idx: int, token: str):
    """
    Highlight only the run(s) that contain the token, using character-position
    mapping across all runs so tokens that span run boundaries are handled correctly.

    Strategy:
      1. Build the full paragraph text by concatenating all run texts, tracking
         the character start/end of each run.
      2. NORMALIZE both the full text and the token (NBSP→space, Greek mu→micro sign, etc.)
         so that engine tokens (produced from normalized text) match the raw document text.
      3. Find the token's position in the normalized full text.
      4. Highlight every run that overlaps with that position range.
      5. If the token is not found at all, fall back to whole-paragraph highlight.
    """
    if idx is None or not token:
        return
    try:
        p = doc.paragraphs[idx]
        runs = p.runs
        if not runs:
            return

        # Build character-to-run map with NORMALIZED text
        full_text = ""
        run_ranges = []  # list of (char_start, char_end, run)
        for r in runs:
            start = len(full_text)
            full_text += _normalize_for_search(r.text or "")
            end = len(full_text)
            run_ranges.append((start, end, r))

        # Normalize token the same way
        norm_token = _normalize_for_search(token)

        # Strategy 1: exact match
        pos = full_text.find(norm_token)
        # Strategy 2: case-insensitive
        if pos == -1:
            pos = full_text.lower().find(norm_token.lower())
        # Strategy 3: substring fallback
        if pos == -1 and len(norm_token) >= 4:
            for sub_len in range(len(norm_token), max(3, len(norm_token) // 2), -1):
                sub = norm_token[:sub_len]
                pos = full_text.find(sub)
                if pos == -1:
                    pos = full_text.lower().find(sub.lower())
                if pos != -1:
                    norm_token = sub
                    break

        if pos == -1:
            # Genuine fallback: token not found anywhere — highlight whole paragraph
            for r in runs:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            return

        token_end = pos + len(norm_token)

        # Highlight all runs that overlap with the token's character range
        for r_start, r_end, r in run_ranges:
            if r_start < token_end and r_end > pos:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW

    except IndexError:
        pass


def highlight_result(doc: Document, result: "QCResult"):
    """
    Unified highlight dispatcher used by all engines.
    Uses anchor_token for precise run-level highlighting when available,
    falls back to full paragraph when not.
    """
    idx = result.anchor_para_index
    if idx is None:
        return
    if result.anchor_token:
        highlight_token(doc, idx, result.anchor_token)
    else:
        highlight_entire_paragraph(doc, idx)


# ==========================================================
# DOCX XML LOADER
# ==========================================================

def get_paragraph_text(para) -> str:
    """
    Return the full visible text of a paragraph, including text stored inside
    inline SDTs (w:sdt directly inside w:p whose sdtContent has w:r runs
    without a nested w:p wrapper — python-docx para.text silently skips these).

    Drop-in replacement for para.text wherever full text is needed.
    """
    _W = f"{{{W_NS}}}"
    try:
        parts = []
        for child in para._element:
            ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if ctag == 'r':
                for t in child.findall(f'{_W}t'):
                    if t.text:
                        parts.append(t.text)
            elif ctag == 'sdt':
                # Inline SDT — extract all w:t text at any depth
                for t in child.findall(f'.//{_W}t'):
                    if t.text:
                        parts.append(t.text)
            elif ctag == 'hyperlink':
                for t in child.findall(f'.//{_W}t'):
                    if t.text:
                        parts.append(t.text)
        result = ''.join(parts)
        return result if result else (para.text or '')
    except Exception:
        return para.text or ''


def load_document_xml(docx_path: str):
    tmp = tempfile.mkdtemp()
    with zipfile.ZipFile(docx_path, "r") as z:
        z.extractall(tmp)
    xml_path = os.path.join(tmp, "word", "document.xml")
    tree = ET.parse(xml_path)
    return tree, tmp


def iter_all_paragraphs(doc):
    """
    Yields (anchor_idx, paragraph) for every processable paragraph in the
    document in DOCUMENT ORDER — body paragraph immediately followed by any
    embedded content (text boxes, inline SDTs, body-level SDTs) anchored to it.

    CRITICAL: must be interleaved, not batched.
    If all body paragraphs are yielded first and embedded content second,
    the references kill switch (set when REFERENCES heading is encountered)
    fires before embedded content is reached — silently skipping everything
    inside text boxes that appears before the References section.

    anchor_idx is always the integer body paragraph index, valid for
    highlight_token() and QCResult anchoring.
    """
    from docx.text.paragraph import Paragraph as DocxParagraph

    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    # Pre-build element -> paragraph index map for O(1) lookup
    elem_to_idx = {para._element: i for i, para in enumerate(doc.paragraphs)}

    # Walk <w:body> children in document order, yielding:
    #   - body <w:p>  → yield the paragraph + any inline txbx/sdt content
    #   - body <w:sdt> → yield its inner paragraphs (anchored to last seen para)
    last_para_idx = 0

    for child in doc.element.body:
        ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if ctag == 'p':
            idx = elem_to_idx.get(child)
            if idx is None:
                continue
            last_para_idx = idx
            para = doc.paragraphs[idx]
            yield idx, para

            # Inline text boxes inside this paragraph
            try:
                for txbx_p in child.findall(f'.//{{{_W}}}txbxContent//{{{_W}}}p'):
                    yield idx, DocxParagraph(txbx_p, para._parent)
            except Exception:
                pass

            # Inline content controls inside this paragraph
            try:
                for sdt_p in child.findall(f'.//{{{_W}}}sdtContent//{{{_W}}}p'):
                    yield idx, DocxParagraph(sdt_p, para._parent)
            except Exception:
                pass

        elif ctag == 'sdt':
            # Body-level SDT — yield inner paragraphs anchored to last body paragraph
            try:
                for sdt_p in child.findall(f'.//{{{_W}}}sdtContent//{{{_W}}}p'):
                    yield last_para_idx, DocxParagraph(sdt_p, doc.element.body)
            except Exception:
                pass


def iter_paragraphs(doc):
    """
    Universal paragraph iterator for all QC engines.

    Yields (body_para_index, paragraph_object) for:
      1. Every body paragraph (normal behaviour — same as enumerate(doc.paragraphs))
      2. Every paragraph inside a text box  (w:txbxContent > w:p)
      3. Every paragraph inside a content control (w:sdtContent > w:p)

    Text box / SDT paragraphs use the INDEX of their containing body paragraph
    so that anchor_para_index, highlight_token, and comment injection all
    continue to point to a valid position in the document.

    Drop-in replacement for: for i, para in enumerate(doc.paragraphs)
    """
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    from docx.text.paragraph import Paragraph as _Para

    for i, para in enumerate(doc.paragraphs):
        yield i, para
        try:
            p_elem = para._element
            # Text boxes
            for txbx_p in p_elem.findall(f'.//{{{_W}}}txbxContent//{{{_W}}}p'):
                yield i, _Para(txbx_p, para._parent)
            # Content controls / SDT (Mendeley, Zotero, form fields)
            for sdt_p in p_elem.findall(f'.//{{{_W}}}sdtContent//{{{_W}}}p'):
                yield i, _Para(sdt_p, para._parent)
        except Exception:
            pass


def patch_document_paragraphs(doc):
    """
    Rebuild doc.paragraphs to include paragraphs hidden inside content controls
    (w:sdt) and text boxes (w:txbxContent) that python-docx normally skips.

    Called ONCE in run_master_engine after Document() is loaded. Because all
    engines receive the same doc object, every engine automatically gains
    visibility into text-box and SDT content — structural checks, unit checks,
    citation checks, hygiene checks, and reference checks all benefit without
    any engine-level changes.

    The rebuilt list preserves body order: SDT/textbox paragraphs are inserted
    at the position of their containing body element, so paragraph indices
    remain meaningful for anchoring comments.

    Only non-empty paragraphs from SDTs/textboxes are injected to avoid
    flooding the paragraph list with blank placeholders.
    """
    from docx.text.paragraph import Paragraph as DocxParagraph

    _W = W_NS  # imported from core_utils namespace constants
    body = doc.element.body
    new_paras = []

    for child in list(body):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'p':
            new_paras.append(DocxParagraph(child, doc))

        elif tag == 'sdt':
            # Content control (Mendeley, EndNote, or author-formatted box)
            for p_elem in child.findall(f'.//{{{_W}}}p'):
                txt = ''.join(
                    t.text or ''
                    for t in p_elem.findall(f'.//{{{_W}}}t')
                )
                if txt.strip():
                    new_paras.append(DocxParagraph(p_elem, doc))

        elif tag == 'txbxContent':
            # Direct text-box content at body level (rare but possible)
            for p_elem in child.findall(f'.//{{{_W}}}p'):
                txt = ''.join(
                    t.text or ''
                    for t in p_elem.findall(f'.//{{{_W}}}t')
                )
                if txt.strip():
                    new_paras.append(DocxParagraph(p_elem, doc))

        else:
            # Other body-level elements (tbl, bookmarkStart, etc.) — also check
            # for any nested txbxContent (text boxes inside drawing shapes)
            for p_elem in child.findall(f'.//{{{_W}}}txbxContent//{{{_W}}}p'):
                txt = ''.join(
                    t.text or ''
                    for t in p_elem.findall(f'.//{{{_W}}}t')
                )
                if txt.strip():
                    new_paras.append(DocxParagraph(p_elem, doc))

    # Replace the internal paragraph list python-docx uses
    # CT_Body.paragraphs is a cached property backed by _p_lst
    try:
        body._p_lst[:] = [p._p for p in new_paras]
    except AttributeError:
        pass

    # Also replace the public paragraphs list directly
    try:
        doc._element.body._p_lst = [p._p for p in new_paras]
    except Exception:
        pass

    # Most reliable: replace the cached list that Document.paragraphs returns
    doc.__dict__['_paragraphs_patched'] = new_paras
    original_paragraphs = doc.__class__.paragraphs
    doc.__class__ = type(
        doc.__class__.__name__,
        (doc.__class__,),
        {'paragraphs': property(lambda self: self.__dict__.get('_paragraphs_patched',
                                                                original_paragraphs.fget(self)))}
    )
    return doc


# ==========================================================
# INTERNAL XML HELPERS
# ==========================================================

def _next_rid(rels_root: ET.Element) -> str:
    max_id = 0
    for rel in rels_root.findall(f"{{{REL_NS}}}Relationship"):
        rid = rel.get("Id", "")
        m = re.match(r"rId(\d+)", rid)
        if m:
            max_id = max(max_id, int(m.group(1)))
    return f"rId{max_id + 1}"


def _normalize_for_search(s: str) -> str:
    """
    Normalize text for token searching.  Applies the SAME transformations
    that all engines apply before regex matching so that anchor_tokens
    (produced from normalized engine text) will match against XML-extracted
    text (which retains original Unicode characters).

    Covers normalizations from:
      - unit_engine.normalize_unicode()
      - text_hygiene_engine._normalize_ws()
      - citation_engine._normalize_ws()
    """
    if not s:
        return s
    return (
        s
        .replace("\u00A0", " ")    # NBSP → space
        .replace("\u2009", " ")    # thin space → space
        .replace("\u202F", " ")    # narrow NBSP → space
        .replace("\u200B", "")     # zero-width space → remove
        .replace("\u2060", "")     # word joiner → remove
        .replace("\uFEFF", "")     # BOM → remove
        .replace("μ", "µ")        # Greek mu → micro sign (U+03BC → U+00B5)
        .replace("‒", "-")        # figure dash → hyphen-minus
        .replace("―", "-")        # horizontal bar → hyphen-minus
        .replace("−", "-")        # true minus → hyphen-minus
    )


def _expand_to_word_boundaries(full_text: str, start: int, end: int, extra_words: int = 1) -> tuple:
    """
    Given a character range [start, end) inside *full_text*, expand it outward
    by *extra_words* whole words on each side.  Returns (expanded_start, expanded_end).
    """
    WS = (' ', '\t', '\n', '\xa0')

    # ── expand left by N words ──
    left = start
    words_found = 0
    while left > 0 and words_found < extra_words:
        left -= 1
        if left == 0 or full_text[left - 1] in WS:
            words_found += 1
    while left > 0 and full_text[left - 1] not in WS:
        left -= 1

    # ── expand right by N words ──
    right = end
    words_found = 0
    text_len = len(full_text)
    while right < text_len and words_found < extra_words:
        right += 1
        if right >= text_len or full_text[right] in WS:
            words_found += 1
    while right < text_len and full_text[right] not in WS:
        right += 1

    return left, right


def _build_xml_run_map(para, w_prefix: str) -> tuple:
    """
    Build a character-position → top-level-child-index map for ALL <w:r>
    elements in a paragraph, including those nested inside <w:hyperlink>,
    <w:sdt>, <w:ins>, <w:del>, <w:bookmarkStart/End> wrappers etc.

    For each run, we track the index of the DIRECT child of <w:p> that
    contains it.  For direct-child runs this is the run's own index.
    For nested runs (e.g. inside <w:hyperlink>) it's the hyperlink's index.
    This is what comment markers need — they must be inserted as siblings
    of these top-level children.

    Returns (run_map, full_text) where:
      - run_map: [{ "top_child_idx": int, "char_start": int, "char_end": int }, ...]
      - full_text: the normalized concatenation of all run texts
    """
    run_map = []
    full_text_parts = []
    char_offset = 0

    # Build a lookup: element → its index among direct children of <w:p>
    direct_children = list(para)
    elem_to_top_idx = {}
    for idx, child in enumerate(direct_children):
        elem_to_top_idx[id(child)] = idx
        # Also map all descendants of this child to the same top-level index
        for desc in child.iter():
            elem_to_top_idx[id(desc)] = idx

    # Now iterate ALL <w:r> elements in document order (recursive)
    for run_elem in para.iter(f"{w_prefix}r"):
        top_idx = elem_to_top_idx.get(id(run_elem))
        if top_idx is None:
            continue

        # Extract text from <w:t> children of this run
        run_text_raw = ""
        for t_node in run_elem:
            if t_node.tag == f"{w_prefix}t" and t_node.text:
                run_text_raw += t_node.text

        run_text = _normalize_for_search(run_text_raw)
        if not run_text:
            run_map.append({
                "top_child_idx": top_idx,
                "char_start": char_offset,
                "char_end": char_offset,
            })
            continue

        full_text_parts.append(run_text)
        run_map.append({
            "top_child_idx": top_idx,
            "char_start": char_offset,
            "char_end": char_offset + len(run_text),
        })
        char_offset += len(run_text)

    return run_map, "".join(full_text_parts)


def _find_targeted_run_range(para, w_prefix: str, anchor_token: str) -> tuple:
    """
    Given a paragraph XML element and a token string, return
    (first_top_child_idx, last_top_child_idx) of the runs that contain
    the token.  NO expansion — wraps ONLY the runs that overlap the
    exact token character range.

    Word splits runs by FORMATTING (bold, italic, superscript), not by
    words.  Adjacent runs have NO spaces between them in the concatenated
    text.  Word-level expansion would bleed into neighboring runs and
    often cover the entire paragraph.  Run-level precision is correct.

    Uses multiple search strategies:
      1. Exact match (normalized)
      2. Case-insensitive match (normalized)
      3. Whitespace-collapsed match
      4. Substring match (progressive shortening)

    Returns (None, None) if ALL strategies fail → caller falls back
    to whole-paragraph wrapping.
    """
    run_map, full_text = _build_xml_run_map(para, w_prefix)
    if not run_map or not full_text:
        return None, None

    norm_token = _normalize_for_search(anchor_token)
    if not norm_token:
        return None, None

    # ── Strategy 1: exact match ──
    pos = full_text.find(norm_token)

    # ── Strategy 2: case-insensitive ──
    if pos == -1:
        pos = full_text.lower().find(norm_token.lower())

    # ── Strategy 3: whitespace-collapsed ──
    if pos == -1:
        collapsed_text = re.sub(r'\s+', '', full_text)
        collapsed_token = re.sub(r'\s+', '', norm_token)
        if collapsed_token:
            cpos = collapsed_text.find(collapsed_token)
            if cpos == -1:
                cpos = collapsed_text.lower().find(collapsed_token.lower())
            if cpos != -1:
                # Map collapsed position back to full_text
                orig_pos = 0
                skipped = 0
                for orig_pos in range(len(full_text)):
                    if full_text[orig_pos] not in (' ', '\t', '\n'):
                        if skipped == cpos:
                            break
                        skipped += 1
                pos = orig_pos

    # ── Strategy 4: progressive substring ──
    if pos == -1 and len(norm_token) >= 4:
        for sub_len in range(len(norm_token), max(3, len(norm_token) // 2), -1):
            sub = norm_token[:sub_len]
            pos = full_text.find(sub)
            if pos == -1:
                pos = full_text.lower().find(sub.lower())
            if pos != -1:
                norm_token = sub
                break

    if pos == -1:
        return None, None

    token_end = pos + len(norm_token)

    # Find runs that overlap the EXACT token range — no expansion
    first_run_idx = None
    last_run_idx = None
    for rm in run_map:
        if rm["char_end"] <= pos:
            continue   # run entirely before token
        if rm["char_start"] >= token_end:
            break      # run entirely after token
        if first_run_idx is None:
            first_run_idx = rm["top_child_idx"]
        last_run_idx = rm["top_child_idx"]

    return first_run_idx, last_run_idx


def _insert_comment_markers(para: ET.Element, comment_id: str, anchor_token: str = None):
    """
    OpenXML-safe comment injection (stdlib ET fallback).
    When anchor_token is provided, the comment range wraps only the runs
    covering that token (± ~2 words).  Falls back to whole-paragraph
    wrapping when the token is None or not found in the paragraph text.
    """
    w_prefix = f"{{{W_NS}}}"

    # ── Attempt targeted placement ──
    first_run, last_run = (None, None)
    if anchor_token:
        first_run, last_run = _find_targeted_run_range(para, w_prefix, anchor_token)

    if first_run is not None and last_run is not None:
        # --- TARGETED: place markers around the specific run range ---
        c_start = ET.Element(f"{w_prefix}commentRangeStart", {f"{w_prefix}id": comment_id})
        para.insert(first_run, c_start)
        # After inserting c_start, every subsequent child index shifts +1
        adjusted_last = last_run + 1

        c_end = ET.Element(f"{w_prefix}commentRangeEnd", {f"{w_prefix}id": comment_id})
        para.insert(adjusted_last + 1, c_end)

        r_ref = ET.Element(f"{w_prefix}r")
        rpr = ET.SubElement(r_ref, f"{w_prefix}rPr")
        ET.SubElement(rpr, f"{w_prefix}rStyle", {f"{w_prefix}val": "CommentReference"})
        ET.SubElement(r_ref, f"{w_prefix}commentReference", {f"{w_prefix}id": comment_id})
        para.insert(adjusted_last + 2, r_ref)
    else:
        # --- FALLBACK: whole-paragraph wrapping (original behavior) ---
        children = list(para)
        insert_pos = 0
        for i, child in enumerate(children):
            if child.tag == f"{w_prefix}pPr":
                insert_pos = i + 1
                break

        c_start = ET.Element(f"{w_prefix}commentRangeStart", {f"{w_prefix}id": comment_id})
        para.insert(insert_pos, c_start)

        children_after = list(para)
        last_run_idx = None
        for i, child in enumerate(children_after):
            if child.tag == f"{w_prefix}r":
                last_run_idx = i

        if last_run_idx is None:
            empty_run = ET.Element(f"{w_prefix}r")
            para.append(empty_run)
            last_run_idx = len(list(para)) - 1

        c_end = ET.Element(f"{w_prefix}commentRangeEnd", {f"{w_prefix}id": comment_id})
        para.insert(last_run_idx + 1, c_end)

        r_ref = ET.Element(f"{w_prefix}r")
        rpr = ET.SubElement(r_ref, f"{w_prefix}rPr")
        ET.SubElement(rpr, f"{w_prefix}rStyle", {f"{w_prefix}val": "CommentReference"})
        ET.SubElement(r_ref, f"{w_prefix}commentReference", {f"{w_prefix}id": comment_id})
        para.insert(last_run_idx + 2, r_ref)


def _insert_comment_markers_lxml(para, comment_id: str, anchor_token: str = None):
    """
    lxml version — identical logic to stdlib version, no namespace mangling.
    When anchor_token is provided, the comment range wraps only the runs
    covering that token (± ~2 words).  Falls back to whole-paragraph
    wrapping when the token is None or not found in the paragraph text.
    """
    WP = f"{{{W_NS}}}"

    # ── Attempt targeted placement ──
    first_run, last_run = (None, None)
    if anchor_token:
        first_run, last_run = _find_targeted_run_range(para, WP, anchor_token)

    if first_run is not None and last_run is not None:
        # --- TARGETED: place markers around the specific run range ---
        c_start = LET.Element(f"{WP}commentRangeStart", {f"{WP}id": comment_id})
        para.insert(first_run, c_start)
        # After inserting c_start, every subsequent child index shifts +1
        adjusted_last = last_run + 1

        c_end = LET.Element(f"{WP}commentRangeEnd", {f"{WP}id": comment_id})
        para.insert(adjusted_last + 1, c_end)

        r_ref = LET.Element(f"{WP}r")
        rpr = LET.SubElement(r_ref, f"{WP}rPr")
        LET.SubElement(rpr, f"{WP}rStyle", {f"{WP}val": "CommentReference"})
        LET.SubElement(r_ref, f"{WP}commentReference", {f"{WP}id": comment_id})
        para.insert(adjusted_last + 2, r_ref)
    else:
        # --- FALLBACK: whole-paragraph wrapping (original behavior) ---
        children = list(para)
        insert_pos = 0
        for i, child in enumerate(children):
            if child.tag == f"{WP}pPr":
                insert_pos = i + 1
                break

        c_start = LET.Element(f"{WP}commentRangeStart", {f"{WP}id": comment_id})
        para.insert(insert_pos, c_start)

        children_after = list(para)
        last_run_idx = None
        for i, child in enumerate(children_after):
            if child.tag == f"{WP}r":
                last_run_idx = i

        if last_run_idx is None:
            empty_run = LET.Element(f"{WP}r")
            para.append(empty_run)
            last_run_idx = len(list(para)) - 1

        c_end = LET.Element(f"{WP}commentRangeEnd", {f"{WP}id": comment_id})
        para.insert(last_run_idx + 1, c_end)

        r_ref = LET.Element(f"{WP}r")
        rpr = LET.SubElement(r_ref, f"{WP}rPr")
        LET.SubElement(rpr, f"{WP}rStyle", {f"{WP}val": "CommentReference"})
        LET.SubElement(r_ref, f"{WP}commentReference", {f"{WP}id": comment_id})
        para.insert(last_run_idx + 2, r_ref)


def _next_rid_lxml(rels_root) -> str:
    max_id = 0
    for rel in rels_root:
        rid = rel.get("Id", "")
        m = re.match(r"rId(\d+)", rid)
        if m:
            max_id = max(max_id, int(m.group(1)))
    return f"rId{max_id + 1}"


def apply_comments(docx_path: str, comments: list, author="JoVE QC"):
    """
    Inject one balloon comment per entry in *comments*.

    Each entry can be either:
      - (para_index, text)                — whole-paragraph comment (legacy)
      - (para_index, text, anchor_token)  — targeted comment (new)

    The same paragraph index can appear multiple times — each produces
    a separate balloon, so every individual QC issue gets its own comment.

    When anchor_token is provided and found in the paragraph text, the
    comment range wraps only the runs covering that token (± ~2 words).
    """
    if not comments:
        return
    # Normalize all entries to 3-tuples for downstream code
    normalized = []
    for entry in comments:
        if len(entry) == 2:
            normalized.append((entry[0], entry[1], None))
        else:
            normalized.append((entry[0], entry[1], entry[2]))
    if _LXML:
        _apply_comments_lxml(docx_path, normalized, author)
    else:
        _apply_comments_stdlib(docx_path, normalized, author)


def _apply_comments_lxml(docx_path: str, comments: list, author: str):
    """
    lxml-based comment injection.
    Accepts a list of (para_index, text, anchor_token) tuples — one balloon per entry.
    When anchor_token is provided, the comment range targets that specific text.
    Preserves ALL namespace prefixes verbatim — prevents the Word
    'unreadable content' error caused by stdlib ET mangling them to ns0/ns1.
    """
    tmp = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            z.extractall(tmp)

        word_dir          = os.path.join(tmp, "word")
        rels_dir          = os.path.join(word_dir, "_rels")
        os.makedirs(rels_dir, exist_ok=True)
        document_xml      = os.path.join(word_dir, "document.xml")
        comments_xml      = os.path.join(word_dir, "comments.xml")
        rels_xml          = os.path.join(rels_dir, "document.xml.rels")
        content_types_xml = os.path.join(tmp, "[Content_Types].xml")

        WP = f"{{{W_NS}}}"
        parser = LET.XMLParser(remove_blank_text=False)

        doc_tree   = LET.parse(document_xml, parser)
        doc_root   = doc_tree.getroot()
        body       = doc_root.find(f"{WP}body")
        paragraphs = body.findall(f"{WP}p") if body is not None else []

        if os.path.exists(comments_xml):
            c_tree = LET.parse(comments_xml, parser)
            c_root = c_tree.getroot()
        else:
            c_root = LET.Element(f"{WP}comments", nsmap={"w": W_NS})
            c_tree = LET.ElementTree(c_root)

        existing_ids = [
            int(c.get(f"{WP}id"))
            for c in c_root.findall(f"{WP}comment")
            if c.get(f"{WP}id") and c.get(f"{WP}id").isdigit()
        ]
        next_id = max(existing_ids) + 1 if existing_ids else 0

        # ── Pre-compute all target positions BEFORE modifying any paragraph ──
        # When multiple comments target the same paragraph, each insertion shifts
        # child indices by 3 (commentRangeStart, commentRangeEnd, commentReference).
        # Pre-computing all positions from the ORIGINAL paragraph state, then
        # inserting in reverse order (rightmost first) prevents earlier insertions
        # from corrupting later target positions.

        # Step 1: Build list of (para_idx, comment_text, anchor_token, comment_id)
        comment_entries = []
        for idx, text, anchor_token in comments:
            if idx is None or idx < 0 or idx >= len(paragraphs):
                continue

            comment_id = str(next_id)
            next_id += 1

            # Create the comment element in comments.xml
            comment = LET.SubElement(
                c_root, f"{WP}comment",
                {f"{WP}id": comment_id, f"{WP}author": author, f"{WP}initials": "JQ"},
            )
            p = LET.SubElement(comment, f"{WP}p")
            r = LET.SubElement(p, f"{WP}r")
            t = LET.SubElement(r, f"{WP}t")
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = text

            comment_entries.append((idx, anchor_token, comment_id))

        # Step 2: Group by paragraph index
        from collections import defaultdict
        para_groups = defaultdict(list)
        for idx, anchor_token, comment_id in comment_entries:
            para_groups[idx].append((anchor_token, comment_id))

        # Step 3: For each paragraph, pre-compute targets then insert right-to-left
        for para_idx, group in para_groups.items():
            para_elem = paragraphs[para_idx]

            # Pre-compute ALL target positions from the ORIGINAL paragraph state
            targets = []  # list of (first_child_idx, last_child_idx, comment_id, anchor_token)
            for anchor_token, comment_id in group:
                first_run, last_run = (None, None)
                if anchor_token:
                    first_run, last_run = _find_targeted_run_range(para_elem, WP, anchor_token)
                targets.append((first_run, last_run, comment_id, anchor_token))

            # Sort by position: rightmost first (descending by first_run index).
            # Fallbacks (None) go last — they wrap the whole paragraph.
            def sort_key(t):
                if t[0] is None:
                    return -1  # fallbacks at the end
                return t[0]
            targets.sort(key=sort_key, reverse=True)

            # Insert markers right-to-left
            for first_run, last_run, comment_id, anchor_token in targets:
                _insert_comment_markers_lxml(para_elem, comment_id, anchor_token)

        doc_tree.write(document_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
        c_tree.write(comments_xml,   xml_declaration=True, encoding="UTF-8", standalone=True)

        COMMENTS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
        if os.path.exists(rels_xml):
            r_tree = LET.parse(rels_xml, parser)
            r_root = r_tree.getroot()
        else:
            r_root = LET.Element(f"{{{REL_NS}}}Relationships")
            r_tree = LET.ElementTree(r_root)

        if not any(rel.get("Type") == COMMENTS_TYPE for rel in r_root):
            rid = _next_rid_lxml(r_root)
            LET.SubElement(r_root, f"{{{REL_NS}}}Relationship",
                           {"Id": rid, "Type": COMMENTS_TYPE, "Target": "comments.xml"})
            r_tree.write(rels_xml, xml_declaration=True, encoding="UTF-8", standalone=True)

        ct_tree = LET.parse(content_types_xml, parser)
        ct_root = ct_tree.getroot()
        CT = f"{{{CT_NS}}}"
        if not any(el.get("PartName") == "/word/comments.xml" for el in ct_root.findall(f"{CT}Override")):
            LET.SubElement(ct_root, f"{CT}Override", {
                "PartName":    "/word/comments.xml",
                "ContentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
            })
            ct_tree.write(content_types_xml, xml_declaration=True, encoding="UTF-8", standalone=True)

        new_docx = docx_path + ".tmp"
        with zipfile.ZipFile(new_docx, "w", zipfile.ZIP_DEFLATED) as z:
            for root, _, files in os.walk(tmp):
                for file in files:
                    full = os.path.join(root, file)
                    rel  = os.path.relpath(full, tmp)
                    z.write(full, rel)
        os.replace(new_docx, docx_path)

    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _apply_comments_stdlib(docx_path: str, comments: list, author: str):
    """Fallback using stdlib ET (only if lxml is not installed).
    Accepts a list of (para_index, text, anchor_token) tuples — one balloon per entry."""
    tmp = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            z.extractall(tmp)

        word_dir          = os.path.join(tmp, "word")
        rels_dir          = os.path.join(word_dir, "_rels")
        os.makedirs(rels_dir, exist_ok=True)
        document_xml      = os.path.join(word_dir, "document.xml")
        comments_xml      = os.path.join(word_dir, "comments.xml")
        rels_xml          = os.path.join(rels_dir, "document.xml.rels")
        content_types_xml = os.path.join(tmp, "[Content_Types].xml")

        doc_tree   = ET.parse(document_xml)
        doc_root   = doc_tree.getroot()
        body       = doc_root.find(f"{{{W_NS}}}body")
        paragraphs = body.findall(f"{{{W_NS}}}p") if body is not None else []

        if os.path.exists(comments_xml):
            comments_tree = ET.parse(comments_xml)
            comments_root = comments_tree.getroot()
        else:
            comments_root = ET.Element(f"{{{W_NS}}}comments")
            comments_tree = ET.ElementTree(comments_root)

        existing_ids = [
            int(c.get(f"{{{W_NS}}}id"))
            for c in comments_root.findall(f"{{{W_NS}}}comment")
            if c.get(f"{{{W_NS}}}id") and c.get(f"{{{W_NS}}}id").isdigit()
        ]
        next_id = max(existing_ids) + 1 if existing_ids else 0

        # ── Pre-compute targets and insert right-to-left (same as lxml version) ──
        comment_entries = []
        for idx, text, anchor_token in comments:
            if idx is None or idx < 0 or idx >= len(paragraphs):
                continue

            comment_id = str(next_id)
            next_id += 1

            comment = ET.SubElement(
                comments_root, f"{{{W_NS}}}comment",
                {f"{{{W_NS}}}id": comment_id, f"{{{W_NS}}}author": author, f"{{{W_NS}}}initials": "JQ"},
            )
            p = ET.SubElement(comment, f"{{{W_NS}}}p")
            r = ET.SubElement(p, f"{{{W_NS}}}r")
            t = ET.SubElement(r, f"{{{W_NS}}}t")
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = text
            comment_entries.append((idx, anchor_token, comment_id))

        from collections import defaultdict
        para_groups = defaultdict(list)
        for idx, anchor_token, comment_id in comment_entries:
            para_groups[idx].append((anchor_token, comment_id))

        w_prefix = f"{{{W_NS}}}"
        for para_idx, group in para_groups.items():
            para_elem = paragraphs[para_idx]
            targets = []
            for anchor_token, comment_id in group:
                first_run, last_run = (None, None)
                if anchor_token:
                    first_run, last_run = _find_targeted_run_range(para_elem, w_prefix, anchor_token)
                targets.append((first_run, last_run, comment_id, anchor_token))
            targets.sort(key=lambda t: t[0] if t[0] is not None else -1, reverse=True)
            for first_run, last_run, comment_id, anchor_token in targets:
                _insert_comment_markers(para_elem, comment_id, anchor_token)

        doc_tree.write(document_xml, encoding="utf-8", xml_declaration=True)
        comments_tree.write(comments_xml, encoding="utf-8", xml_declaration=True)

        if os.path.exists(rels_xml):
            rels_tree = ET.parse(rels_xml)
            rels_root = rels_tree.getroot()
        else:
            rels_root = ET.Element(f"{{{REL_NS}}}Relationships")
            rels_tree = ET.ElementTree(rels_root)

        COMMENTS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
        if not any(rel.get("Type") == COMMENTS_TYPE for rel in rels_root.findall(f"{{{REL_NS}}}Relationship")):
            rid = _next_rid(rels_root)
            ET.SubElement(rels_root, f"{{{REL_NS}}}Relationship",
                          {"Id": rid, "Type": COMMENTS_TYPE, "Target": "comments.xml"})
            rels_tree.write(rels_xml, encoding="utf-8", xml_declaration=True)

        ct_tree = ET.parse(content_types_xml)
        ct_root = ct_tree.getroot()
        if not any(el.get("PartName") == "/word/comments.xml" for el in ct_root.findall(f"{{{CT_NS}}}Override")):
            ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {
                "PartName": "/word/comments.xml",
                "ContentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
            })
            ct_tree.write(content_types_xml, encoding="utf-8", xml_declaration=True)

        new_docx = docx_path + ".tmp"
        with zipfile.ZipFile(new_docx, "w", zipfile.ZIP_DEFLATED) as z:
            for root, _, files in os.walk(tmp):
                for file in files:
                    full = os.path.join(root, file)
                    rel  = os.path.relpath(full, tmp)
                    z.write(full, rel)
        os.replace(new_docx, docx_path)

    finally:
        shutil.rmtree(tmp, ignore_errors=True)