import re
from typing import Dict, Optional, List, Tuple
from docx import Document
from core_utils import (
    QCResult,
    safe_word_count,
    normalize_heading,
    is_probable_heading,
    highlight_entire_paragraph,
    highlight_token,
    _CANONICAL_SECTIONS,
    get_paragraph_text,
)

# ==========================================================
# CONSTANTS
# ==========================================================

TITLE_MAX_CHARS = 150
SUMMARY_MIN = 10
SUMMARY_MAX = 50
ABSTRACT_MIN = 150
ABSTRACT_MAX = 300

ABBR_TOKEN = re.compile(r"\b[A-Z]{2,6}\b")
ABBR_WHITELIST = {
    "DNA", "RNA", "ATP", "ADP", "NADH", "NAD",
    "PCR", "PBS", "EDTA", "HIV", "SARS",
    "COVID", "ELISA", "NGS", "UV", "IR", "PH"
}
ABBR_STOPWORDS = {
    "AND", "OR", "OF", "WITH", "IN", "ON",
    "FOR", "TO", "THE", "A", "AN", "BY",
    "AS", "AT", "FROM"
}

EMAIL_PATTERN = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
FREE_EMAIL_DOMAINS = {
    "gmail.com", "yahoo.com", "hotmail.com",
    "outlook.com", "icloud.com", "aol.com",
    "proton.me", "protonmail.com",
    # Common Chinese free email providers
    "163.com", "126.com", "qq.com", "sina.com",
    "sina.cn", "sohu.com", "foxmail.com",
    "yeah.net", "139.com",
}

# UNIVERSAL FIX: allow any whitespace (incl NBSP) between words
CORR_LABEL_PATTERN = re.compile(
    r"\b("
    r"corresponding\s+authors?|"          # singular AND plural: "Corresponding author(s)"
    r"address\s+for\s+correspondence|"
    r"correspondence"
    r")\b",
    re.I
)

# Co-author email section label detector.
# Must match all real-world variants:
#   "Email addresses of the co-authors:"
#   "Email address of the authors:"
#   "Co-author emails:"
#   "Email addresses of co-authors"
#   "All authors' email address"           <-- possessive singular
#   "All authors email address"            <-- no apostrophe singular
# NOTE: \b fails on "co-authors" because hyphen is not a word char.
# Use (?<!\w) / (?!\w) anchors instead of \b for hyphenated words.
COAUTHOR_EMAIL_LABEL_PATTERN = re.compile(
    r"(?i)"
    r"(?:email\s+addresses?\s+of\s+(?:the\s+)?(?:all\s+)?(?:co-?)?authors?"  # "email address(es) of (the/all) (co-)authors"
    r"|email\s+address\s+of\s+(?:the\s+)?co-authors?"             # "email address of (the) co-authors" singular
    r"|(?:all\s+)?(?:co-?)?authors?['’]?\s+email\s+addresses?"        # "(all) (co-)authors(') email addresses"
    r"|(?:all\s+)?(?:co-?)?authors?['’]?\s+email\s+address(?!\w)"    # "(all) authors' email address" singular
    r"|co-?authors?\s+emails?"                                        # "co-author emails"
    r"|email\s+addresses?\s+of\s+co-authors?"                      # "email addresses of co-authors"
    r"|e-?mail\s+addresses?:?"                                        # bare "E-mail addresses:" label in manuscript
    r"|emails?\s+of\s+(?:all\s+)?authors?"                         # "emails of (all) authors"
    r")"
)

ETHICS_PATTERN = re.compile(
    r"\b(ethics|ethical|IRB|IACUC|"
    r"institutional\s+review\s+board|"
    r"approv(?:al|ed)|informed\s+consent|"
    r"Declaration\s+of\s+Helsinki|Helsinki|"
    r"ARRIVE|animal\s+care|human\s+subject|"
    r"protocol\s+(?:was\s+)?approv|"
    r"exempt(?:ion)?|waived?|waiver)\b",
    re.IGNORECASE,
)

# Structural label prefixes that mark a paragraph as a note/statement regardless
# of its specific content.  Matches any of these words at the very start of the
# paragraph followed by an optional space and a colon (e.g. "NOTE:", "Ethics:",
# "Declaration:").  Case-insensitive so "note:", "NOTE:", "Note:" all match.
_STATEMENT_LABEL_PATTERN = re.compile(
    r"^\s*("
    r"note|notes|notice|nb|"                          # generic note markers
    r"important|attention|caution|warning|reminder|"  # advisory markers
    r"ethics|ethical|"                                # ethics-specific labels
    r"declaration|statement|disclaimer|disclosure|"   # formal statement labels
    r"approval|approved|"                             # approval labels
    r"remark|remarks|please\s+note"                  # other common openers
    r")\s*:",
    re.IGNORECASE,
)

# ==========================================================
# ACADEMIC DEGREES (S1.7b)
# Comprehensive list covering dotted/undotted forms for all disciplines
# commonly seen in biomedical/scientific JoVE manuscripts.
# Lookahead/lookbehind guards prevent matching inside longer words.
# Applied ONLY to the author line — not to the rest of the document.
# ==========================================================
ACADEMIC_DEGREE_PATTERN = re.compile(
    r'(?<![A-Za-z])('
    # Medical doctorates — must come before short forms (MD before M)
    r'M\.?B\.?B\.?S\.?|'      # MBBS / M.B.B.S.
    r'M\.?B\.?Ch\.?B\.?|'     # MBChB / M.B.Ch.B.
    r'M\.?D\.?|'               # MD / M.D.
    r'D\.?O\.?|'               # DO / D.O.
    r'D\.?M\.?D\.?|'           # DMD / D.M.D. (dental)
    # Research / academic doctorates
    r'Ph\.?D\.?|'              # PhD / Ph.D.
    r'D\.?Sc\.?|'              # DSc / D.Sc.
    r'Sc\.?D\.?|'              # ScD / Sc.D.
    r'Ed\.?D\.?|'              # EdD / Ed.D.
    r'Psy\.?D\.?|'             # PsyD / Psy.D.
    r'D\.?P\.?H\.?|'           # DPH / D.P.H.
    # Pharmacy, veterinary, clinical doctorates
    r'Pharm\.?D\.?|'           # PharmD / Pharm.D.
    r'D\.?V\.?M\.?|'           # DVM / D.V.M.
    r'D\.?N\.?P\.?|'           # DNP / D.N.P.
    r'D\.?P\.?T\.?|'           # DPT / D.P.T.
    # Law / business
    r'J\.?D\.?|'               # JD / J.D.
    r'L\.?L\.?M\.?|'           # LLM / L.L.M.
    r'M\.?B\.?A\.?|'           # MBA / M.B.A.
    # Masters (longer forms before short MS/BS to avoid partial match)
    r'M\.?P\.?H\.?|'           # MPH / M.P.H.
    r'M\.?H\.?S\.?|'           # MHS / M.H.S.
    r'M\.?S\.?N\.?|'           # MSN / M.S.N.
    r'M\.?P\.?A\.?|'           # MPA / M.P.A.
    r'M\.?Sc?\.?|'             # MSc / M.Sc. / MS / M.S.
    r'B\.?S\.?N\.?|'           # BSN / B.S.N.
    r'B\.?Sc?\.?|'             # BSc / B.Sc. / BS / B.S.
    r'B\.?A\.?|'               # BA / B.A.
    # Fellowship / board designations (surgical, medical, nursing)
    r'FACS|FACP|FACOG|FAAN|FAAO|FAHA|FASN|'
    r'FRCS|FRCSC|FRCSI|MRCS|MRCP|FRCPE|FRCOG|'
    # Nursing / advanced practice
    r'C\.?R\.?N\.?A\.?|'       # CRNA / C.R.N.A.
    r'R\.?N\.?|'               # RN / R.N.
    r'N\.?P\.?|'               # NP / N.P.
    r'PA-C|P\.?A\.?'           # PA-C / PA / P.A.
    r')(?![A-Za-z])',
    re.I
)

# ==========================================================
# DATA AVAILABILITY (S1.14) — Original Research Articles
# ==========================================================

# Any hyperlink or DOI counts as a verifiable repository link
DATA_LINK_PATTERN = re.compile(
    r'https?://\S+'             # Any https / http URL
    r'|doi\.org/\S+'            # doi.org resolver
    r'|10\.\d{4,}/\S+',         # Bare DOI (10.XXXX/...)
    re.I
)

# "Available upon request" and close variants — not acceptable for Original Research
UPON_REQUEST_PATTERN = re.compile(
    r'\bdata\b.{0,60}\bupon\s+(reasonable\s+)?request\b'
    r'|\bavailable\s+(on|upon)\s+(reasonable\s+)?request\b'
    r'|\brequest\s+(to\s+)?the\s+(corresponding\s+)?author\b',
    re.I
)

ABSTRACT_SUBHEADINGS = {
    "BACKGROUND", "METHODS", "RESULTS",
    "CONCLUSIONS", "OBJECTIVE", "OBJECTIVES",
    "AIMS", "AIM", "PURPOSE", "INTRODUCTION",
    "DISCUSSION", "CONCLUSION", "SUMMARY",
    "SIGNIFICANCE", "OVERVIEW"
}

SECTION_ORDERS = {
    "Methods Article": [
        "TITLE", "AFFILIATIONS", "SUMMARY", "ABSTRACT", "INTRODUCTION",
        "PROTOCOL", "RESULTS", "FIGURE_AND_TABLE_LEGENDS", "DISCUSSION",
        "ACKNOWLEDGEMENTS", "DISCLOSURES", "REFERENCES"
    ],
    "Original Research Article": [
        "TITLE", "AFFILIATIONS", "SUMMARY", "ABSTRACT", "INTRODUCTION",
        "PROTOCOL", "RESULTS", "DATA_AVAILABILITY", "FIGURE_AND_TABLE_LEGENDS",
        "DISCUSSION", "ACKNOWLEDGEMENTS", "DISCLOSURES", "AUTHOR_CONTRIBUTIONS",
        "REFERENCES"
    ],
    "Review Article": [
        "TITLE", "AFFILIATIONS", "SUMMARY", "ABSTRACT", "INTRODUCTION",
        "REVIEW_AND_PERSPECTIVES", "CONCLUSIONS", "FIGURE_AND_TABLE_LEGENDS",
        "ACKNOWLEDGEMENTS", "DISCLOSURES", "REFERENCES"
    ],
    "Case Report": [
        "TITLE", "AFFILIATIONS", "SUMMARY", "ABSTRACT", "INTRODUCTION",
        "CASE_PRESENTATION", "DIAGNOSIS_ASSESSMENT_AND_PLAN", "RESULTS",
        "DISCUSSION", "ACKNOWLEDGEMENTS", "DISCLOSURES", "REFERENCES"
    ],
}

# Human-readable expected JoVE string for formatting suggestions
EXPECTED_HEADINGS = {
    "TITLE": "TITLE",
    "ABSTRACT": "ABSTRACT",
    "AFFILIATIONS": "AFFILIATIONS",
    "SUMMARY": "SUMMARY",
    "INTRODUCTION": "INTRODUCTION",
    "PROTOCOL": "PROTOCOL",
    "RESULTS": "RESULTS",
    "DISCUSSION": "DISCUSSION",
    "ACKNOWLEDGEMENTS": "ACKNOWLEDGEMENTS",
    "DISCLOSURES": "DISCLOSURES",
    "REFERENCES": "REFERENCES",
    "DATA_AVAILABILITY": "DATA AVAILABILITY",
    "AUTHOR_CONTRIBUTIONS": "AUTHOR CONTRIBUTIONS",
    "REVIEW_AND_PERSPECTIVES": "REVIEW AND PERSPECTIVES",
    "CONCLUSIONS": "CONCLUSIONS",
    "CASE_PRESENTATION": "CASE PRESENTATION",
    "DIAGNOSIS_ASSESSMENT_AND_PLAN": "DIAGNOSIS, ASSESSMENT, AND PLAN",
    "FIGURE_AND_TABLE_LEGENDS": "FIGURE AND TABLE LEGENDS"
}

# ==========================================================
# UNIVERSAL HELPERS (NO HARD-CODED FILE FIXES)
# ==========================================================

def _paragraph_is_numbered_list(p) -> bool:
    """
    UNIVERSAL FIX:
    Word list numbering often does NOT appear in paragraph.text.
    Detect list-numbered paragraphs via underlying XML (<w:numPr>).
    """
    try:
        ppr = p._p.pPr
        if ppr is None:
            return False
        numpr = ppr.numPr
        return numpr is not None
    except Exception:
        return False


def _iter_all_paragraph_texts(doc: Document) -> List[str]:
    """
    More robust global text view (includes tables).
    Used for label/email detection where templates may place content in tables.
    """
    texts: List[str] = []
    # Body paragraphs
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            texts.append(t)

    # Table paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    t = (p.text or "").strip()
                    if t:
                        texts.append(t)
    return texts


def _find_first_label_pos(texts: List[str], pattern: re.Pattern) -> Optional[int]:
    for i, t in enumerate(texts):
        if pattern.search(t or ""):
            return i
    return None


def _extract_emails_from_texts(texts: List[str]) -> List[str]:
    blob = " ".join(texts)
    return list(dict.fromkeys(EMAIL_PATTERN.findall(blob)))


# ==========================================================
# BASIC SECTION / TEXT HELPERS
# ==========================================================

def find_title_idx(doc: Document) -> Optional[int]:
    for i, p in enumerate(doc.paragraphs[:80]):
        if re.match(r"^\s*TITLE\s*:", p.text or "", re.I):
            return i
    for i, p in enumerate(doc.paragraphs[:30]):
        if (p.text or "").strip():
            return i
    return None


def scan_headings(doc: Document) -> Dict[str, int]:
    """
    Scan for section headings across ALL content — body paragraphs AND
    body-level SDTs (content controls that sit directly in <w:body> and
    are invisible to doc.paragraphs).
    """
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    found: Dict[str, int] = {}

    def _process_candidate(txt: str, anchor_idx: int):
        """Test one candidate text at a given anchor paragraph index."""
        if not txt:
            return
        if _paragraph_is_numbered_list(doc.paragraphs[anchor_idx]
                                       if anchor_idx < len(doc.paragraphs)
                                       else doc.paragraphs[-1]):
            return
        numeric_match = re.match(r"^\s*\d+(\.\d+)*\.?\s+", txt)
        if numeric_match:
            remainder = txt[numeric_match.end():].strip()
            if normalize_heading(remainder) not in _CANONICAL_SECTIONS:
                return
            txt = remainder
        if len(txt.split()) > 6:
            return
        if is_probable_heading(txt):
            norm = normalize_heading(txt)
            if norm not in found:
                found[norm] = anchor_idx

    # 1. Body paragraphs
    for i, p in enumerate(doc.paragraphs):
        txt = (p.text or "").strip()
        _process_candidate(txt, i)

    # 2. Body-level SDTs — content controls directly in <w:body>
    try:
        elem_to_idx = {p._element: i for i, p in enumerate(doc.paragraphs)}
        last_para_idx = 0
        for child in doc.element.body:
            ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if ctag == 'p':
                last_para_idx = elem_to_idx.get(child, last_para_idx)
            elif ctag == 'sdt':
                for sdt_p in child.findall(
                    f'.//{{{_W}}}sdtContent//{{{_W}}}p'
                ):
                    parts = [t.text for t in sdt_p.findall(f'.//{{{_W}}}t')
                             if t.text]
                    txt = ''.join(parts).strip()
                    _process_candidate(txt, last_para_idx)
    except Exception:
        pass

    # ── Implicit AFFILIATIONS detection ──────────────────────────────────────
    if "AFFILIATIONS" not in found:
        _AFFIL_RE = re.compile(
            r"^(?:[¹²³⁴⁵⁶⁷⁸⁹⁰\d]+\s*)?(?:department|school|institute|hospital|university|college|faculty|center|centre|clinic|lab)\b",
            re.IGNORECASE
        )
        for i, p in enumerate(doc.paragraphs[:60]):
            txt = (p.text or "").strip()
            if not txt:
                continue
            if _AFFIL_RE.match(txt):
                found["AFFILIATIONS"] = i
                break

    return found

def get_section_span(doc, heading_key, headings):
    if heading_key not in headings:
        return None, None
    start = headings[heading_key] + 1
    end = len(doc.paragraphs)

    current = headings[heading_key]
    next_idx = None
    for _, v in headings.items():
        if v > current:
            next_idx = v if next_idx is None else min(next_idx, v)
    if next_idx is not None:
        end = next_idx
    return start, end


def _build_para_to_body_map(doc):
    """
    Returns a dict mapping paragraph index -> body child index.
    Needed to locate body-level SDTs (content controls) that sit between
    paragraph elements in <w:body> and are invisible to doc.paragraphs.
    """
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    mapping = {}
    para_idx = 0
    for body_idx, child in enumerate(doc.element.body):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'p':
            mapping[para_idx] = body_idx
            para_idx += 1
    return mapping


def collect_text(doc, start, end):
    """
    Collect (paragraph_index, text) pairs from a section range.

    Reads:
    1. Plain paragraph text within [start, end)
    2. Text boxes (w:txbxContent) and content controls (w:sdt) WITHIN paragraphs
    3. Body-level SDTs (w:sdt direct children of w:body) that fall BETWEEN the
       heading paragraph and the next heading — catches abstracts/sections placed
       inside a content control / structured document tag at the body level.
    """
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    out = []

    # Pass 1: paragraph text + inline text boxes / SDTs
    for i in range(start or 0, end or 0):
        para = doc.paragraphs[i]
        t = get_paragraph_text(para).strip()
        if t:
            out.append((i, t))
        try:
            p_elem = para._element
            for txbx_p in p_elem.findall(f'.//{{{_W}}}txbxContent//{{{_W}}}p'):
                parts = [tn.text for tn in txbx_p.findall(f'.//{{{_W}}}t') if tn.text]
                txbx_text = ''.join(parts).strip()
                if txbx_text:
                    out.append((i, txbx_text))
            for sdt_p in p_elem.findall(f'.//{{{_W}}}sdtContent//{{{_W}}}p'):
                parts = [tn.text for tn in sdt_p.findall(f'.//{{{_W}}}t') if tn.text]
                sdt_text = ''.join(parts).strip()
                if sdt_text:
                    out.append((i, sdt_text))
        except Exception:
            pass

    # Pass 2: body-level SDTs between the heading paragraph and the next heading.
    # These are direct children of <w:body> that doc.paragraphs skips entirely.
    # Example: abstract placed in a content control -> body[14]=ABSTRACT heading,
    #          body[15]=<w:sdt> with abstract text, body[16]=INTRODUCTION heading.
    try:
        para_to_body = _build_para_to_body_map(doc)
        body_children = list(doc.element.body)
        # heading paragraph is the one BEFORE start
        heading_para_idx = (start or 1) - 1
        body_start = para_to_body.get(heading_para_idx)
        body_end   = para_to_body.get(end) if end is not None else None
        if body_start is not None:
            scan_end = body_end if body_end is not None else len(body_children)
            # Anchor all body-level SDT text to the heading paragraph index
            anchor = heading_para_idx
            for bi in range(body_start + 1, scan_end):
                child = body_children[bi]
                ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
                if ctag == 'sdt':
                    for sdt_p in child.findall(f'.//{{{_W}}}sdtContent//{{{_W}}}p'):
                        parts = [tn.text for tn in sdt_p.findall(f'.//{{{_W}}}t') if tn.text]
                        sdt_text = ''.join(parts).strip()
                        if sdt_text:
                            out.append((anchor, sdt_text))
    except Exception:
        pass

    return out


# ==========================================================
# STRUCTURAL FORMATTING SUMMARY CHECK
# ==========================================================

# Per editorial feedback: these heading variants are all acceptable
# and must NOT be flagged even though they differ from EXPECTED_HEADINGS.
# Key = canonical section key, Value = set of acceptable raw forms (uppercased, no trailing colon/space).
ACCEPTABLE_HEADING_ALIASES = {
    # ── Shared across ALL article types ───────────────────────────────────
    "AFFILIATIONS": {
        "AFFILIATIONS",
        "AFFILIATION",
        "AUTHORS AND AFFILIATIONS",
        "AUTHOR AND AFFILIATIONS",
        "AUTHORS & AFFILIATIONS",
        "AUTHOR AFFILIATIONS",
        "AUTHORS AFFILIATIONS",
    },
    "SUMMARY": {
        "SUMMARY",
        "SHORT SUMMARY",
        "LAY SUMMARY",
        "VIDEO SUMMARY",
        "ARTICLE SUMMARY",
    },
    "ABSTRACT": {
        "ABSTRACT",
        "STRUCTURED ABSTRACT",
        "ARTICLE ABSTRACT",
    },
    "INTRODUCTION": {
        "INTRODUCTION",
        "BACKGROUND",
        "BACKGROUND AND INTRODUCTION",
        "INTRODUCTION AND BACKGROUND",
    },
    "RESULTS": {
        "RESULTS",
        "RESULTS AND DISCUSSION",
        "RESULTS AND ANALYSIS",
        "KEY RESULTS",
        "MAIN RESULTS",
        "REPRESENTATIVE RESULTS",
    },
    "DISCUSSION": {
        "DISCUSSION",
        "RESULTS AND DISCUSSION",
        "DISCUSSION AND CONCLUSIONS",
        "DISCUSSION AND CONCLUSION",
    },
    "ACKNOWLEDGEMENTS": {
        "ACKNOWLEDGEMENTS",
        "ACKNOWLEDGMENTS",
        "ACKNOWLEDGEMENT",
        "ACKNOWLEDGMENT",
    },
    "DISCLOSURES": {
        "DISCLOSURES",
        "DISCLOSURE",
    },
    "REFERENCES": {
        "REFERENCES",
        "REFERENCE",
        "BIBLIOGRAPHY",
        "REFERENCE LIST",
        "CITATIONS",
    },
    # ── Original Research Article only ────────────────────────────────────
    "PROTOCOL": {
        "PROTOCOL",
    },
    "DATA_AVAILABILITY": {
        "DATA AVAILABILITY",
        "DATA AVAILABILITY STATEMENT",
        "DATA AVAILABILITY SECTION",
        "DATA AVAILABILITY POLICY",
        "AVAILABILITY OF DATA",
        "AVAILABILITY OF DATA AND MATERIALS",
        "DATA AND CODE AVAILABILITY",
        "DATA ACCESS",
        "DATA SHARING",
        "DATA SHARING STATEMENT",
    },
    "FIGURE_AND_TABLE_LEGENDS": {
        "FIGURE AND TABLE LEGENDS",
        "FIGURE AND TABLE LEGENDS:",
        "FIGURES AND TABLE LEGENDS",
        "FIGURE AND TABLES LEGENDS",
        "FIGURES AND TABLES LEGENDS",
        "FIGURE LEGENDS",
        "TABLE LEGENDS",
        "FIGURE CAPTIONS",
        "FIGURE AND TABLE CAPTIONS",
        "LEGENDS",
    },
    "AUTHOR_CONTRIBUTIONS": {
        "AUTHOR CONTRIBUTIONS",
        "AUTHOR CONTRIBUTION",
        "AUTHORS CONTRIBUTIONS",
        "AUTHORS CONTRIBUTION",
        "AUTHORS' CONTRIBUTIONS",
        "AUTHORS' CONTRIBUTION",
        "AUTHOR'S CONTRIBUTIONS",
        "AUTHOR'S CONTRIBUTION",
        "CONTRIBUTIONS",
        "CONTRIBUTORSHIP",
        "AUTHOR ROLES",
    },
    # ── Review Article only ────────────────────────────────────────────────
    "REVIEW_AND_PERSPECTIVES": {
        "REVIEW AND PERSPECTIVES",
        "REVIEW AND PERSPECTIVE",
        "REVIEWS AND PERSPECTIVES",
        "REVIEW",
        "PERSPECTIVES",
        "PERSPECTIVE",
        "REVIEW AND FUTURE PERSPECTIVES",
        "CURRENT PERSPECTIVES",
        "EXPERT PERSPECTIVES",
    },
    "CONCLUSIONS": {
        "CONCLUSIONS",
        "CONCLUSION",
        "CONCLUDING REMARKS",
        "SUMMARY AND CONCLUSIONS",
        "SUMMARY AND CONCLUSION",
        "FINAL REMARKS",
        "CLOSING REMARKS",
    },
    # ── Case Report only ──────────────────────────────────────────────────
    "CASE_PRESENTATION": {
        "CASE PRESENTATION",
        "CASE REPORT",
        "CASE DESCRIPTION",
        "CLINICAL PRESENTATION",
        "PATIENT PRESENTATION",
        "THE CASE",
        "CASE HISTORY",
    },
    "DIAGNOSIS_ASSESSMENT_AND_PLAN": {
        "DIAGNOSIS, ASSESSMENT, AND PLAN",
        "DIAGNOSIS AND ASSESSMENT",
        "ASSESSMENT AND PLAN",
        "DIAGNOSIS AND PLAN",
        "DIAGNOSTIC ASSESSMENT",
    },
}


def check_heading_formatting(doc: Document, headings: Dict[str, int]) -> List[QCResult]:
    """
    FIX (NO REGRESSION):
    Only evaluate *real section headings* (the canonical keys we explicitly expect).
    Uses ACCEPTABLE_HEADING_ALIASES to allow editorial-approved variants without flagging.
    """
    results: List[QCResult] = []
    bad_headings: List[str] = []
    bad_heading_indices: List[int] = []
    bad_heading_raws: List[str] = []

    for canonical, idx in headings.items():
        if canonical not in EXPECTED_HEADINGS:
            continue

        raw = (doc.paragraphs[idx].text or "").strip()

        # GUARD: If the paragraph text is longer than any possible section heading
        # it was detected implicitly (e.g. AFFILIATIONS found via "¹Department of...")
        # rather than as an explicit heading. Never flag these — they are content lines.
        if len(raw.split()) > 8:
            continue

        clean_raw = re.sub(r"\s+", " ", raw).strip()
        clean_raw = clean_raw.strip(" :")

        expected = EXPECTED_HEADINGS[canonical]

        # Check against acceptable aliases first — if any match, skip flagging
        acceptable = ACCEPTABLE_HEADING_ALIASES.get(canonical, {expected.upper()})
        if clean_raw.upper() in acceptable:
            continue

        if clean_raw.upper() != expected.upper():
            bad_headings.append(f"• '{raw}' -> should be '{expected}'")
            bad_heading_indices.append(idx)
            bad_heading_raws.append(raw)

    title_idx = find_title_idx(doc) or 0

    if bad_headings:
        msg = (
            "Note: The following sections were identified correctly, but do not match the exact JoVE "
            "standard terminology. Please update the heading text:\n"
            + "\n".join(bad_headings)
        )
        # Highlight each bad heading paragraph at its own location
        for bi_idx, bi_raw in zip(bad_heading_indices, bad_heading_raws):
            highlight_token(doc, bi_idx, bi_raw)
        # Anchor the comment to the first bad heading (not the title)
        first_bad_idx = bad_heading_indices[0] if bad_heading_indices else title_idx
        results.append(QCResult(
            "S1.X Section Heading Formatting",
            "FAIL",
            msg,
            first_bad_idx,
            "Heading Format Summary",
            anchor_token=bad_heading_raws[0] if bad_heading_raws else None
        ))
    else:
        results.append(QCResult(
            "S1.X Section Heading Formatting",
            "PASS",
            "All detected JoVE section headings match the standard terminology.",
            title_idx,
            "Heading Format Summary"
        ))

    return results


# ==========================================================
# CHECKS
# ==========================================================

def check_title(doc):
    results = []
    idx = find_title_idx(doc)

    if idx is None:
        results.append(QCResult("S1.1 Title ≤150 characters", "FAIL", "Title not found.", None, None))
        results.append(QCResult("S1.2 Title must avoid abbreviations", "FAIL", "Title not found.", None, None))
        return results

    raw = doc.paragraphs[idx].text.strip()
    title = re.sub(r"^\s*TITLE\s*:\s*", "", raw, flags=re.I)

    if len(title) > TITLE_MAX_CHARS:
        highlight_entire_paragraph(doc, idx)
        results.append(QCResult("S1.1 Title ≤150 characters", "FAIL",
                                f"Title is {len(title)} characters.", idx, title))
    else:
        results.append(QCResult("S1.1 Title ≤150 characters", "PASS",
                                f"Title length OK ({len(title)}).", idx, title))

    tokens = ABBR_TOKEN.findall(title)
    bad = [t for t in tokens if t not in ABBR_WHITELIST and t not in ABBR_STOPWORDS]

    if bad:
        for t in set(bad):
            highlight_token(doc, idx, t)
        results.append(QCResult("S1.2 Title must avoid abbreviations", "FAIL",
                                f"Abbreviations detected: {', '.join(sorted(set(bad)))}.", idx, title,
                                anchor_token=sorted(set(bad))[0]))
    else:
        results.append(QCResult("S1.2 Title must avoid abbreviations", "PASS",
                                "No problematic abbreviations detected.", idx, title))
    return results


def check_summary(doc, headings):
    results = []
    start, end = get_section_span(doc, "SUMMARY", headings)
    if start is None:
        results.append(QCResult("S1.3 Summary length 10–50 words", "FAIL",
                                "Summary section not found.", None, None))
        return results

    block = collect_text(doc, start, end)
    full = " ".join(t for _, t in block)
    wc = safe_word_count(full)
    idx = block[0][0] if block else None

    if wc > 350:
        highlight_entire_paragraph(doc, idx)
        results.append(QCResult("S1.3 Summary boundary leak", "FAIL",
                                f"Summary section exceeds logical limits ({wc} words). A subsequent heading is missing or improperly formatted.", idx, full[:100] + "..."))
    elif wc < SUMMARY_MIN or wc > SUMMARY_MAX:
        highlight_entire_paragraph(doc, idx)
        results.append(QCResult("S1.3 Summary length 10–50 words", "FAIL",
                                f"Summary is {wc} words.", idx, full))
    else:
        results.append(QCResult("S1.3 Summary length 10–50 words", "PASS",
                                f"Summary length OK ({wc}).", idx, full))
    return results


def check_abstract(doc, headings):
    results = []
    start, end = get_section_span(doc, "ABSTRACT", headings)
    if start is None:
        results.append(QCResult("S1.4 Abstract length 150–300 words", "FAIL",
                                "Abstract section not found.", None, None))
        results.append(QCResult("S1.5 Abstract paragraph format", "FAIL",
                                "Abstract section not found.", None, None))
        return results

    block = collect_text(doc, start, end)
    full = " ".join(t for _, t in block)
    wc = safe_word_count(full)
    anchor_idx = block[0][0] if block else None

    if wc > 800:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult("S1.4 Abstract boundary leak", "FAIL",
                                f"Abstract section exceeds logical limits ({wc} words). A subsequent heading is missing or improperly formatted.", anchor_idx, full[:100] + "..."))
    elif wc < ABSTRACT_MIN or wc > ABSTRACT_MAX:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult("S1.4 Abstract length 150–300 words", "FAIL",
                                f"Abstract is {wc} words.", anchor_idx, full))
    else:
        results.append(QCResult("S1.4 Abstract length 150–300 words", "PASS",
                                f"Abstract length OK ({wc}).", anchor_idx, full))

    # Rule: Abstract must be a plain paragraph for ALL article types.
    # ANY line matching a "Label: text" pattern is a subheading violation.
    # FIX: Collect ALL labels and emit ONE comment at the abstract heading (anchor_idx),
    # not a separate comment per subheading paragraph.
    found_labels = []
    for idx, text in block:
        m = re.match(r"^\s*([A-Za-z][A-Za-z ]{2,24})\s*:\s+\S", text)
        if m:
            label = m.group(1).strip()
            if re.search(r"https?://|www\.", text):
                continue
            highlight_token(doc, idx, label + ":")
            found_labels.append(label)
    if found_labels:
        label_list = ", ".join(f"'{l}'" for l in found_labels)
        results.append(QCResult("S1.5 Abstract paragraph format", "FAIL",
                                f"Abstract must be a plain paragraph. Remove subheading label(s): {label_list}.",
                                anchor_idx, full[:120],
                                anchor_token=found_labels[0] + ":"))
    else:
        results.append(QCResult("S1.5 Abstract paragraph format", "PASS",
                                "Abstract is a plain paragraph (no subheadings detected).", anchor_idx, full))
    return results


def check_section_order(doc, article_type):
    results = []
    expected = SECTION_ORDERS[article_type]
    headings = scan_headings(doc)
    title_idx = find_title_idx(doc)

    # Build reverse alias map: for each expected canonical key, collect all
    # heading keys in the detected headings that are known aliases of it.
    # This handles "REPRESENTATIVE RESULTS" satisfying "RESULTS", etc.
    def _find_heading_for(canonical_key):
        """Find a heading that satisfies the expected canonical key."""
        # Direct match first
        if canonical_key in headings:
            return headings[canonical_key]
        # Check if any detected heading is a known alias
        aliases = ACCEPTABLE_HEADING_ALIASES.get(canonical_key, set())
        for heading_key, heading_idx in headings.items():
            if heading_key in aliases:
                return heading_idx
            # Also check case-insensitive match against aliases
            hk_upper = heading_key.upper().strip()
            if hk_upper in aliases:
                return heading_idx
        return None

    detected = {}
    if title_idx is not None:
        detected["TITLE"] = title_idx
    for k in expected:
        idx = _find_heading_for(k)
        if idx is not None:
            detected[k] = idx

    missing = [s for s in expected if s not in detected]
    if missing:
        anchor = detected.get("AFFILIATIONS") or next((v for k, v in detected.items() if k != "TITLE"), 0)
        highlight_entire_paragraph(doc, anchor)
        results.append(QCResult("S1.6 Section order enforcement", "FAIL",
                                f"Missing section(s): {', '.join(missing)}.", anchor,
                                doc.paragraphs[anchor].text))
        return results

    indices = [detected[s] for s in expected]
    if indices != sorted(indices):
        anchor = None
        for i in range(len(expected) - 1):
            if detected[expected[i]] > detected[expected[i + 1]]:
                anchor = detected[expected[i + 1]]
                highlight_entire_paragraph(doc, anchor)
                break
        results.append(QCResult("S1.6 Section order enforcement", "FAIL",
                                "Sections out of order.", anchor,
                                doc.paragraphs[anchor].text if anchor is not None else None))
    else:
        results.append(QCResult("S1.6 Section order enforcement", "PASS",
                                "Section order OK.", None, None))
    return results


# ==========================================================
# AUTHOR PARSING & EMAILS
# ==========================================================

_SUP_NUM_ONLY = re.compile(r"^[\s\W\d\u00B9\u00B2\u00B3\u2070-\u2079,]+$")

def _parse_authors(author_line: str) -> List[str]:
    parts = [p.strip() for p in author_line.split(",") if p.strip()]
    merged = []
    for p in parts:
        if _SUP_NUM_ONLY.match(p):
            if merged:
                merged[-1] = (merged[-1] + " " + p).strip()
            continue
        merged.append(p)

    cleaned = []
    for a in merged:
        a2 = re.sub(r"[\s\u00B9\u00B2\u00B3\u2070-\u2079\d,]*\*?\s*$", "", a).strip()
        cleaned.append(a2 if a2 else a.strip())
    return cleaned


def _email_search_range(doc, headings) -> Tuple[int, int]:
    """
    Scan from the very start of the document through to the INTRODUCTION
    (or a generous cap) so that emails placed anywhere in the affiliations
    block — including after numbered affiliation lines, footnotes, or
    sub-paragraphs — are always captured.
    """
    intro = headings.get("INTRODUCTION")
    protocol = headings.get("PROTOCOL")
    # Use the earliest major content section as the upper bound
    upper_bounds = [v for v in [intro, protocol] if v is not None]
    end = min(upper_bounds) if upper_bounds else min(len(doc.paragraphs), 300)
    return 0, end


def _extract_emails_in_range(doc, start: int, end: int) -> List[str]:
    text = " ".join((doc.paragraphs[i].text or "") for i in range(max(0, start), min(len(doc.paragraphs), end)))
    emails = list(dict.fromkeys(EMAIL_PATTERN.findall(text)))
    return emails


def _institutional_emails(emails: List[str]) -> List[str]:
    out = []
    for e in emails:
        dom = e.split("@")[-1].lower()
        if dom not in FREE_EMAIL_DOMAINS:
            out.append(e)
    return out

def _validate_institutional_email_mapping(doc, headings, authors: List[str], anchor_idx: int) -> List[QCResult]:
    results: List[QCResult] = []
    es, ee = _email_search_range(doc, headings)
    emails = _extract_emails_in_range(doc, es, ee)
    institutional = _institutional_emails(emails)

    anchor_text = doc.paragraphs[anchor_idx].text if anchor_idx is not None and anchor_idx < len(doc.paragraphs) else ""

    # Zero-email guard: no emails at all → always FAIL regardless of author count
    if len(emails) == 0:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.8 Institutional email for ALL authors (1:1 minimum)",
            "FAIL",
            "No email addresses found in the document. Provide one institutional email per author.",
            anchor_idx,
            anchor_text
        ))
        return results

    # If author count is unknown (authors=[]), flag if fewer than 2 institutional emails
    # (we can't do 1:1 without a count, but ≥2 is the minimum for any multi-author paper)
    if len(authors) == 0:
        if len(institutional) < 2:
            highlight_entire_paragraph(doc, anchor_idx)
            results.append(QCResult(
                "S1.8 Institutional email for ALL authors (1:1 minimum)",
                "FAIL",
                f"Only {len(institutional)} institutional email(s) found. Each author requires one institutional email "
                f"(affiliations section not detected — email count could not be verified against author list).",
                anchor_idx,
                anchor_text
            ))
        else:
            results.append(QCResult(
                "S1.8 Institutional email for ALL authors (1:1 minimum)",
                "PASS",
                f"Found {len(institutional)} institutional email(s) (affiliations section not detected).",
                anchor_idx,
                anchor_text
            ))
        return results

    if len(institutional) < len(authors):
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.8 Institutional email for ALL authors (1:1 minimum)",
            "FAIL",
            f"Found {len(institutional)} institutional email(s) for {len(authors)} author(s). Provide one institutional email per author.",
            anchor_idx,
            anchor_text
        ))
    else:
        results.append(QCResult(
            "S1.8 Institutional email for ALL authors (1:1 minimum)",
            "PASS",
            f"Institutional emails OK ({len(institutional)}/{len(authors)}).",
            anchor_idx,
            anchor_text
        ))

    return results


def _validate_email_section_separation(doc, headings, authors: List[str], anchor_idx: int) -> List[QCResult]:
    """
    UNIVERSAL FIX (no hardcoded ordering):
    Detect corresponding-email block and co-author-email block via labels, regardless of order.
    Then validate emails within each labeled block.
    """
    results: List[QCResult] = []

    texts = _iter_all_paragraph_texts(doc)
    corr_pos = _find_first_label_pos(texts, CORR_LABEL_PATTERN)
    co_pos = _find_first_label_pos(texts, COAUTHOR_EMAIL_LABEL_PATTERN)

    # If we can't even find correspondence label, still fail (rule requires clarity)
    if corr_pos is None:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.9 Email section separation (Co-authors vs Corresponding)",
            "FAIL",
            "Could not find a clear Corresponding Author/Correspondence label. Split emails into two labeled sections.",
            anchor_idx,
            doc.paragraphs[anchor_idx].text
        ))
        return results

    # S1.9 checks ONLY that the two labeled sections exist and are separated.
    # Email content validation (institutional count, 1:1 mapping) is S1.8's job.
    # We do NOT re-validate email addresses here — that would duplicate S1.8 flags.

    missing_corr_label  = corr_pos is None
    missing_coauthor_label = (len(authors) > 1) and (co_pos is None)

    if missing_corr_label or missing_coauthor_label:
        highlight_entire_paragraph(doc, anchor_idx)
        msg_parts = []
        if missing_coauthor_label:
            msg_parts.append(
                "No labeled co-author email section detected. "
                "Add a heading such as 'Email addresses of the co-authors:' before listing co-author emails."
            )
        if missing_corr_label:
            msg_parts.append(
                "No corresponding author label detected. "
                "Add a heading such as '*Email address of the corresponding author:' before the corresponding author's email."
            )
        results.append(QCResult(
            "S1.9 Email section separation (Co-authors vs Corresponding)",
            "FAIL",
            " ".join(msg_parts).strip(),
            anchor_idx,
            doc.paragraphs[anchor_idx].text
        ))
    else:
        results.append(QCResult(
            "S1.9 Email section separation (Co-authors vs Corresponding)",
            "PASS",
            "Email sections appear separated and labeled (co-author emails + corresponding author emails).",
            anchor_idx,
            doc.paragraphs[anchor_idx].text
        ))

    return results


def _validate_ethical_statement_below_protocol(doc, headings, article_type: str) -> List[QCResult]:
    results: List[QCResult] = []
    if article_type == "Review Article":
        return results

    protocol_idx = headings.get("PROTOCOL")
    if protocol_idx is None:
        return results

    next_idx = None
    for i in range(protocol_idx + 1, len(doc.paragraphs)):
        if (doc.paragraphs[i].text or "").strip():
            next_idx = i
            break

    if next_idx is None:
        return results

    txt = (doc.paragraphs[next_idx].text or "").strip()

    if not (ETHICS_PATTERN.search(txt) or _STATEMENT_LABEL_PATTERN.match(txt)):
        highlight_entire_paragraph(doc, next_idx)
        results.append(QCResult(
            "S1.11 Ethical statement placement (below PROTOCOL)",
            "FAIL",
            "Ethical/Ethics statement must appear immediately below the PROTOCOL heading.",
            next_idx,
            txt
        ))
        return results

    if re.match(r"^\s*\d+\s*[\.\)]", txt) or re.match(r"^\s*\d+\s+", txt):
        highlight_entire_paragraph(doc, next_idx)
        results.append(QCResult(
            "S1.11 Ethical statement placement (below PROTOCOL)",
            "FAIL",
            "Ethical/Ethics statement must not be numbered.",
            next_idx,
            txt
        ))
    else:
        results.append(QCResult(
            "S1.11 Ethical statement placement (below PROTOCOL)",
            "PASS",
            "Ethical/Ethics statement placement appears correct.",
            next_idx,
            txt
        ))

    return results


def check_figure_table_legends(doc, headings):
    results = []
    section_heading_idx = headings.get("FIGURE_AND_TABLE_LEGENDS")
    start, end = get_section_span(doc, "FIGURE_AND_TABLE_LEGENDS", headings)
    if start is None:
        results.append(QCResult("S1.12 Figure/Table Legends Format", "FAIL",
                                "Figure and Table Legends section not found.", None, None))
        return results

    block = collect_text(doc, start, end)
    if not block:
        results.append(QCResult("S1.12 Figure/Table Legends Format", "FAIL",
                                "Figure and Table Legends section is empty.", section_heading_idx, None))
        return results

    legend_pattern = re.compile(r"^(Figure|Table)\s+[A-Za-z0-9]+", re.I)
    found_legends = False
    incomplete_legends = []  # Collect just the labels of incomplete entries

    for idx, text in block:
        if legend_pattern.match(text):
            found_legends = True
            is_valid = True

            delim_match = re.match(r"^(Figure|Table)\s+[A-Za-z0-9]+\s*([:\.])?\s*", text, re.I)
            if not delim_match or delim_match.group(2) not in (':', '.'):
                is_valid = False
            else:
                body = text[delim_match.end():].strip()
                period_idx = body.find('.')

                if delim_match.group(2) == '.' and len(body) > 5:
                    pass
                elif period_idx == -1:
                    is_valid = False
                else:
                    title = body[:period_idx].strip()
                    description = body[period_idx + 1:].strip()
                    if not description or safe_word_count(title) > 40:
                        is_valid = False

            if not is_valid:
                # Extract the label (e.g. "Figure 1", "Table 2") for the consolidated message
                label_m = re.match(r"^((?:Figure|Table)\s+[A-Za-z0-9]+)", text, re.I)
                label = label_m.group(1) if label_m else text[:30]
                incomplete_legends.append(label)
                highlight_token(doc, idx, label)

    if not found_legends:
        results.append(QCResult("S1.12 Figure/Table Legends Format", "FAIL",
                                "No Figure or Table labels detected in the section.",
                                section_heading_idx, None))
    elif incomplete_legends:
        # ONE consolidated comment at the section heading — not one per legend
        label_list = ", ".join(incomplete_legends)
        results.append(QCResult(
            "S1.12 Figure/Table Legends Format", "FAIL",
            f"The following legend(s) have an incomplete or incorrect Title/Description: {label_list}. "
            f"Each legend must follow the format: 'Figure/Table N: Bold title. Description.'",
            section_heading_idx,
            label_list,
            anchor_token=incomplete_legends[0]
        ))
    else:
        results.append(QCResult("S1.12 Figure/Table Legends Format", "PASS",
                                "Figure/Table legends format is correct.", block[0][0], block[0][1]))

    return results


def check_authors(doc, article_type: Optional[str] = None):
    results = []
    headings = scan_headings(doc)

    aff_idx = headings.get("AFFILIATIONS")
    if aff_idx is None:
        # FIX: Use paragraph 0 as fallback anchor so these comments are actually placed.
        # Previously anchor=None caused them to be silently dropped from the output doc.
        fallback_anchor = 0
        fallback_preview = doc.paragraphs[0].text if doc.paragraphs else ""
        results.append(QCResult("S1.7 Author full names", "FAIL",
                                "Affiliations section not found.", fallback_anchor, fallback_preview))
        # Still run the email scan — emails may be present/absent regardless of heading structure.
        results.extend(_validate_institutional_email_mapping(doc, headings, [], fallback_anchor))
        results.append(QCResult("S1.10 Corresponding author identified", "FAIL",
                                "Affiliations section not found.", fallback_anchor, fallback_preview))
        return results

    start, end = get_section_span(doc, "AFFILIATIONS", headings)
    block = collect_text(doc, start, end)
    if not block:
        results.append(QCResult("S1.7 Author full names", "FAIL",
                                "No author lines detected.", aff_idx, doc.paragraphs[aff_idx].text))
        return results

    author_idx, author_line = block[0]

    institutional_re = re.compile(
        r"\b(Department|Institute|University|Hospital|Clinic|Center|Centre|School|Laboratory|Division)\b",
        re.I
    )

    # Detect whether AFFILIATIONS was found IMPLICITLY — scan_headings() stored the
    # index of a content line like "\xb9Department of Radiology..." rather than an
    # explicit "AFFILIATIONS" heading.  When implicit, the actual author name line
    # sits BEFORE aff_idx (e.g. "Yijia Sheng\xb9, Tongtong Liu\xb2, Xianhua Wu\xb9*"),
    # not in the section span.  Scan backwards to find it.
    aff_para_text = (doc.paragraphs[aff_idx].text or "").strip() if aff_idx < len(doc.paragraphs) else ""
    affil_is_implicit = bool(institutional_re.search(aff_para_text))

    if affil_is_implicit:
        # Author line is BEFORE the implicit AFFILIATIONS paragraph
        for j in range(aff_idx - 1, max(-1, aff_idx - 15), -1):
            cand_text = (doc.paragraphs[j].text or "").strip()
            if not cand_text:
                continue
            if institutional_re.search(cand_text):
                continue
            if re.match(r"^\s*\d+\s", cand_text):
                continue
            author_idx, author_line = j, cand_text
            break
    elif institutional_re.search(author_line) or re.match(r"^\s*\d+\s", author_line):
        # Explicit AFFILIATIONS heading — scan forward past address lines
        for i in range(1, min(len(block), 10)):
            cand_idx, cand_line = block[i]
            if institutional_re.search(cand_line):
                continue
            if re.match(r"^\s*\d+\s", cand_line):
                continue
            if not re.search(r"[A-Za-z]", cand_line):
                continue
            author_idx, author_line = cand_idx, cand_line
            break

    authors = _parse_authors(author_line)

    bad = []
    for a in authors:
        tokens = [t for t in a.split() if re.search(r"[A-Za-z]", t)]
        if len(tokens) < 2:
            bad.append(a)

    if bad:
        highlight_token(doc, author_idx, bad[0])
        results.append(QCResult("S1.7 Author full names", "FAIL",
                                f"Missing full name: {', '.join(bad)}", author_idx, author_line,
                                anchor_token=bad[0]))
    else:
        results.append(QCResult("S1.7 Author full names", "PASS",
                                f"All authors contain ≥2 tokens. (Detected {len(authors)} authors)",
                                author_idx, author_line))

    # ----------------------------
    # S1.7b Academic degrees on author line
    # Degrees must not appear on the author/affiliations line in any form
    # (dotted, undotted, with or without spaces between letters).
    # We scan the raw author line — this check does NOT run on any other section.
    # ----------------------------
    degree_hits = ACADEMIC_DEGREE_PATTERN.findall(author_line)
    if degree_hits:
        unique_degrees = list(dict.fromkeys(d for d in degree_hits))
        highlight_token(doc, author_idx, unique_degrees[0])
        results.append(QCResult(
            "S1.7b Academic degrees on author line",
            "FAIL",
            f"Remove academic degree(s) from the author line: {', '.join(unique_degrees)}.",
            author_idx,
            author_line,
            anchor_token=unique_degrees[0]
        ))
    else:
        results.append(QCResult(
            "S1.7b Academic degrees on author line",
            "PASS",
            "No academic degrees detected on the author line.",
            author_idx,
            author_line
        ))

    results.extend(_validate_institutional_email_mapping(doc, headings, authors, author_idx))

    has_star = "*" in author_line

    # UNIVERSAL FIX: search labels in all text (includes tables) with whitespace-tolerant pattern
    all_texts = _iter_all_paragraph_texts(doc)
    has_label = any(CORR_LABEL_PATTERN.search(t or "") for t in all_texts)

    if not has_star and not has_label:
        highlight_entire_paragraph(doc, author_idx)
        results.append(QCResult(
            "S1.10 Corresponding author identified",
            "FAIL",
            "Corresponding author marker (*) or correspondence label missing.",
            author_idx,
            author_line
        ))
    else:
        results.append(QCResult(
            "S1.10 Corresponding author identified",
            "PASS",
            "Corresponding author identified correctly.",
            author_idx,
            author_line
        ))

    results.extend(_validate_email_section_separation(doc, headings, authors, author_idx))

    return results


# ==========================================================
# S1.13 INTRODUCTION VALIDATION — Methods Article only
# Rule: 150–1,500 words; at least 2 paragraphs.
# Boundary leak guard fires at >5,000 words (indicates missing downstream heading).
# ==========================================================

def check_introduction(doc, headings, article_type: str) -> List[QCResult]:
    results: List[QCResult] = []
    if article_type != "Methods Article":
        return results

    INTRO_MIN     = 150
    INTRO_MAX     = 1_500
    INTRO_LEAK    = 5_000
    INTRO_MIN_PARA = 2

    start, end = get_section_span(doc, "INTRODUCTION", headings)
    if start is None:
        results.append(QCResult(
            "S1.13 Introduction length (150–1,500 words)", "FAIL",
            "Introduction section not found.", None, None
        ))
        results.append(QCResult(
            "S1.13 Introduction paragraph count (≥2 paragraphs)", "FAIL",
            "Introduction section not found.", None, None
        ))
        return results

    block = collect_text(doc, start, end)
    full  = " ".join(t for _, t in block)
    wc    = safe_word_count(full)
    anchor_idx = block[0][0] if block else None
    preview    = (full[:120] + "...") if len(full) > 120 else full

    # --- Boundary leak guard ---
    if wc > INTRO_LEAK:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.13 Introduction boundary leak", "FAIL",
            f"Introduction exceeds logical limits ({wc} words). "
            f"A subsequent heading may be missing or improperly formatted.",
            anchor_idx, preview
        ))
        return results  # Word count and para checks are unreliable if the section is leaking

    # --- Word count ---
    if wc < INTRO_MIN or wc > INTRO_MAX:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.13 Introduction length (150–1,500 words)", "FAIL",
            f"Introduction is {wc} words (expected 150–1,500).",
            anchor_idx, preview
        ))
    else:
        results.append(QCResult(
            "S1.13 Introduction length (150–1,500 words)", "PASS",
            f"Introduction length OK ({wc} words).",
            anchor_idx, preview
        ))

    # --- Paragraph count ---
    para_count = len(block)
    if para_count < INTRO_MIN_PARA:
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.13 Introduction paragraph count (≥2 paragraphs)", "FAIL",
            f"Introduction must contain at least 2 paragraphs (found {para_count}).",
            anchor_idx, preview
        ))
    else:
        results.append(QCResult(
            "S1.13 Introduction paragraph count (≥2 paragraphs)", "PASS",
            f"Introduction has {para_count} paragraph(s).",
            anchor_idx, preview
        ))

    return results


# ==========================================================
# S1.14 DATA AVAILABILITY LINKS — Original Research Articles only
# Rule: The section body must contain a verifiable URL or DOI pointing
# to a public data repository.
# "Available upon request" variants are NOT acceptable — FAIR data
# principles and most journal policies (including JoVE) require publicly
# deposited data for Original Research.
# ==========================================================

def check_data_availability(doc, headings, article_type: str) -> List[QCResult]:
    results: List[QCResult] = []
    if article_type != "Original Research Article":
        return results

    start, end = get_section_span(doc, "DATA_AVAILABILITY", headings)
    if start is None:
        results.append(QCResult(
            "S1.14 Data Availability links", "FAIL",
            "Data Availability section not found.", None, None
        ))
        return results

    block = collect_text(doc, start, end)
    if not block:
        results.append(QCResult(
            "S1.14 Data Availability links", "FAIL",
            "Data Availability section is empty. Provide a link to the raw data repository.",
            None, None
        ))
        return results

    full_text  = " ".join(t for _, t in block)
    anchor_idx = block[0][0]
    preview    = (full_text[:150] + "...") if len(full_text) > 150 else full_text

    # --- "Upon request" check (takes priority — even if a URL is also present) ---
    upon_match = UPON_REQUEST_PATTERN.search(full_text)
    if upon_match:
        matched_phrase = upon_match.group(0)
        # Find which specific paragraph contains the match for precise anchoring
        match_anchor_idx = anchor_idx
        for pidx, ptxt in block:
            if UPON_REQUEST_PATTERN.search(ptxt):
                match_anchor_idx = pidx
                break
        highlight_token(doc, match_anchor_idx, matched_phrase)
        results.append(QCResult(
            "S1.14 Data Availability links", "FAIL",
            "Data described as 'available upon request'. "
            "Raw data must be deposited in a public repository (e.g., GitHub, Zenodo, NCBI GEO/SRA, "
            "Dryad, Figshare, OSF, Mendeley Data) and a direct link provided.",
            match_anchor_idx, preview,
            anchor_token=matched_phrase
        ))
        return results

    # --- Verifiable link / DOI check ---
    if not DATA_LINK_PATTERN.search(full_text):
        highlight_entire_paragraph(doc, anchor_idx)
        results.append(QCResult(
            "S1.14 Data Availability links", "FAIL",
            "No verifiable repository link or DOI found in the Data Availability section. "
            "Provide a direct URL or DOI to the deposited dataset "
            "(e.g., GitHub, Zenodo, NCBI GEO/SRA, Dryad, Figshare, OSF).",
            anchor_idx, preview
        ))
    else:
        results.append(QCResult(
            "S1.14 Data Availability links", "PASS",
            "Data repository link or DOI detected in Data Availability section.",
            anchor_idx, preview
        ))

    return results


# ==========================================================
# S1.15–16 REVIEW ARTICLE SECTION LENGTHS
# S1.15 Review and Perspectives: 1,000–3,500 words
# S1.16 Conclusions:              100–400 words
# Both have boundary leak guards.
# ==========================================================

def check_review_section_lengths(doc, headings, article_type: str) -> List[QCResult]:
    results: List[QCResult] = []
    if article_type != "Review Article":
        return results

    # Thresholds
    REVIEW_MIN   = 1_000;  REVIEW_MAX   = 3_500;  REVIEW_LEAK  = 8_000
    CONC_MIN     = 100;    CONC_MAX     = 400;    CONC_LEAK    = 2_000

    # ---- Review and Perspectives ----
    start, end = get_section_span(doc, "REVIEW_AND_PERSPECTIVES", headings)
    if start is None:
        results.append(QCResult(
            "S1.15 Review and Perspectives length (1,000–3,500 words)", "FAIL",
            "Review and Perspectives section not found.", None, None
        ))
    else:
        block = collect_text(doc, start, end)
        full  = " ".join(t for _, t in block)
        wc    = safe_word_count(full)
        anchor_idx = block[0][0] if block else None
        preview    = (full[:120] + "...") if len(full) > 120 else full

        if wc > REVIEW_LEAK:
            highlight_entire_paragraph(doc, anchor_idx)
            results.append(QCResult(
                "S1.15 Review and Perspectives boundary leak", "FAIL",
                f"Review and Perspectives exceeds logical limits ({wc} words). "
                f"A subsequent heading may be missing or improperly formatted.",
                anchor_idx, preview
            ))
        elif wc < REVIEW_MIN or wc > REVIEW_MAX:
            highlight_entire_paragraph(doc, anchor_idx)
            results.append(QCResult(
                "S1.15 Review and Perspectives length (1,000–3,500 words)", "FAIL",
                f"Section is {wc} words (expected 1,000–3,500).",
                anchor_idx, preview
            ))
        else:
            results.append(QCResult(
                "S1.15 Review and Perspectives length (1,000–3,500 words)", "PASS",
                f"Section length OK ({wc} words).",
                anchor_idx, preview
            ))

    # ---- Conclusions ----
    start, end = get_section_span(doc, "CONCLUSIONS", headings)
    if start is None:
        results.append(QCResult(
            "S1.16 Conclusions length (100–400 words)", "FAIL",
            "Conclusions section not found.", None, None
        ))
    else:
        block = collect_text(doc, start, end)
        full  = " ".join(t for _, t in block)
        wc    = safe_word_count(full)
        anchor_idx = block[0][0] if block else None
        preview    = (full[:120] + "...") if len(full) > 120 else full

        if wc > CONC_LEAK:
            highlight_entire_paragraph(doc, anchor_idx)
            results.append(QCResult(
                "S1.16 Conclusions boundary leak", "FAIL",
                f"Conclusions section exceeds logical limits ({wc} words). "
                f"A subsequent heading may be missing or improperly formatted.",
                anchor_idx, preview
            ))
        elif wc < CONC_MIN or wc > CONC_MAX:
            highlight_entire_paragraph(doc, anchor_idx)
            results.append(QCResult(
                "S1.16 Conclusions length (100–400 words)", "FAIL",
                f"Conclusions section is {wc} words (expected 100–400).",
                anchor_idx, preview
            ))
        else:
            results.append(QCResult(
                "S1.16 Conclusions length (100–400 words)", "PASS",
                f"Conclusions length OK ({wc} words).",
                anchor_idx, preview
            ))

    return results


# ==========================================================
# MAIN ENTRY
# ==========================================================

def run_structural_checks(doc, root_xml, article_type):
    results = []
    headings = scan_headings(doc)

    results.extend(check_heading_formatting(doc, headings))
    results.extend(check_title(doc))
    results.extend(check_summary(doc, headings))
    results.extend(check_abstract(doc, headings))
    results.extend(check_section_order(doc, article_type))
    results.extend(check_authors(doc, article_type=article_type))
    results.extend(_validate_ethical_statement_below_protocol(doc, headings, article_type))
    results.extend(check_figure_table_legends(doc, headings))

    # Article-type-specific checks
    results.extend(check_introduction(doc, headings, article_type))            # Methods Article
    results.extend(check_data_availability(doc, headings, article_type))       # Original Research
    results.extend(check_review_section_lengths(doc, headings, article_type))  # Review Article

    return results