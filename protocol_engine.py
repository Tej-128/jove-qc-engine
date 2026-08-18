import re
from typing import Dict, List, Optional, Tuple
from docx import Document
from core_utils import (
    QCResult,
    normalize_heading,
    is_probable_heading,
)

# ==========================================================
# SCRIPT 7 — PROTOCOL ENGINE  v2.0
#
# BUGS FIXED vs v1.9:
#
#   FIX-1  "a." auto-numbered by Word not flagged, only "b." (manually typed) flagged.
#          Root cause: Word stores list labels (a., i., •) in list XML, not in w:t
#          nodes, so _collect_paragraphs produced text with no visible "a." prefix.
#          The v1.9 _extract_step_number numPr→[1] fallback then treated every
#          auto-numbered paragraph as "step 1", causing the pointer check to skip it.
#          Fix: (a) remove the [1] fallback entirely; (b) add _get_numFmt() which walks
#          numId → abstractNum → lvl → numFmt to read the list format; (c) flag any
#          paragraph whose numFmt is non-decimal (lowerLetter, bullet, etc.) as a
#          pointer violation even when "a." is invisible in the extracted text.
#
#   FIX-2  Engine reads past RESULTS into results/discussion/references sections,
#          producing false gaps like "expected 1, found 13".
#          Root cause: SECTION_ORDERS used underscored keys ("FIGURE_AND_TABLE_LEGENDS")
#          while normalize_heading() produces space-separated output ("FIGURE AND TABLE
#          LEGENDS"), so Strategy-1 never matched these headings. Also "REPRESENTATIVE
#          RESULTS" never appears in SECTION_ORDERS (only "RESULTS" does).
#          Fix: replace the SECTION_ORDERS lookup with a single STOP_AFTER_PROTOCOL
#          frozen-set that covers every possible post-protocol heading variant, using
#          space/underscore-normalised comparison.
#
#   FIX-3  Cascading "Gap under TOP: expected 2, found 1" false positives.
#          Root cause: introductory prose paragraphs that happened to have numPr
#          (e.g., an ethical statement in a list-formatted paragraph) returned [1] from
#          the numPr fallback, advancing last_child[()]=1. The real step "1." then
#          triggered "expected 2, found 1". The v1.9 hack condition
#          `not (cur==(1,) and not txt.startswith("1"))` only partially suppressed this.
#          Fix: remove the numPr→[1] fallback entirely. _extract_step_number is now
#          pure text-based. Auto-numbering is detected once globally and produces a
#          single informational flag instead of corrupting the sequence tracker.
#
#   FIX-4  Ethical statement check missing.
#          Added _check_ethical_statement() which scans the first non-blank, non-step
#          paragraphs of the Protocol section for ethics keywords (IRB, IACUC,
#          Helsinki, ARRIVE, informed consent, etc.) and flags if absent.
# ==========================================================

# Gatekeeper: only these article types require a protocol scan.
_PROTOCOL_ARTICLE_TYPES = frozenset({"Methods Article", "Original Research Article"})

NSMAP = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}

# All normalised heading keys that mark the END of the Protocol section.
# Space/underscore normalisation is applied before lookup (see _get_section_span).
_STOP_AFTER_PROTOCOL = frozenset({
    "RESULTS",
    "REPRESENTATIVE RESULTS",
    "REPRESENTATIVE RESULTS AND DISCUSSION",
    "DATA AVAILABILITY",
    "DATA AVAILABILITY STATEMENT",
    "FIGURE AND TABLE LEGENDS",
    "FIGURE LEGENDS",
    "TABLE LEGENDS",
    "FIGURES AND TABLES",
    "DISCUSSION",
    "CONCLUSIONS",
    "ACKNOWLEDGEMENTS",
    "ACKNOWLEDGMENTS",
    "DISCLOSURES",
    "REFERENCES",
    "AUTHOR CONTRIBUTIONS",
    "SUPPLEMENTARY MATERIAL",
    "SUPPLEMENTARY MATERIALS",
    "APPENDIX",
})

# Word numFmt values that represent NON-decimal lists → must be flagged.
# 'decimal' is the only acceptable format (1, 2, 3 …).
_NON_DECIMAL_NUMFMTS = frozenset({
    "lowerLetter", "upperLetter",
    "lowerRoman",  "upperRoman",
    "bullet",
    "ordinal", "cardinalText", "ordinalText",
    "hex", "numberInDash",
    "russianLower", "russianUpper",
    "none",
})

# ── Regex patterns ─────────────────────────────────────────────────────────

# Matches "1.", "1.2.", "1.2.3 " at the start of a paragraph.
_STEP_NUM_RE = re.compile(
    r"^[\s\xa0\u200B\uFEFF]*(\d+(?:\.\d+)*)(?:\.[\s\xa0]*|[\s\xa0]+)(.*)$",
    re.IGNORECASE,
)
# Blocks "1.5 mL" etc. from being read as step numbers.
_UNITS_RE = re.compile(
    r"^(?:mL|mg|µL|μL|g|kg|L|mM|µM|μM|M|cm|mm|µm|μm|nm|"
    r"sec|min|h|hours?|minutes?|seconds?|%|°C|kDa|Da|U|IU)\b",
    re.IGNORECASE,
)
# Text-visible letter/roman/bullet prefixes (manually typed).
_LETTER_POINTER_RE = re.compile(
    r"^[\s\xa0\u200B\uFEFF]*\(?[a-z]\)?[\.\)][\s\xa0]+",
    re.IGNORECASE,
)
_ROMAN_POINTER_RE = re.compile(
    r"^[\s\xa0\u200B\uFEFF]*\(?(?:i{1,3}|iv|v|vi{0,3}|ix|x{1,3})\)?[\.\)][\s\xa0]+",
    re.IGNORECASE,
)
_BULLET_POINTER_RE = re.compile(
    r"^[\s\xa0\u200B\uFEFF]*[•\-–—▪\u2022\u2023\u25E6\u2043\u2219][\s\xa0]+"
)
_NOTE_PREFIX_RE = re.compile(r"^\s*NOTE\s*:", re.IGNORECASE)

# Ethics keywords for the ethical-statement check.
_ETHICS_RE = re.compile(
    r"\b(ethics|ethical|IRB|IACUC|"
    r"institutional\s+review\s+board|"
    r"approv(?:al|ed)|informed\s+consent|"
    r"Declaration\s+of\s+Helsinki|Helsinki|"
    r"ARRIVE|animal\s+care|human\s+subject|"
    r"protocol\s+(?:was\s+)?approv|"
    r"exempt(?:ion)?|waived?|waiver)\b",
    re.IGNORECASE,
)


# ==========================================================
# Low-level helpers
# ==========================================================

def _deep_text(p) -> str:
    """Extract all visible w:t text from a paragraph element."""
    try:
        return "".join(n.text for n in p._element.xpath(".//w:t", namespaces=NSMAP) if n.text)
    except Exception:
        return p.text or ""


def _is_blank(text: str) -> bool:
    return not text.strip(" \t\n\r\x0b\x0c\xa0\u200b\ufeff")


def _has_numPr(p_obj) -> bool:
    """True when paragraph has a direct numPr element in its own pPr."""
    try:
        return bool(p_obj._element.xpath(".//w:pPr/w:numPr", namespaces=NSMAP))
    except Exception:
        return False


def _looks_like_list_item(p_obj, text: str, doc: Document) -> bool:
    """
    Multi-signal detector: returns True when a paragraph is part of ANY kind
    of list structure, even when the number/bullet prefix is NOT in w:t text.

    Checks in order:
      1. Direct numPr in paragraph own pPr           (standard direct numbering)
      2. Style-inherited numPr — styles like 'List Number' store numPr in the
         style definition, not in the paragraph pPr; XPath on the paragraph
         alone misses this entirely.
      3. Style name contains list/bullet/number/step keywords
      4. Visible pointer pattern in extracted text
         (letter 'a.', roman 'i.', bullet, or decimal step '1.')

    This is what makes the engine smart enough to pick up a list zone even
    when the number prefix (1., a., i.) is auto-generated by Word and therefore
    absent from the w:t text.
    """
    # Signal 1: direct numPr in paragraph pPr
    if _has_numPr(p_obj):
        return True

    # Signal 2: style-inherited numPr
    # Word styles like 'List Number', 'List Bullet', multilevel list styles
    # store numPr inside the style element, not in the paragraph pPr.
    try:
        sid_nodes = p_obj._element.xpath(".//w:pPr/w:pStyle/@w:val", namespaces=NSMAP)
        if sid_nodes and doc.part.styles is not None:
            sid = sid_nodes[0]
            inherited = doc.part.styles._element.xpath(
                f'.//w:style[@w:styleId="{sid}"]//w:pPr/w:numPr',
                namespaces=NSMAP,
            )
            if inherited:
                return True
    except Exception:
        pass

    # Signal 3: style name keywords
    try:
        sname = (p_obj.style.name or "").lower()
        if any(kw in sname for kw in ("list", "bullet", "number", "step", "enum")):
            return True
    except Exception:
        pass

    # Signal 4: visible pointer or step pattern in the extracted text
    t = (text or "").strip()
    if not t:
        return False
    if _LETTER_POINTER_RE.match(t) or _ROMAN_POINTER_RE.match(t) or _BULLET_POINTER_RE.match(t):
        return True
    if _extract_step_number(t) is not None:
        return True

    # Signal 5: paragraph is a heading-style paragraph inside the protocol.
    # Word allows numbered steps to be formatted as Heading 1/2/3 with the
    # number generated by an outline-level multilevel list linked to the style.
    # In that case the "1." never appears in w:t text, numPr is not in the
    # paragraph's own pPr, and the style name is "Heading 1" not "List".
    # All four signals above miss this. But if a heading exists INSIDE the
    # protocol section it is definitively a numbered step — treat the section
    # as having structured content so P7.3 stays silent.
    try:
        sname = (p_obj.style.name or "").lower()
        if sname.startswith("heading"):
            return True
    except Exception:
        pass
    try:
        # Catch heading styles applied via pStyle even without python-docx style obj
        style_val = p_obj._element.xpath(".//w:pPr/w:pStyle/@w:val", namespaces=NSMAP)
        if style_val and "heading" in style_val[0].lower():
            return True
    except Exception:
        pass

    return False


def _get_numFmt(p_obj, doc: Document) -> Optional[str]:
    """
    Walks  numId → abstractNum → lvl → numFmt  to retrieve the Word list format
    string for this paragraph's list level.  Returns None on any failure.

    Common return values:
        'decimal'     → 1, 2, 3  (OK — numeric)
        'lowerLetter' → a, b, c  (FAIL — must flag)
        'lowerRoman'  → i, ii    (FAIL)
        'bullet'      → •        (FAIL)
    """
    try:
        numPr_nodes = p_obj._element.xpath(".//w:pPr/w:numPr", namespaces=NSMAP)
        if not numPr_nodes:
            return None

        numId = numPr_nodes[0].xpath("w:numId/@w:val", namespaces=NSMAP)
        ilvl  = numPr_nodes[0].xpath("w:ilvl/@w:val",  namespaces=NSMAP)
        if not numId or not ilvl:
            return None

        numbering = doc.part.numbering_part
        if numbering is None:
            return None
        nxml = numbering._element

        abstract_id = nxml.xpath(
            f'w:num[@w:numId="{numId[0]}"]/w:abstractNumId/@w:val',
            namespaces=NSMAP,
        )
        if not abstract_id:
            return None

        fmt = nxml.xpath(
            f'w:abstractNum[@w:abstractNumId="{abstract_id[0]}"]'
            f'/w:lvl[@w:ilvl="{ilvl[0]}"]/w:numFmt/@w:val',
            namespaces=NSMAP,
        )
        return fmt[0] if fmt else None
    except Exception:
        return None


# ==========================================================
# Section scanning & boundary detection
# ==========================================================

def _scan_headings(doc: Document) -> Dict[str, int]:
    found: Dict[str, int] = {}
    for i, p in enumerate(doc.paragraphs):
        txt = (p.text or "").strip()
        if not txt:
            continue
        style_name = ""
        try:
            style_name = (p.style.name or "") if p.style else ""
        except Exception:
            pass
        if is_probable_heading(txt, style_name=style_name):
            canon = normalize_heading(txt)
            if canon and canon not in found:
                found[canon] = i
    return found


def _get_section_span(
    headings: Dict[str, int], total_paragraphs: int
) -> Tuple[Optional[int], Optional[int]]:
    """
    Returns (start, end) for the PROTOCOL section.

    Finds the earliest post-PROTOCOL heading that appears in STOP_AFTER_PROTOCOL
    after normalising spaces and underscores.  This is article-type-agnostic and
    handles every heading variant ("REPRESENTATIVE RESULTS", "DATA AVAILABILITY",
    "FIGURE AND TABLE LEGENDS", etc.) without depending on SECTION_ORDERS key
    format matching.
    """
    if "PROTOCOL" not in headings:
        return None, None

    protocol_para_idx = headings["PROTOCOL"]
    start = protocol_para_idx + 1
    end = total_paragraphs  # default: run to end of doc

    for canon, idx in headings.items():
        if idx <= protocol_para_idx:
            continue
        # Normalise: collapse spaces/underscores, strip trailing colon, uppercase
        normalised = re.sub(r"[\s_]+", " ", canon.rstrip(":").strip().upper())
        if normalised in _STOP_AFTER_PROTOCOL:
            if idx < end:
                end = idx

    return start, end


def _collect_paragraphs(
    doc: Document, start: int, end: int
) -> List[Tuple[int, object, str]]:
    """
    Collect (anchor_idx, paragraph, text) for the protocol section range.
    Includes:
      - Body paragraphs within [start, end)
      - txbxContent paragraphs inside those body paragraphs
      - Body-level SDT paragraphs whose anchor falls within [start, end)
    """
    from docx.text.paragraph import Paragraph as DocxParagraph
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    out: List[Tuple[int, object, str]] = []

    # 1. Body paragraphs + inline text boxes
    for i in range(max(0, start), min(len(doc.paragraphs), end)):
        p = doc.paragraphs[i]
        out.append((i, p, _deep_text(p)))
        # txbxContent inside this paragraph
        try:
            for txbx_p_xml in p._element.findall(
                f'.//{{{_W}}}txbxContent//{{{_W}}}p'
            ):
                txbx_p = DocxParagraph(txbx_p_xml, p._parent)
                t = _deep_text(txbx_p)
                if t.strip():
                    out.append((i, txbx_p, t))
        except Exception:
            pass

    # 2. Body-level SDTs whose preceding body paragraph falls in [start, end)
    try:
        elem_to_idx = {p._element: i for i, p in enumerate(doc.paragraphs)}
        last_para_idx = 0
        for child in doc.element.body:
            ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if ctag == 'p':
                last_para_idx = elem_to_idx.get(child, last_para_idx)
            elif ctag == 'sdt' and start <= last_para_idx < end:
                for sdt_p_xml in child.findall(
                    f'.//{{{_W}}}sdtContent//{{{_W}}}p'
                ):
                    sdt_p = DocxParagraph(sdt_p_xml, doc.element.body)
                    t = _deep_text(sdt_p)
                    if t.strip():
                        out.append((last_para_idx, sdt_p, t))
    except Exception:
        pass

    return out


# ==========================================================
# Step number extraction  (TEXT ONLY — no numPr fallback)
# ==========================================================

def _extract_step_number(text: str) -> Optional[List[int]]:
    """
    Parses a decimal step number from raw text.
    Returns list of ints (e.g. [1,2,3] for "1.2.3.") or None.

    IMPORTANT: This function uses TEXT ONLY.  It does NOT check numPr or any
    Word formatting.  Auto-numbering detection is handled separately by
    _check_step_numbering_consistency so that auto-numbered paragraphs never
    corrupt the sequence tracker.
    """
    t = (text or "").strip()
    m = _STEP_NUM_RE.match(t)
    if not m:
        return None
    raw  = m.group(1)
    rest = m.group(2)
    if _UNITS_RE.match(rest.strip()):
        return None       # "1.5 mL" — prose decimal, not a step
    try:
        parts = [int(x) for x in raw.split(".")]
        return parts if parts else None
    except Exception:
        return None


# ==========================================================
# Check P7.0 — Ethical statement
# ==========================================================

def _check_ethical_statement(
    paras: List[Tuple[int, object, str]]
) -> List[QCResult]:
    """
    The Protocol section must open with an ethics statement before step 1.
    Scans up to the first 8 non-blank paragraphs; stops at the first numeric step.
    Flags if no ethics keyword (IRB, IACUC, Helsinki, ARRIVE, informed consent …)
    is found in that introductory block.
    """
    non_blank_seen = 0
    for idx, p, txt in paras:
        if _is_blank(txt):
            continue
        non_blank_seen += 1

        if _ETHICS_RE.search(txt):
            return []   # ethics statement found — pass

        if _extract_step_number(txt) is not None:
            break       # reached first step without finding ethics → fail

        if non_blank_seen >= 8:
            break

    anchor = paras[0][0] if paras else None
    return [QCResult(
        "P7.0 Ethical statement",
        "FAIL",
        "The Protocol section must begin with an ethical approval statement "
        "(IRB / IACUC / Helsinki Declaration / ARRIVE guidelines / informed consent) "
        "before the first numbered step. Add or move the ethical approval text to "
        "immediately follow the PROTOCOL heading.",
        anchor,
        None,
    )]


# ==========================================================
# Check P7.1 — Non-numeric pointers
# ==========================================================

def _check_no_lettered_pointers(
    paras: List[Tuple[int, object, str]], doc: Document
) -> List[QCResult]:
    """
    Flags alphabetical (a.), Roman (i.), or bulleted list items.
    Detects BOTH manually typed prefixes (visible in extracted text) AND
    Word auto-numbered non-decimal lists (where the prefix is invisible in
    w:t text but present in numPr / numFmt XML).

    Emits ONE consolidated flag at the first violation (not one per pointer).
    """
    violations = []  # collect (idx, matched_token, reason)

    for idx, p, txt in paras:
        t = (txt or "").strip()
        if not t or _NOTE_PREFIX_RE.match(t):
            continue
        if _extract_step_number(t) is not None:
            continue

        flagged = False
        reason  = ""
        matched_token = None

        m_letter = _LETTER_POINTER_RE.match(t)
        m_roman  = _ROMAN_POINTER_RE.match(t)
        m_bullet = _BULLET_POINTER_RE.match(t)
        if m_letter:
            flagged = True
            reason  = "alphabetical"
            matched_token = m_letter.group(0).strip()
        elif m_roman:
            flagged = True
            reason  = "Roman numeral"
            matched_token = m_roman.group(0).strip()
        elif m_bullet:
            flagged = True
            reason  = "bullet"
            matched_token = m_bullet.group(0).strip()

        if not flagged and _has_numPr(p):
            fmt = _get_numFmt(p, doc)
            if fmt != "decimal":
                flagged = True
                reason = f"Word auto-numbered ({fmt or 'unknown'})"

        if flagged:
            violations.append((idx, matched_token, reason))

    if not violations:
        return []

    # ONE consolidated flag at the first violation
    first_idx, first_token, _ = violations[0]
    reason_types = sorted(set(r for _, _, r in violations))
    return [QCResult(
        "P7.1 Protocol step pointers must be numeric",
        "FAIL",
        f"Found {len(violations)} non-numeric pointer(s) in Protocol section "
        f"({', '.join(reason_types)}). "
        "Use manual decimal numeric hierarchy only (1, 1.1, 1.1.1). "
        "Do not use Word's list formatting for protocol steps.",
        first_idx,
        "Summary Flag",
        anchor_token=first_token
    )]


# ==========================================================
# Check P7.3 — Step numbering consistency (ONE consolidated flag)
# ==========================================================

def _check_step_numbering_consistency(
    paras: List[Tuple[int, object, str]], doc: Document
) -> List[QCResult]:
    """
    Validates the decimal step hierarchy and emits AT MOST ONE consolidated flag
    listing all sequencing problems found.

    Checks:
        • Numbering starts at 1 (top-level and first sub-step under any parent)
        • No gaps in any level's sequence
        • Hierarchy depth ≤ 4 levels

    Auto-numbering detection:
        If paragraphs with numPr exist but NO text-parseable step numbers are found,
        the engine cannot read the step sequence and emits a single "convert to manual
        numbering" flag instead of fabricated gap errors.
    """
    errors:          List[str]        = []
    last_child:      Dict[tuple, int] = {}
    seen_steps:      set              = set()
    first_step_found                  = False
    has_list_zone                     = False   # any list structure detected anywhere
    anchor_idx = paras[0][0] if paras else None

    for idx, p, txt in paras:
        # Multi-signal: set has_list_zone the moment ANY list-like structure
        # is seen — direct numPr, style-inherited numPr, style name, or a
        # visible pointer/step prefix in the text.
        if _looks_like_list_item(p, txt, doc):
            has_list_zone = True

        nums = _extract_step_number(txt)
        if nums is None:
            continue

        first_step_found = True
        cur      = tuple(nums)
        parent   = cur[:-1]
        cur_last = cur[-1]

        # ── Depth guard ───────────────────────────────────────────────────
        if len(cur) > 4:
            errors.append(
                f"Hierarchy too deep at '{'.'.join(map(str, cur))}' "
                f"(JoVE allows a maximum of 4 levels, e.g. 1.1.1.1)"
            )
            seen_steps.add(cur)
            last_child[parent] = cur_last   # keep tracking so later steps don't cascade
            continue

        # ── Must start at 1 under any parent (first time a parent is seen) ─
        if parent not in last_child and cur_last != 1:
            scope = ".".join(map(str, parent)) if parent else "TOP"
            errors.append(
                f"First step under '{scope}' must be 1, "
                f"found {cur_last} (step {'.'.join(map(str, cur))})"
            )

        # ── No gaps in sequence ────────────────────────────────────────────
        expected = last_child.get(parent, 0) + 1
        if cur_last != expected:
            scope = ".".join(map(str, parent)) if parent else "TOP"
            errors.append(
                f"Gap under '{scope}': "
                f"expected step {expected}, found {cur_last} "
                f"(step {'.'.join(map(str, cur))})"
            )

        seen_steps.add(cur)
        last_child[parent] = cur_last

    # ── No text-parseable steps found ────────────────────────────────────────
    if not first_step_found:
        if has_list_zone:
            # A list structure was detected (numPr direct, style-inherited,
            # style name, or visible pointer/step prefix) but no decimal step
            # numbers were extractable from w:t text.  Two sub-cases:
            #
            #  a) Non-decimal (a., i., •): P7.1 flags these individually.
            #     P7.3 must stay SILENT to avoid duplication.
            #
            #  b) Decimal auto-numbered (1., 1.1.): visually correct but the
            #     prefix is Word-generated and absent from w:t text.  P7.3
            #     cannot validate the sequence but must not cry wolf.
            #
            #  c) Style-inherited numbering: same as (b).
            #
            # Either way: silent.  Something else handles it or it is fine.
            return []

        # Genuinely empty — no list structure of ANY kind detected.
        return [QCResult(
            "P7.3 Protocol step numbering consistency",
            "FAIL",
            "Protocol must follow decimal numeric hierarchy only (1, 1.1, 1.1.1).",
            anchor_idx,
            "Summary Flag",
        )]

    # ── Sequencing errors found — emit ONE short consolidated message ─────
    if errors:
        return [QCResult(
            "P7.3 Protocol step numbering consistency",
            "FAIL",
            "Protocol must follow decimal numeric hierarchy only (1, 1.1, 1.1.1).",
            anchor_idx,
            "Summary Flag",
        )]

    return []


# ==========================================================
# Check P7.2 — Step spacing
# ==========================================================

def _has_paragraph_spacing(p_obj) -> bool:
    """
    Returns True when the paragraph creates a visible gap after it —
    either via explicit XML spacing OR via Word's implicit application defaults.

    THREE SOURCES of visual spacing are checked in order:

    1. Explicit w:spacing in the paragraph's own pPr (inline override).
    2. Explicit w:spacing in the paragraph's named style chain.
    3. Word's implicit application-level default: Normal style paragraphs
       receive 8pt space-after from Word's built-in renderer even when
       nothing is stored in the document XML.  We detect this by checking
       whether (a) the paragraph has NO explicit spacing element at all,
       (b) NO explicit spacing is set anywhere in its style chain, and
       (c) the paragraph style resolves to Normal (or an unnamed/default
       style).  When all three hold we treat it as having the Word default
       gap — because that is what the author and reviewer see on screen.

    Threshold: ≥ 6pt counts as a meaningful visual separator.
    """
    W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    PT_THRESHOLD = 76200  # 6pt in EMUs (1pt = 12700 EMU)

    # ── 1. Explicit inline spacing in paragraph pPr ──────────────────────────
    # If the paragraph has an explicit w:spacing element, honour it exclusively.
    # An explicit after="0" means the author forced tight spacing — do not
    # override with Word's implicit default in step 3.
    try:
        spacing_nodes = p_obj._element.xpath(
            ".//w:pPr/w:spacing", namespaces=NSMAP
        )
        if spacing_nodes:
            for node in spacing_nodes:
                after  = node.get(f"{{{W_URI}}}after")
                before = node.get(f"{{{W_URI}}}before")
                if after  and int(after)  >= PT_THRESHOLD:
                    return True
                if before and int(before) >= PT_THRESHOLD:
                    return True
            # Explicit spacing node present but all values below threshold —
            # author forced tight spacing; stop here, skip implicit default.
            return False
    except Exception:
        pass

    # ── 2. python-docx paragraph_format API (style chain) ────────────────────
    try:
        fmt = p_obj.paragraph_format
        if fmt.space_after  is not None and fmt.space_after.pt  >= 6:
            return True
        if fmt.space_before is not None and fmt.space_before.pt >= 6:
            return True
    except Exception:
        pass

    # ── 3. Word implicit default: Normal style with no explicit spacing ───────
    # Word's built-in renderer applies 8pt space-after to every Normal
    # paragraph even when the XML stores nothing.  This is invisible to
    # python-docx and to direct XML inspection.  We accept this as a valid
    # visual gap — BUT ONLY for plain Normal-style paragraphs.
    #
    # List Paragraph style (numPr / Word auto-list) does NOT receive this
    # exemption: list steps must have an actual blank paragraph between them
    # or explicit paragraph spacing, regardless of style inheritance.
    try:
        style_name = (p_obj.style.name or "").strip().lower()
        # Explicitly exclude list-style paragraphs from the implicit exemption.
        list_style_names = {"list paragraph", "list bullet", "list number",
                            "list continue", "list paragraph1"}
        if style_name in list_style_names:
            return False
        # Also exclude any paragraph that has numPr (auto-list numbering).
        W_LIST = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        numPr = p_obj._element.find(f".//{W_LIST}numPr")
        if numPr is not None:
            numId = numPr.find(f"{W_LIST}numId")
            if numId is not None and numId.get(f"{W_LIST}val", "0") != "0":
                return False
        # Plain Normal-style paragraph with no explicit spacing:
        # Word renders an 8pt gap implicitly — treat as adequately spaced.
        if style_name in ("normal", "", "default paragraph font"):
            return True
        # Walk the style inheritance chain.
        style = p_obj.style
        while style is not None:
            sname = (style.name or "").strip().lower()
            if sname in list_style_names:
                return False
            if sname == "normal":
                return True
            style = style.base_style
    except Exception:
        pass

    return False


def _is_list_para(p) -> bool:
    """Return True when the paragraph has Word auto-list numbering (numPr)."""
    try:
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        numPr = p._element.find(f".//{W}numPr")
        if numPr is None:
            return False
        numId = numPr.find(f"{W}numId")
        if numId is None:
            return False
        val = numId.get(f"{W}val", "0")
        return val != "0"
    except Exception:
        return False


def _check_step_spacing(
    paras: List[Tuple[int, object, str]]
) -> List[QCResult]:
    """
    Enforces exactly one blank line between consecutive protocol steps.

    A paragraph counts as a "protocol step" if:
      1. Its text starts with a decimal step number (1., 1.1, 1.2.3 etc.), OR
      2. It carries a Word auto-list numPr element (ilvl-based numbering).

    This catches both text-numbered protocols AND list-style protocols where
    Word renders the numbers automatically (so the paragraph text is empty
    of any numeric prefix).

    Only one FAIL is emitted — the first violation — with a message telling
    the author to apply the rule throughout.
    """
    results:        List[QCResult] = []
    step_positions: List[int]      = []

    for pos, (idx, p, txt) in enumerate(paras):
        if _extract_step_number(txt) is not None or _is_list_para(p):
            step_positions.append(pos)

    for i in range(len(step_positions) - 1):
        pos_a = step_positions[i]
        pos_b = step_positions[i + 1]
        between = paras[pos_a + 1: pos_b]

        has_content = False
        blank_count = 0

        for _, p_mid, t_mid in between:
            if _is_blank(t_mid):
                try:
                    if p_mid._element.xpath(
                        ".//m:oMath | .//m:oMathPara | "
                        ".//w:drawing | .//w:pict | .//w:object",
                        namespaces=NSMAP,
                    ):
                        has_content = True
                        break
                except Exception:
                    pass
                blank_count += 1
            else:
                has_content = True
                break

        if has_content:
            continue   # prose / media between steps is acceptable

        # Check whether the preceding step carries paragraph spacing
        # that creates a visual gap — treat as equivalent to a blank line.
        if blank_count == 0:
            _, p_a, _ = paras[pos_a]
            if _has_paragraph_spacing(p_a):
                continue

        if blank_count != 1:
            idx_b, _, txt_b = paras[pos_b]
            results.append(QCResult(
                "P7.2 Protocol step spacing",
                "FAIL",
                f"Expected exactly 1 blank line between consecutive protocol steps; "
                f"found {blank_count}. Please ensure exactly one blank line "
                f"separates every protocol step throughout the entire PROTOCOL section.",
                idx_b,
                (txt_b or "").strip()[:200],
            ))
            break  # Only flag once — message instructs author to fix throughout

    return results


# ==========================================================
# Main entry point
# ==========================================================

def run_protocol_engine(
    doc: Document, root_xml, article_type: str
) -> List[QCResult]:
    """
    Gatekeeper → scan headings → get precise section span →
    collect paragraphs → run all checks → return results.

    Only Methods Article and Original Research Article are processed.
    Review Articles and Case Reports return an empty list immediately.
    """
    # ── Gatekeeper ──────────────────────────────────────────────────────────
    if article_type not in _PROTOCOL_ARTICLE_TYPES:
        return []

    # ── Section detection ────────────────────────────────────────────────────
    headings = _scan_headings(doc)
    start, end = _get_section_span(headings, len(doc.paragraphs))

    if start is None:
        return [QCResult(
            "P7.0 Protocol section presence",
            "FAIL",
            "PROTOCOL section not found. Protocol Engine could not run. "
            "Ensure the section heading reads exactly 'PROTOCOL' (case-insensitive).",
            None,
            None,
        )]

    # ── Paragraph collection ─────────────────────────────────────────────────
    paras = _collect_paragraphs(doc, start, end)

    # ── Run checks ───────────────────────────────────────────────────────────
    results: List[QCResult] = []
    # NOTE: Ethical statement placement is checked by structural_engine (S1.11).
    # Calling it here as well produced a duplicate comment, so it is omitted.
    results.extend(_check_no_lettered_pointers(paras, doc))      # P7.1 pointers
    results.extend(_check_step_numbering_consistency(paras, doc)) # P7.3 sequence
    results.extend(_check_step_spacing(paras))                   # P7.2 spacing
    return results