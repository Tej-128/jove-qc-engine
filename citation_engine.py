import re
from typing import List
from docx import Document
from docx.text.run import Run
from core_utils import QCResult, normalize_heading, is_probable_heading, highlight_entire_paragraph, highlight_token, is_references_kill_switch, normalize_ws, W_NS, NSMAP

# =========================================================
# SCRIPT 4 — CITATION ENGINE — FAILURES ONLY
#
# Locked behavior from roadmap:
#   1) Abstract contains NO citations
#   2) Superscript numeric citations only (flag bracket/parentheses/inline styles)
#   3) Citation range format uses EN DASH (1–3) (no hyphen-minus)
#   4) No spaces allowed in citation clusters (e.g. "1, 2" -> FAIL)
#   5) Citation ↔ reference alignment (cited numbers must exist in reference list)
#   6) Deduplicate per paragraph
#   7) Deep XML Extraction: Detect citations inside text boxes AND Content Controls (EndNote/Mendeley)
#   8) Citations before punctuation: Contextual messaging
#
# NOTE:
#   Citation sequential numbering was intentionally removed per project decision.
#   All updates below are additive hardening for extraction / parsing only.
# =========================================================

_HARD_WS = "\u00A0\u2009\u202F\u200B\u2060\ufeff"


def _normalize_ws(s: str) -> str:
    # Delegates to the centralised version in core_utils (M1 fix).
    return normalize_ws(s)


def _fail_and_dedup(doc: Document, results: list, seen_per_para: dict, check: str, message: str, para_index_str: str, anchor_token: str = None, occurrence_key=None):
    # occurrence_key: when provided, differentiates multiple occurrences of the
    # same check+message in the same paragraph (e.g., two identical citation
    # clusters at different positions). Without it, only the first fires.
    key = (para_index_str, check, message, occurrence_key)
    if key in seen_per_para:
        return
    seen_per_para[key] = True

    base_idx = int(para_index_str.split(".")[0]) if isinstance(para_index_str, str) else para_index_str

    if anchor_token:
        highlight_token(doc, base_idx, anchor_token)
    else:
        highlight_entire_paragraph(doc, base_idx)

    results.append(QCResult(
        check=check,
        status="FAIL",
        message=message,
        anchor_para_index=base_idx,
        anchor_token=anchor_token
    ))


_UNICODE_SUP_DIGITS = frozenset('⁰¹²³⁴⁵⁶⁷⁸⁹')
_SUP_HYPHEN_CHARS   = frozenset(['-', '–', '−'])


def _flag_unicode_sup_range_citations(paragraph, doc_idx_str, doc, results, seen_per_para):
    """
    Detect Pattern A citation ranges missed by the char-stream detector.

    Pattern A: normal run ending with Unicode superscript digits (e.g. '¹')
               + superscript run containing only a hyphen/dash
               + normal run starting with Unicode superscript digits (e.g. '⁵')
    Example in XML: run('...importance¹', normal) + run('-', superscript) + run('⁵. Ureteroscopy...', normal)

    The existing char-stream detector starts clusters only on positions where
    is_sup=True AND char.isdigit(). Unicode characters like ¹ sit in NORMAL runs
    (is_sup=False) so the stream never starts a cluster there. This function
    handles that gap without touching any existing detection logic.
    """
    runs = _get_deep_runs(paragraph)

    for j in range(1, len(runs) - 1):
        r_mid = runs[j]
        # Middle run must be superscript
        if not _is_run_superscript_xml(r_mid):
            continue
        # Middle run must contain only a hyphen/dash character
        mid_text = (r_mid.text or '').strip()
        if mid_text not in _SUP_HYPHEN_CHARS:
            continue

        # Previous run (normal) must end with Unicode superscript digit(s)
        prev_text = runs[j - 1].text or ''
        if not prev_text or prev_text[-1] not in _UNICODE_SUP_DIGITS:
            continue

        # Next run (normal) must start with Unicode superscript digit(s)
        next_text = runs[j + 1].text or ''
        if not next_text or next_text[0] not in _UNICODE_SUP_DIGITS:
            continue

        # Extract trailing unicode superscript digits from previous run
        a_chars = ''
        for ch in reversed(prev_text):
            if ch in _UNICODE_SUP_DIGITS:
                a_chars = ch + a_chars
            else:
                break

        # Extract leading unicode superscript digits from next run
        b_chars = ''
        for ch in next_text:
            if ch in _UNICODE_SUP_DIGITS:
                b_chars += ch
            else:
                break

        if not a_chars or not b_chars:
            continue

        anchor    = a_chars + mid_text + b_chars   # e.g. '¹-⁵'
        corrected = a_chars + '–'  + b_chars        # e.g. '¹–⁵'

        _fail_and_dedup(
            doc, results, seen_per_para,
            f"Citation range format ({corrected})",
            f"Citation range '{anchor}' uses a hyphen. "
            f"Replace '-' with an en dash '\u2013' \u2192 '{corrected}'.",
            doc_idx_str,
            anchor_token=anchor
        )


def _to_sup(text: str) -> str:
    trans = str.maketrans("0123456789-–", "⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁻")
    return text.translate(trans)


# =========================================================
# XML Helpers for Text Boxes, SDTs, & Namespaces
# =========================================================

def qn(tag):
    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    if ":" in tag:
        prefix, local = tag.split(":", 1)
        if prefix == "w":
            return f"{{{ns}}}{local}"
    return tag


def _get_all_paragraphs_including_textboxes(doc):
    """
    Returns list of (index_str, paragraph) for all processable paragraphs:
      - Body paragraphs
      - txbxContent paragraphs inside body paragraphs
      - Body-level SDT paragraphs (direct w:sdt children of w:body)

    index_str uses the parent/anchor body paragraph index as an integer prefix
    so all anchoring and deduplication remains consistent.
    """
    from docx.text.paragraph import Paragraph
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    paragraphs_with_index = []

    # 1. Body paragraphs
    for i, p in enumerate(doc.paragraphs):
        paragraphs_with_index.append((str(i), p))

    # 2. txbxContent paragraphs inside body paragraphs
    for i, p in enumerate(doc.paragraphs):
        txbx_elements = p._element.findall(
            f'.//{{{_W}}}txbxContent//{{{_W}}}p'
        )
        for t_idx, txbx_p_xml in enumerate(txbx_elements):
            txbx_p = Paragraph(txbx_p_xml, p._parent)
            paragraphs_with_index.append((f"{i}.txbx.{t_idx}", txbx_p))

    # 3. Body-level SDT paragraphs (e.g. abstract in a content control)
    try:
        elem_to_idx = {p._element: i for i, p in enumerate(doc.paragraphs)}
        last_para_idx = 0
        for child in doc.element.body:
            ctag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if ctag == 'p':
                last_para_idx = elem_to_idx.get(child, last_para_idx)
            elif ctag == 'sdt':
                sdt_ps = child.findall(f'.//{{{_W}}}sdtContent//{{{_W}}}p')
                for s_idx, sdt_p_xml in enumerate(sdt_ps):
                    sdt_p = Paragraph(sdt_p_xml, doc.element.body)
                    paragraphs_with_index.append(
                        (f"{last_para_idx}.sdt.{s_idx}", sdt_p)
                    )
    except Exception:
        pass

    return paragraphs_with_index


def _get_deep_runs(paragraph) -> List[Run]:
    runs = []
    if hasattr(paragraph, '_element'):
        for r_node in paragraph._element.xpath('.//w:r'):
            if r_node.xpath('.//w:t'):
                runs.append(Run(r_node, paragraph))
    else:
        runs = getattr(paragraph, "runs", [])
    return runs


def _is_run_superscript_xml(run):
    try:
        if run.font.superscript:
            return True
    except Exception:
        pass

    try:
        r = run._r
        rPr = getattr(r, 'rPr', None)
        if rPr is not None:
            verts = rPr.xpath('.//w:vertAlign/@w:val')
            if verts and verts[0] == "superscript":
                return True
    except Exception:
        pass

    return False


# =========================================================
# Ignore zones + section detection
# =========================================================

def _find_references_start(paragraphs):
    for i, p in enumerate(paragraphs):
        t = (p.text or "").strip()
        if is_references_kill_switch(t):
            return i
    return None


def _find_content_start(paragraphs):
    targets = {
        "SUMMARY", "ABSTRACT", "INTRODUCTION", "PROTOCOL", "METHODS", "RESULTS",
        "DISCUSSION", "ACKNOWLEDGEMENTS", "ACKNOWLEDGMENTS", "DISCLOSURES"
    }
    for i, p in enumerate(paragraphs):
        t = (p.text or "").strip()
        if not t:
            continue
        if normalize_heading(t).rstrip(":") in targets:
            return i
    return 0


def _find_abstract_span(paragraphs, references_start_idx):
    start = None
    end = None

    for i, p in enumerate(paragraphs):
        if references_start_idx is not None and i >= references_start_idx:
            break
        t = (p.text or "").strip()
        if normalize_heading(t).rstrip(":") == "ABSTRACT":
            start = i + 1
            break

    if start is None:
        return None, None

    for j in range(start, len(paragraphs)):
        if references_start_idx is not None and j >= references_start_idx:
            end = j - 1
            break
        if is_probable_heading((paragraphs[j].text or "").strip()):
            end = j - 1
            break

    if end is None:
        end = (references_start_idx - 1) if references_start_idx is not None else len(paragraphs) - 1

    return start, end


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
# Reference number extraction (for alignment)
# =========================================================

_REF_LINE_RE = re.compile(r"^\s*(?:\[|\()?\s*(\d+)\s*(?:\]|\)|\.)?\s*\S")


def _extract_sdt_paragraph_texts_after(doc, references_start_idx):
    body = doc.element.body
    body_children = list(body)

    para_counter = 0
    refs_body_idx = None

    for child_idx, child in enumerate(body_children):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == "p":
            if para_counter == references_start_idx:
                refs_body_idx = child_idx
                break
            para_counter += 1
        elif tag == "sdt":
            inner_count = len(child.findall(".//{%s}p" % W_NS))
            if para_counter + inner_count > references_start_idx:
                refs_body_idx = child_idx
                break
            para_counter += inner_count

    if refs_body_idx is None:
        return []

    texts = []
    for child_idx in range(refs_body_idx + 1, len(body_children)):
        child = body_children[child_idx]
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag != "sdt":
            continue
        for p_el in child.findall(".//{%s}p" % W_NS):
            parts = [t_el.text for t_el in p_el.findall(".//{%s}t" % W_NS) if t_el.text]
            text = "".join(parts).strip()
            if text:
                texts.append(text)
    return texts


def _extract_reference_numbers(paragraphs, references_start_idx, doc=None):
    if references_start_idx is None:
        return set()

    nums = set()

    for i in range(references_start_idx + 1, len(paragraphs)):
        t = (paragraphs[i].text or "").strip()
        if not t:
            continue
        m = _REF_LINE_RE.match(t)
        if m:
            try:
                n = int(m.group(1))
                if n > 0:
                    nums.add(n)
            except Exception:
                pass

    if doc is not None:
        for t in _extract_sdt_paragraph_texts_after(doc, references_start_idx):
            m = _REF_LINE_RE.match(t)
            if m:
                try:
                    n = int(m.group(1))
                    if n > 0:
                        nums.add(n)
                except Exception:
                    pass

    return nums


# =========================================================
# Rule: Non-superscript citation styles
# =========================================================
#
# Strategy: only flag bracketed inline citations at sentence boundaries.
# Mid-sentence occurrences (e.g. "(n=1, 2 groups)", "(Figure 1, 2)") are
# intentionally skipped to avoid false positives — it is impossible to
# reliably distinguish a mid-sentence citation from a normal numeric
# parenthetical without sentence-level NLP.
#
# Covered bracket styles: ()  []  {}
#
# Three high-confidence positions are checked:
#
#   (A) After terminal punctuation anywhere in the paragraph
#           "gamma waves.(1)"       "Needed in Reality.(12, 13)"
#       Abbreviation periods are explicitly excluded so that "Fig.(1)",
#       "cf.(2)", "et al.(3)" etc. do NOT fire.
#
#   (B) At the very end of the paragraph (trailing punctuation optional)
#           "…in reality(12,13)"    "…in reality(12,13)."
#
#   (C) At the very start of the paragraph
#           "(1,2) Introduction states…"   "[3] The study…"

_CIT_INNER_PAT = r"\s*\d+(?:\s*[,\u2013\-]\s*\d+)*\s*"
_ANY_OPEN_BR   = r"[\(\[\{]"
_ANY_CLOSE_BR  = r"[\)\]\}]"
_BRAK_CIT_PAT  = rf"(?:{_ANY_OPEN_BR}){_CIT_INNER_PAT}(?:{_ANY_CLOSE_BR})"

# (A) Citation immediately following terminal punctuation
_INLINE_AFTER_PUNCT_RE = re.compile(rf"[.!?;:]\s*({_BRAK_CIT_PAT})")

# (B) Citation at the very end of the paragraph (optional trailing punctuation)
_INLINE_AT_END_RE = re.compile(rf"({_BRAK_CIT_PAT})\s*[.!?;:]?\s*$")

# (C) Citation at the very start of the paragraph
_INLINE_AT_START_RE = re.compile(rf"^\s*({_BRAK_CIT_PAT})")

# Words that produce a period which is NOT a sentence-ending period.
# Applied only for '.' matches in rule (A); '!', '?', ';', ':' are never
# abbreviation characters so they are always treated as sentence boundaries.
# 1–2 letter words are unconditionally treated as abbreviations (single
# letters, "al", "et", "vs", "cf", "no", "dr", "mr", "ms", etc.).
_KNOWN_ABBREVS = frozenset({
    "fig", "figs", "ref", "refs", "eq", "eqs",
    "tab", "sec", "sect", "supp", "suppl",
    "vol", "nos", "dept", "approx", "prof",
    "assoc", "est", "viz", "incl", "excl",
    "resp", "pers", "comm", "unpub",
})

_WORD_BEFORE_DOT_RE = re.compile(r"([A-Za-z]+)\s*$")


def _is_abbrev_period(text: str, dot_pos: int) -> bool:
    """
    Return True when the '.' at *dot_pos* is an abbreviation period rather
    than a genuine sentence-ending period.

    Heuristics (in order):
      1. The word immediately before the dot is 1–2 letters  →  abbreviation
         (catches: a., i., e., al., et., vs., cf., no., dr., mr., ms. …)
      2. The word (case-insensitive) is in _KNOWN_ABBREVS            →  abbreviation
         (catches: Fig., Figs., Ref., Eq., Tab., Supp., Vol. …)
      3. Otherwise                                                    →  sentence end
    """
    m = _WORD_BEFORE_DOT_RE.search(text[:dot_pos])
    if not m:
        return False
    word = m.group(1)
    if len(word) <= 2:
        return True
    if word.lower() in _KNOWN_ABBREVS:
        return True
    return False


def _rule_non_superscript_citation_styles(doc, results, seen_per_para, para_idx_str, text):
    """
    Flag inline (non-superscript) bracket citations only when found at
    sentence boundaries.  Mid-sentence numeric parentheticals are skipped
    to reduce false positives.
    """
    flagged_spans: set = set()

    def _try_flag(anchor: str, span: tuple) -> None:
        # Deduplicate by character span so the same citation isn't reported
        # twice when patterns (A) and (B) both match the same end-of-sentence
        # occurrence (e.g. "waves.(1)" triggers both after-punct and at-end).
        if span in flagged_spans:
            return
        flagged_spans.add(span)

        anchor_stripped = anchor.strip()
        if "[" in anchor_stripped:
            bracket_kind = "bracket-style"
            example = "[1]"
        elif "(" in anchor_stripped:
            bracket_kind = "parenthetical"
            example = "(1)"
        else:
            bracket_kind = "brace-style"
            example = "{1}"

        _fail_and_dedup(
            doc, results, seen_per_para,
            "Superscript numeric citations only",
            f"Found {bracket_kind} citation '{anchor_stripped}' at a sentence boundary "
            f"(e.g., {example}). Use superscript numeric citations only.",
            para_idx_str,
            anchor_token=anchor_stripped
        )

    # (A) After terminal punctuation — catches "waves.(1)" and "reality.(12,13)".
    #     For '.' specifically, skip if the word before the dot is an abbreviation.
    for m in _INLINE_AFTER_PUNCT_RE.finditer(text):
        if text[m.start()] == "." and _is_abbrev_period(text, m.start()):
            continue
        _try_flag(m.group(1), m.span(1))

    # (B) At end of paragraph — catches "…in reality(12,13)" / "…reality(12,13)."
    #     Two suppression guards to avoid false positives:
    #     Guard 1: bracket preceded by "to" or "from" — numeric range expression.
    #     Guard 2: same word precedes an earlier bracket in the paragraph —
    #              parallel qualifier pattern e.g. "Grade (1) tumours ... grade (3)."
    m = _INLINE_AT_END_RE.search(text)
    if m:
        before_bracket = text[:m.start(1)].rstrip()
        last_word_m = re.search(r"\b(\w+)\s*$", before_bracket)
        last_word = last_word_m.group(1).lower() if last_word_m else ""
        if last_word in ("to", "from"):
            pass  # Guard 1: numeric range expression
        elif last_word and re.search(
            rf"(?i)\b{re.escape(last_word)}\s*[\(\[\{{]",
            before_bracket
        ):
            pass  # Guard 2: parallel qualifier pattern
        else:
            _try_flag(m.group(1), m.span(1))

    # (C) At start of paragraph — catches "(1,2) Introduction states…"
    m = _INLINE_AT_START_RE.match(text)
    if m:
        _try_flag(m.group(1), m.span(1))


# =========================================================
# Citation cluster parsing / stabilization
# =========================================================

_RANGE_RE = re.compile(r"(\d+)\s*[\u2013\-]\s*(\d+)")
_WS_ONLY_RE = re.compile(rf"^[\s{_HARD_WS}]+$")
_CONNECTOR_RE = re.compile(rf"^[\s{_HARD_WS},\u2013\-]+$")


def _parse_citation_cluster(raw):
    norm_raw = _normalize_ws(raw)
    s = norm_raw.strip()

    has_hyphen_minus = "-" in s
    has_spaces_in_cluster = bool(re.search(r",\s+", s))
    has_missing_comma = False
    has_non_numeric_token = False
    bad_range = False
    was_split_digit_artifact = False

    if not s:
        return {
            "raw_cluster": norm_raw,
            "numbers_in_order": [],
            "unique_numbers": set(),
            "has_hyphen_minus": False,
            "has_spaces_in_cluster": False,
            "has_missing_comma": False,
            "bad_range": False,
            "has_duplicates": False,
            "has_non_numeric_token": False,
            "was_split_digit_artifact": False,
        }

    # Detect whitespace-separated multi-citation patterns like "6 7" or "10 11"
    # Protect split-digit artifacts: "3 0" is really "30" not two citations.
    if re.fullmatch(r"\d+(?:\s+\d+)+", s):
        ws_tokens = s.split()
        if "0" in ws_tokens and len(ws_tokens) >= 2:
            s = "".join(ws_tokens)
            norm_raw = s
            was_split_digit_artifact = True
        else:
            has_missing_comma = True

    if not re.fullmatch(r"[0-9,\u2013\-\s]+", s):
        has_non_numeric_token = True

    parts = [p.strip() for p in s.split(",") if p.strip()]
    numbers_in_order = []

    for part in parts:
        compact = part.replace(" ", "")
        m = _RANGE_RE.fullmatch(compact)
        if m:
            a = int(m.group(1))
            b = int(m.group(2))
            if a == 0 or b == 0:
                continue
            if a >= b:
                bad_range = True
            else:
                numbers_in_order.extend(list(range(a, b + 1)))
        else:
            if re.fullmatch(r"\d+", compact):
                n = int(compact)
                if n > 0:
                    numbers_in_order.append(n)
            else:
                salvage = [int(x) for x in re.findall(r"\d+", compact) if int(x) > 0]
                if salvage:
                    numbers_in_order.extend(salvage)
                    has_non_numeric_token = True
                else:
                    has_non_numeric_token = True

    unique_numbers = set(numbers_in_order)
    has_duplicates = len(unique_numbers) != len(numbers_in_order)

    return {
        "raw_cluster": norm_raw,
        "numbers_in_order": numbers_in_order,
        "unique_numbers": unique_numbers,
        "has_hyphen_minus": has_hyphen_minus,
        "has_spaces_in_cluster": has_spaces_in_cluster,
        "has_missing_comma": has_missing_comma,
        "bad_range": bad_range,
        "has_duplicates": has_duplicates,
        "has_non_numeric_token": has_non_numeric_token,
        "was_split_digit_artifact": was_split_digit_artifact,
    }


def _build_char_stream(paragraph):
    runs = _get_deep_runs(paragraph)
    full_text = ""
    is_sup_array = []

    for r in runs:
        t = r.text or ""
        if t:
            sup = _is_run_superscript_xml(r)
            full_text += t
            is_sup_array.extend([sup] * len(t))

    return full_text, is_sup_array


def _is_math_exponent_context(full_text, is_sup_array, start_idx):
    prev_char = full_text[start_idx - 1] if start_idx > 0 else ""
    prev_is_sup = is_sup_array[start_idx - 1] if start_idx > 0 else False
    preceding_text = full_text[max(0, start_idx - 8):start_idx]

    if prev_is_sup and prev_char in "+-−=xX×":
        return True

    # Guard genuine scientific units — two tiers:
    #
    # Tier 1 — multi-character units: safe to match anywhere because they are
    #   specific enough not to appear as word-endings.
    #
    # Tier 2 — single-character units (m, g, L, s, K, A, V, W, J, N, F):
    #   Use (?<![A-Za-z]) lookbehind so they only match when NOT the tail of a
    #   word.  Examples:
    #     "5 m²"   → preceding ends in " m"  → 'm' NOT preceded by letter → MATCH (exponent) ✓
    #     "5m²"    → preceding ends in "5m"  → 'm' NOT preceded by letter → MATCH (exponent) ✓
    #     "Therapy²"→ preceding ends in "py" → 'y' IS preceded by 'p'     → NO match → citation flagged ✓
    #     "being²" → preceding ends in "ng"  → 'g' IS preceded by 'n'     → NO match → citation flagged ✓
    # (?<![A-Za-z]) applied to the WHOLE unit group — ensures no unit (even
    # multi-char like 'ng') matches when it is the tail of an ordinary word
    # (e.g. "being" ends in "ng" but 'n' precedes 'g' so lookbehind blocks it;
    #  standalone "5 ng" has ' ' before 'n' so it matches correctly).
    ALL_UNITS = (
        r"10|km|cm|mm|µm|um|nm|kg|mg|µg|ng|pg|mL|µL|uL|nL|"
        r"mmol|µmol|nmol|pmol|kDa|kPa|MPa|MHz|GHz|kHz|mol|"
        r"bp|kb|Mb|Hz|Pa|Da|kJ|MJ|kW|MW|min|rpm|°C|°F|"
        r"[mgLsKAVWJNF]"
    )
    if re.search(
        rf"(?<![A-Za-z])(?:{ALL_UNITS})\s*[-−]?\s*$",
        preceding_text
    ):
        return True

    return False


def _extract_primitive_superscript_clusters_from_stream(full_text, is_sup_array):
    provisional = []
    i = 0

    while i < len(full_text):
        if is_sup_array[i] and full_text[i].isdigit():
            start_idx = i

            if _is_math_exponent_context(full_text, is_sup_array, start_idx):
                i += 1
                continue

            end_idx = i
            while end_idx < len(full_text):
                char = full_text[end_idx]
                sup = is_sup_array[end_idx]

                if sup and (char.isdigit() or char in ",-– \t" or char in _HARD_WS):
                    end_idx += 1
                    continue

                if not sup and (char in ",-– \t" or char in _HARD_WS):
                    lookahead = end_idx + 1
                    while lookahead < len(full_text) and (full_text[lookahead] in " \t" or full_text[lookahead] in _HARD_WS):
                        lookahead += 1
                    if lookahead < len(full_text) and full_text[lookahead].isdigit():
                        end_idx += 1
                        continue

                break

            raw_cluster = full_text[start_idx:end_idx]
            next_char = full_text[end_idx] if end_idx < len(full_text) else ""

            if next_char.isalpha() and re.fullmatch(r"\d+", raw_cluster.strip()):
                i = end_idx
                continue

            provisional.append({
                "start_idx": start_idx,
                "end_idx": end_idx,
                "raw_cluster": raw_cluster,
            })
            i = end_idx
        else:
            i += 1

    return provisional


def _merge_provisional_clusters(full_text, provisional):
    if not provisional:
        return []

    merged = []
    current = dict(provisional[0])

    for nxt in provisional[1:]:
        gap = full_text[current["end_idx"]:nxt["start_idx"]]
        gap_norm = _normalize_ws(gap)
        curr_raw_stripped = _normalize_ws(current["raw_cluster"]).strip()
        next_raw_stripped = _normalize_ws(nxt["raw_cluster"]).strip()

        merge = False
        joiner = gap

        if gap == "":
            merge = True
            joiner = ""
        elif _WS_ONLY_RE.fullmatch(gap):
            merge = True
            joiner = " "
        elif re.fullmatch(rf"[\s{_HARD_WS}]*,[\s{_HARD_WS}]*", gap):
            merge = True
            joiner = ","
        elif re.fullmatch(rf"[\s{_HARD_WS}]*[\u2013\-][\s{_HARD_WS}]*", gap):
            merge = True
            joiner = "–" if "–" in gap else "-"
        elif re.fullmatch(r"\d+", curr_raw_stripped) and re.fullmatch(r"\d+", next_raw_stripped):
            if _CONNECTOR_RE.fullmatch(gap_norm or ""):
                merge = True
                joiner = gap_norm

        if merge:
            current["raw_cluster"] = current["raw_cluster"] + joiner + nxt["raw_cluster"]
            current["end_idx"] = nxt["end_idx"]
        else:
            merged.append(current)
            current = dict(nxt)

    merged.append(current)
    return merged


def _extract_superscript_clusters_from_paragraph(paragraph):
    full_text, is_sup_array = _build_char_stream(paragraph)
    provisional = _extract_primitive_superscript_clusters_from_stream(full_text, is_sup_array)
    merged = _merge_provisional_clusters(full_text, provisional)

    clusters = []
    for item in merged:
        parsed = _parse_citation_cluster(item["raw_cluster"])
        parsed["preceding_text"] = full_text[max(0, item["start_idx"] - 30):item["start_idx"]]
        parsed["start_idx"] = item["start_idx"]
        parsed["end_idx"] = item["end_idx"]
        clusters.append(parsed)

    return clusters


# =========================================================
# MAIN ENGINE
# =========================================================

def run_citation_engine(doc: Document, doc_path=None, article_type=None) -> List[QCResult]:
    results = []
    paragraphs = list(doc.paragraphs)

    references_start_idx = _find_references_start(paragraphs)
    content_start_idx = _find_content_start(paragraphs)
    abstract_start, abstract_end = _find_abstract_span(paragraphs, references_start_idx)

    reference_numbers = _extract_reference_numbers(paragraphs, references_start_idx, doc=doc)
    seen_per_para = {}

    all_elements = _get_all_paragraphs_including_textboxes(doc)
    in_refs = False

    for doc_idx_str, p in all_elements:
        base_idx = int(doc_idx_str.split(".")[0]) if isinstance(doc_idx_str, str) else doc_idx_str
        deep_raw = "".join(r.text for r in _get_deep_runs(p) if r.text)

        if is_references_kill_switch(deep_raw):
            in_refs = True

        if in_refs:
            continue

        raw = p.text or ""
        txt = deep_raw.strip()

        if not txt:
            continue
        if _is_paragraph_in_table(p):
            continue
        if base_idx < content_start_idx:
            continue
        if is_probable_heading(txt):
            continue

        _rule_non_superscript_citation_styles(doc, results, seen_per_para, doc_idx_str, raw)

        clusters = _extract_superscript_clusters_from_paragraph(p)

        # Pattern A: Unicode superscript digits in normal runs + superscript hyphen
        # (missed by char-stream detector — handled by dedicated run-level scanner)
        _flag_unicode_sup_range_citations(p, doc_idx_str, doc, results, seen_per_para)

        if abstract_start is not None and abstract_end is not None:
            if abstract_start <= base_idx <= abstract_end and clusters:
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    "Abstract contains NO citations",
                    "Citations are not allowed in the Abstract. Remove citations from the Abstract section.",
                    doc_idx_str
                    # No anchor_token — whole-paragraph highlight is correct here
                )

        for cl in clusters:
            _start = cl.get("start_idx")  # unique position key for this cluster

            # ── Rule: Space before citation ───────────────────────────────────
            preceding_stripped = cl["preceding_text"].rstrip()
            if cl["preceding_text"].endswith(" ") and preceding_stripped:
                if re.search(r"[A-Za-z0-9\)\]\"\u2019\u2018']$", preceding_stripped):
                    last_word_m = re.search(r"(\S+)\s*$", preceding_stripped)
                    last_word = last_word_m.group(1) if last_word_m else preceding_stripped[-6:]
                    nums_in_cluster = re.findall(r"\d+", cl["raw_cluster"])
                    if len(nums_in_cluster) > 1:
                        correct_cluster = _to_sup(",".join(nums_in_cluster))
                    else:
                        correct_cluster = _to_sup(cl["raw_cluster"].strip())
                    wrong_cluster = _to_sup(cl["raw_cluster"].strip())
                    _fail_and_dedup(
                        doc, results, seen_per_para,
                        "Citation spacing",
                        f"Superscript citations must directly follow the preceding word without a space "
                        f"(e.g., '{last_word}{correct_cluster}' not '{last_word} {wrong_cluster}').",
                        doc_idx_str,
                        anchor_token=last_word,
                        occurrence_key=_start
                    )

            # ── Rule: Citations before punctuation ───────────────────────────
            m = re.search(r"(\S+?)([.,;:!?]+)\s*$", preceding_stripped)
            if m:
                word = m.group(1)
                punct = m.group(2)
                sup_cluster = _to_sup(cl['raw_cluster'].strip())
                msg = f"Expected: '{word}{sup_cluster}{punct}' | Found: '{word}{punct} {sup_cluster}'"
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    "Citations before punctuation",
                    msg,
                    doc_idx_str,
                    anchor_token=f"{word}{punct}",
                    occurrence_key=_start
                )

            # Rule: Multiple citations must be comma separated
            if cl["has_missing_comma"]:
                clean_suggestion = ",".join(re.findall(r"\d+", cl["raw_cluster"]))
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    "Citation format (Comma separation)",
                    f"Multiple citations must be comma separated (e.g., '{clean_suggestion}' instead of '{cl['raw_cluster']}').",
                    doc_idx_str,
                    anchor_token=cl["raw_cluster"],
                    occurrence_key=_start
                )

            # Rule: No spaces in clusters like "1, 2"
            if cl["has_spaces_in_cluster"]:
                clean_suggestion = cl["raw_cluster"].replace(" ", "")
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    "Citation format (No spaces)",
                    f"Remove spaces between citations (e.g., '{clean_suggestion}' instead of '{cl['raw_cluster']}').",
                    doc_idx_str,
                    anchor_token=cl["raw_cluster"],
                    occurrence_key=_start
                )

            # Rule: Citation En-Dash (Pattern B — digit-only superscript run with hyphen)
            if cl["has_hyphen_minus"]:
                corrected = cl["raw_cluster"].replace('-', '–')
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    f"Citation range format ({corrected})",
                    f"Citation range '{cl['raw_cluster']}' uses a hyphen. "
                    f"Replace '-' with an en dash '\u2013' \u2192 '{corrected}'.",
                    doc_idx_str,
                    anchor_token=cl["raw_cluster"],
                    occurrence_key=_start
                )

            # Rule: Increasing ranges
            if cl["bad_range"]:
                corrected_range = cl["raw_cluster"].replace('-', '–')
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    f"Citation range format ({corrected_range})",
                    "Invalid citation range detected. Ranges must be increasing (e.g., 1\u20133, not 3\u20131).",
                    doc_idx_str,
                    anchor_token=cl["raw_cluster"],
                    occurrence_key=_start
                )

            # Rule: Deduplicate per paragraph
            if cl["has_duplicates"]:
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    "Deduplicate citations per paragraph",
                    "Duplicate citation number detected within the same citation cluster. Deduplicate the list.",
                    doc_idx_str,
                    anchor_token=cl["raw_cluster"],
                    occurrence_key=_start
                )

            # Rule: Numeric only
            if cl["has_non_numeric_token"]:
                _fail_and_dedup(
                    doc, results, seen_per_para,
                    "Superscript numeric citations only",
                    "Found a non-numeric token in a citation cluster. Citations must be numeric only.",
                    doc_idx_str,
                    anchor_token=cl["raw_cluster"],
                    occurrence_key=_start
                )

            # Citation ↔ reference alignment rule removed — was generating false
            # positives when references were in SDT/Mendeley blocks not parsed correctly.


    return results