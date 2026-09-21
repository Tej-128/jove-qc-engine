import re
from typing import Dict, List, Set
from docx import Document

from core_utils import QCResult, normalize_heading, is_probable_heading, is_references_kill_switch, highlight_token, normalize_ws, W_NS, NSMAP, iter_all_paragraphs, get_paragraph_text

# ==========================================================
# SCRIPT 2 — UNIT NORMALIZATION ENGINE (Hardened, Production-Safe)
# Covers:
# - U2.11 En-dash for numeric ranges (hyphen/minus + "to"; supports Unicode dash variants)
# - U2.14 Magnification uses × with NO spaces
# - U2.12 Operator spacing (entity vs definition) without brittle lookbehinds
# - U2.15 Slash unit formatting (canonicalize numerator + denominator; safe inside parentheses)
# - U2.5 Temperature formatting locked to "37 ºC" (gene-safe)
# - U2.13 Chemical dot notation uses middle dot (robust against M.D., M.W., v1.0, Part.A)
# - U2.1 Unit spacing and U2.2 case normalization (skip C/F and X/x to avoid gene + magnification collisions)
# - U2.4 Percent spacing
# - U2.10 Definition operator spacing + p-value formatting
# - U2.3/U2.6 Full-word units -> abbreviations
# ==========================================================

# ----------------------------
# Canonical unit map (TRUSTED)
# ----------------------------
CANONICAL_UNITS: Dict[str, str] = {
    # Volume
    "ml": "mL",
    "l": "L",
    "ul": "µL",
    "µl": "µL",

    # Mass / amount
    "ug": "µg",
    "µg": "µg",
    "ng": "ng",
    "pg": "pg",
    "mg": "mg",
    "g": "g",

    # Length
    "mm": "mm",
    "cm": "cm",
    "nm": "nm",
    "um": "µm",
    "µm": "µm",

    # Concentration symbols are handled case-sensitively in canonicalize_unit().
    # They must NOT live in this lowercase-keyed dict: "mm"/"nm"/"µm" keys here
    # silently overwrote the length entries above, turning every millimetre
    # into millimolar (mm -> mM), nm -> nM, µm -> µM, and m -> M.

    # Time
    "hr": "h",
    "hrs": "h",
    "hour": "h",
    "hours": "h",
    "min": "min",
    "minute": "min",
    "minutes": "min",
    "sec": "s",
    "secs": "s",
    "second": "s",
    "seconds": "s",

    # Temperature — JOvE style locked to °C
    "°c": "°C",
    "ºc": "°C",
    "° c": "°C"
}

# NEW: Genetics Protection Whitelist
# Only enforce spacing and case normalization if the unit is in this known set.
VALID_UNIT_WHITELIST: Set[str] = {
    "mL", "L", "µL", "µg", "ng", "pg", "mg", "g", 
    "mm", "cm", "nm", "µm", "M", "mM", "µM", "nM", 
    "h", "min", "s", "°C", "K", "mV", "V", "Hz"
}

SUPERSCRIPTS_CHARS = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼²³"

# ==========================================================
# XML METADATA HELPERS (For Exponents and Italics)
# ==========================================================

def get_run_metadata(para) -> List[Dict]:
    """Reconstructs the paragraph while mapping text indices to XML run properties."""
    metadata = []
    current_idx = 0
    for run in para.runs:
        run_text = run.text
        if not run_text:
            continue
        metadata.append({
            "start": current_idx,
            "end": current_idx + len(run_text),
            "italic": run.italic or False,
            "superscript": (run.font.superscript or False)
        })
        current_idx += len(run_text)
    return metadata

def is_index_superscript(metadata: List[Dict], idx: int) -> bool:
    for m in metadata:
        if m["start"] <= idx < m["end"]:
            return m["superscript"]
    return False

def is_index_italic(metadata: List[Dict], idx: int) -> bool:
    for m in metadata:
        if m["start"] <= idx < m["end"]:
            return m["italic"]
    return False

# ----------------------------
# Unicode normalization
# ----------------------------
def normalize_unicode(text: str) -> str:
    """
    Important:
    - DO NOT convert en dash '–' to '-' (would create false positives).
    - DO normalize rare dash variants that bypass detection:
      figure dash '‒', horizontal bar '―' -> '-'
    - DO normalize Greek mu 'μ' -> micro sign 'µ'
    - DO normalize NBSP/thin spaces to regular spaces
    """
    if not text:
        return text

    return (
        text.replace("\u00A0", " ")
            .replace("\u2009", " ")
            .replace("\u202F", " ")
            .replace("μ", "µ")
            .replace("‒", "-")   # figure dash
            .replace("―", "-")   # horizontal bar
            .replace("−", "-")   # true minus
    )

# FIXED: High-performance tree traversal
def is_table_paragraph(para) -> bool:
    try:
        parent = para._p
        while parent is not None:
            if getattr(parent, "tag", "").endswith("}tbl"):
                return True
            parent = parent.getparent()
    except Exception:
        return False
    return False

# ==========================================================
# Patterns
# ==========================================================
NUMBER = r"\d+(?:\.\d+)?"
# Supports scientific notation prefixes: 1.0 x 10^-6 or 10^6 or 10⁶
SCI_PREFIX = rf"(?:{NUMBER}\s*[xX×]\s*10[\^{SUPERSCRIPTS_CHARS}][-−]?\d+|10[\^{SUPERSCRIPTS_CHARS}][-−]?\d+|{NUMBER})"

# ---- En-dash rules ----
# Only flag hyphen-minus '-' and true minus '−' (NOT en dash '–')
# Protected by negative lookbehind to avoid basic math
RANGE_HYPHEN = re.compile(rf"(?<!10)\b(?P<a>{NUMBER})\s*-\s*(?P<b>{NUMBER})\b")
RANGE_TO = re.compile(rf"\b(?P<a>{NUMBER})\s+to\s+(?P<b>{NUMBER})\b", re.I)

PHONE_PATTERN = re.compile(r"\b\d{3}-\d{3}-\d{4}\b")
ZIP4_PATTERN = re.compile(r"\b\d{5}-\d{4}\b")

# ---- Magnification ----
# Terminal X Logic: Number + X + (Space or Punctuation or End of String)
# Centrifugal force guard: exclude N × g (e.g. 300 × g, 1500 ×g)
MAG_PATTERN = re.compile(rf"\b(?P<num>{NUMBER})\s*(?P<x>[xX×])(?!\s*g\b)(?=\s|[.,;!]|$|[^0-9A-Za-z])")

# ---- Temperature ----
# Must not match TMEM-16C (hyphen before number) or ABC16C (letter before)
# Negative temperature fix: allows -20°C, -80°C; requires ° or º sign
# to prevent false-flags on bare gene tokens like FOXC2, TMEM16C
TEMP_PATTERN = re.compile(rf"(?<![A-Za-z])(?P<sign>-?)(?P<num>{NUMBER})\s*(?:°|º)\s*C\b")

# ---- Slash units ----
# Handles: 0.5 U/ml, 107/ml, 100 µg/ml, 10/mL (Now with Scientific Prefix support)
SLASH_UNIT_PATTERN = re.compile(
    rf"(?P<prefix>{SCI_PREFIX})\s*(?P<u1>[A-Za-zµ]+)?\s*/\s*(?P<u2>[A-Za-zµ]+)\b"
)

# ---- Core number + unit ----
NUM_UNIT_PATTERN = re.compile(
    rf"\b(?P<num>{NUMBER})(?P<sep>[ \t]*)(?P<unit>[A-Za-zµ°º]+)(?P<exp>[{SUPERSCRIPTS_CHARS}]*)"
)

# ---- Percent spacing ----
PERCENT_SPACE_PATTERN = re.compile(rf"\b{NUMBER}\s+%")

# ---- Full-word units ----
FULL_WORD_VOLUME_PATTERN = re.compile(rf"\b(?P<num>{NUMBER})\s+(?P<word>milliliters?|microliters?|liters?)\b", re.I)
FULL_WORD_TIME_PATTERN = re.compile(rf"\b(?P<num>{NUMBER})\s+(?P<word>hours?|hrs?|minutes?|seconds?|days?|weeks?)\b", re.I)

# ---- Definition operators ----
# enforce spaces: term <op> number, including p-values
DEF_OPERATOR_PATTERN = re.compile(rf"\b(?P<term>[A-Za-z][A-Za-z0-9_]*)\s*(?P<op><=|>=|=|<|>)\s*(?P<num>{NUMBER})")
PVAL_PATTERN = re.compile(rf"\b(?P<p>[Pp])\s*(?P<op><=|>=|=|<|>)\s*(?P<num>{NUMBER})")

# ---- Entity operators ----
ENTITY_OPERATOR_PATTERN = re.compile(rf"(?P<op>[<>±])\s+(?P<num>{NUMBER})(?P<pct>%?)")
NEGATIVE_SPACE_PATTERN = re.compile(rf"(?<!\S)-\s+(?P<num>{NUMBER})\b")

# ---- Chemical dot notation ----
DOT_TOKEN = re.compile(r"\b[^\s]+\.[^\s]+\b")
INITIALISM_PATTERN = re.compile(r"^(?:[A-Za-z]{1,3}\.)+[A-Za-z]{0,3}\.?$")  # M.D., Ph.D., etc.
DECIMAL_ONLY_PATTERN = re.compile(r"^\d+\.\d+$")  # 1.0 style
CHEM_ALLOWED = re.compile(r"^[A-Za-z0-9\[\]\(\)\{\}\+\-]+$")

# ---- Centrifugation (U2.17) ----
# Catches: rpm, RPM, r.p.m., r.p.m (any case)
# Catches all natural-language variants: rotation(s) per minute(s)
RPM_PATTERN = re.compile(
    r'\brotations?\s+per\s+minutes?\b'   # rotations per minute / rotation per minutes / rotations per minutes
    r'|\br\.?p\.?m\.?\b',               # rpm / r.p.m. / r.p.m (any capitalisation)
    re.I
)

# ---- Trademark symbols (U2.18) ----
# Flagged universally — including inside References (intentional: no kill-switch guard).
# Most major journal style guides (AMA, Vancouver, APA) strip ™ and ® from all sections.
TRADEMARK_PATTERN = re.compile(r'[™®]')


# ==========================================================
# HELPERS
# ==========================================================

def is_structural_superscript_token(token: str) -> bool:
    """
    True for affiliation/footnote-like tokens such as '¹University', '²Department'.
    Also catches standard numbers mashed against capitalized words due to stripped 
    Word formatting (e.g., '1University', '2Inserm').
    We must NOT skip the whole paragraph; only ignore the matched token.
    """
    if not token:
        return False
        
    # 1. Handle actual Unicode superscripts (e.g., ¹University)
    if token[0] in SUPERSCRIPTS_CHARS:
        stripped = token.lstrip(SUPERSCRIPTS_CHARS)
        return bool(stripped) and stripped[0].isupper()
        
    # 2. Handle standard numbers from stripped Word formatting
    if re.match(r"^\d+[A-Z][a-z]{2,}", token):
        return True
        
    return False


def looks_like_formula(segment: str) -> bool:
    if not segment:
        return False
    if not CHEM_ALLOWED.match(segment):
        return False
    if not any(ch.isupper() for ch in segment):
        return False

    # Reject long lowercase runs (word-like), lowercase should be only element second letter
    prev_upper = False
    bad_lower_run = 0
    for ch in segment:
        if ch.islower():
            if not prev_upper:
                bad_lower_run += 1
            else:
                bad_lower_run = 0
        else:
            bad_lower_run = 0
        prev_upper = ch.isupper()
        # FIXED: Relaxed to 3 to allow en, bpy ligands
        if bad_lower_run >= 3:
            return False

    if not re.search(r"[A-Z][a-z]?", segment):
        return False
    return True


def is_chemical_dot_token(token: str) -> bool:
    if not token or "." not in token:
        return False
    if token.startswith(".") or token.endswith("."):
        return False
    if INITIALISM_PATTERN.match(token):
        return False
    if DECIMAL_ONLY_PATTERN.match(token):
        return False

    parts = token.split(".")
    if len(parts) < 2 or any(p == "" for p in parts):
        return False

    left = parts[0]
    right = parts[1]

    # reject v1.0 / Part.A patterns
    if not any(ch.isupper() for ch in left):
        return False
    if right.isdigit():
        return False

    right_stripped = re.sub(r"^\d+", "", right) or right

    return looks_like_formula(left) and looks_like_formula(right_stripped)


# Case-sensitive fixes where lowercasing would destroy meaning
# (lowercase m = metre-based length, uppercase M = molar concentration).
CASE_SENSITIVE_UNITS = {
    "um": "µm",   # micrometre typed with u
    "uM": "µM",   # micromolar typed with u
}


def canonicalize_unit(u: str) -> str:
    u = normalize_unicode(u or "")
    # Already a valid unit exactly as written -> leave it alone.
    # This is what keeps mm (millimetre) and mM (millimolar) distinct.
    if u in VALID_UNIT_WHITELIST:
        return u
    if u in CASE_SENSITIVE_UNITS:
        return CASE_SENSITIVE_UNITS[u]
    return CANONICAL_UNITS.get(u.lower(), u)


def preceding_token(text: str, start_idx: int) -> str:
    j = start_idx - 1
    while j >= 0 and text[j].isspace():
        j -= 1
    if j < 0:
        return ""
    k = j
    while k >= 0 and re.match(r"[A-Za-z0-9_]", text[k]):
        k -= 1
    return text[k + 1 : j + 1]


def is_definition_context(text: str, op_start: int, op: str = "") -> bool:
    """
    Returns True when the operator is used in a legitimate scientific context
    that must NOT be flagged as a formatting error.

    Rules by operator:
    - ± preceded by a NUMBER  → statistical range (e.g. 66.30 ± 4.20) → skip
    - ± preceded by a known single-letter variable → skip
    - < or > preceded by ANY alphabetic token → it is a comparison, not an
      entity modifier (e.g. pH < 7.4, ratio > 2.0, IC50 < 1 µM) → skip
    - < or > with no alphabetic predecessor → standalone entity modifier
      (e.g. "> 90% yield") → flag
    """
    NUMBER_RE = re.compile(r"^\d+(?:\.\d+)?$")
    tok = preceding_token(text, op_start)
    tok_lower = tok.lower()

    if op == "±":
        # Statistical range: number ± number — do not flag
        if NUMBER_RE.match(tok):
            return True
        # Known single-letter variable context
        known_vars = {"p", "n", "df", "ci", "sd", "se", "alpha", "beta",
                      "gamma", "delta", "t", "r", "x", "y", "z", "f", "q", "k"}
        return tok_lower in known_vars

    if op in {"<", ">"}:
        # Any alphabetic predecessor = comparison operator = correct usage
        if tok and re.match(r"^[A-Za-z]", tok):
            return True
        return False

    # Fallback for any other operator
    known_vars = {"p", "n", "df", "ci", "sd", "se", "alpha", "beta",
                  "gamma", "delta", "t", "r", "x", "y"}
    return tok_lower in known_vars


# ==========================================================
# MAIN ENGINE
# ==========================================================

def run_unit_engine(doc: Document) -> List[QCResult]:
    results: List[QCResult] = []
    mag_hits: List[QCResult] = []  # U2.14 magnification — capped to first + last
    in_refs = False
    _pval_doc_count = 0   # document-level cap: both p-value rules combined
    _PVAL_DOC_CAP    = 2  # max 2 p-value flags per document

    for i, para in iter_all_paragraphs(doc):
        
        # 1. Skip Tables
        if is_table_paragraph(para):
            continue

        raw = get_paragraph_text(para)
        if not raw.strip():
            continue

        # ----------------------------
        # U2.18 Trademark symbols
        # Checked BEFORE the references kill switch — applies to every paragraph
        # including References, because style guides (AMA/Vancouver/APA) prohibit
        # ™ and ® in any part of a published manuscript.
        # ----------------------------
        for m in TRADEMARK_PATTERN.finditer(raw):
            token = m.group(0)
            highlight_token(doc, i, token)
            results.append(QCResult(
                "U2.18 Trademark symbol",
                "FAIL",
                f"Trademark symbol ('{token}') found — kindly remove.",
                i,
                raw,
                anchor_token=token
            ))

        # 2. UNIVERSAL KILL SWITCH
        # Safely blinds the engine the moment the exact references section starts
        if is_references_kill_switch(raw):
            in_refs = True
            
        if in_refs:
            continue

        text = normalize_unicode(raw)
        meta = get_run_metadata(para)

        # ----------------------------
        # U2.17 Centrifugation format
        # Flag any rpm / r.p.m. / "rotations per minute" variant.
        # JoVE requires centrifugation speeds expressed as × g (relative centrifugal force).
        # ----------------------------
        for m in RPM_PATTERN.finditer(text):
            token = m.group(0)
            highlight_token(doc, i, token)
            results.append(QCResult(
                "U2.17 Centrifugation format",
                "FAIL",
                f"Centrifugation speed expressed as rpm — convert to × g (relative centrifugal force): found '{token}'.",
                i,
                raw,
                anchor_token=token
            ))

        # ----------------------------
        # U2.12 Operator spacing entity modifiers
        # MUST BE CHECKED FIRST TO AVOID RANGE COLLISION
        # ----------------------------
        for m in ENTITY_OPERATOR_PATTERN.finditer(text):
            op_start = m.start("op")
            if is_definition_context(text, op_start, m.group("op")):
                continue
                
            original = m.group(0)
            canonical = f"{m.group('op')}{m.group('num')}{m.group('pct')}"
            highlight_token(doc, i, original)
            results.append(QCResult(
                "U2.12 Operator spacing (entity modifier)",
                "FAIL",
                f"Remove space after operator: '{canonical}' (found '{original}')",
                i,
                raw,
                anchor_token=original
            ))

        for m in NEGATIVE_SPACE_PATTERN.finditer(text):
            original = m.group(0)
            canonical = f"-{m.group('num')}"
            highlight_token(doc, i, original)
            results.append(QCResult(
                "U2.12 Operator spacing (entity modifier)",
                "FAIL",
                f"Remove space in negative number: '{canonical}' (found '{original}')",
                i,
                raw,
                anchor_token=original
            ))

        # ----------------------------
        # U2.11 En-dash numeric ranges
        # ----------------------------
        if not PHONE_PATTERN.search(text) and not ZIP4_PATTERN.search(text):
            for m in RANGE_HYPHEN.finditer(text):
                # XML GUARD: If hyphen is superscript, ignore it!
                hyphen_idx = m.start() + len(m.group('a'))
                if text[hyphen_idx] in " \t": hyphen_idx += 1 
                
                if is_index_superscript(meta, hyphen_idx):
                    continue

                original = m.group(0)
                canonical = f"{m.group('a')}–{m.group('b')}"
                highlight_token(doc, i, original)
                results.append(QCResult(
                    "U2.11 En-dash for numeric ranges",
                    "FAIL",
                    f"Use en dash for ranges: '{canonical}' (found '{original}')",
                    i,
                    raw,
                    anchor_token=original
                ))
            for m in RANGE_TO.finditer(text):
                # XML GUARD
                if is_index_superscript(meta, m.start() + len(m.group('a'))):
                    continue

                original = m.group(0)
                canonical = f"{m.group('a')}–{m.group('b')}"
                highlight_token(doc, i, original)
                results.append(QCResult(
                    "U2.11 En-dash for numeric ranges",
                    "FAIL",
                    f"Use en dash for ranges: '{canonical}' (found '{original}')",
                    i,
                    raw,
                    anchor_token=original
                ))

        # ----------------------------
        # U2.14 Magnification (Terminal X)
        # ----------------------------
        for m in MAG_PATTERN.finditer(text):
            # Guard: If followed by another number, it's math—skip it.
            after_text = text[m.end():].strip()
            if after_text and (after_text[0].isdigit() or after_text.startswith('10^')):
                continue 
                
            original = m.group(0)
            canonical = f"{m.group('num')}×"
            if original != canonical:
                highlight_token(doc, i, original)
                mag_hits.append(QCResult(
                    "U2.14 Magnification",
                    "FAIL",
                    f"Use symbol with no space: '{canonical}' (found '{original}')",
                    i,
                    raw,
                    anchor_token=original
                ))

        # ----------------------------
        # Track spans flagged by specific rules (U2.5, U2.15, U2.3, U2.6) so that
        # U2.1/U2.2 does not re-flag the same token as a unit spacing/case issue.
        # Must be initialized BEFORE the first rule that adds to it.
        # ----------------------------
        _flagged_spans = set()

        # ----------------------------
        # U2.5 Temperature formatting (locked to "°C")
        # ----------------------------
        for m in TEMP_PATTERN.finditer(text):
            original = m.group(0)
            sign = m.group("sign") or ""
            canonical = f"{sign}{m.group('num')} °C"
            if original != canonical:
                _flagged_spans.add((m.start(), m.end()))
                highlight_token(doc, i, original)
                results.append(QCResult(
                    "U2.5 Temperature formatting",
                    "FAIL",
                    f"Expected: '{canonical}' (found '{original}')",
                    i,
                    raw,
                    anchor_token=original
                ))

        # ----------------------------
        # U2.15 Slash units (Scientific Prefix Supported)
        # ----------------------------
        for m in SLASH_UNIT_PATTERN.finditer(text):
            prefix = m.group("prefix")
            u1 = m.group("u1") or ""
            u2 = m.group("u2") or ""

            u1_can = canonicalize_unit(u1) if u1 else ""
            u2_can = canonicalize_unit(u2) if u2 else u2

            if u1_can:
                canonical = f"{prefix} {u1_can}/{u2_can}"
            else:
                canonical = f"{prefix}/{u2_can}"

            original = m.group(0)
            
            # Compress spaces to avoid false flags on standard formatting
            if re.sub(r"\s+", "", original) != re.sub(r"\s+", "", canonical) or " /" in original or "/ " in original:
                _flagged_spans.add((m.start(), m.end()))
                highlight_token(doc, i, original)
                results.append(QCResult(
                    "U2.15 Slash unit formatting",
                    "FAIL",
                    f"Expected: '{canonical}' (found '{original}')",
                    i,
                    raw,
                    anchor_token=original
                ))

        # ----------------------------
        # U2.3 Full-word units -> abbreviations
        # ----------------------------
        for m in FULL_WORD_VOLUME_PATTERN.finditer(text):
            num = m.group("num")
            word = m.group("word").lower()
            if "milli" in word:
                canonical = f"{num} mL"
            elif "micro" in word:
                canonical = f"{num} µL"
            else:
                canonical = f"{num} L"
            original = m.group(0)
            _flagged_spans.add((m.start(), m.end()))
            highlight_token(doc, i, original)
            results.append(QCResult(
                "U2.3 Units written in full after numeral",
                "FAIL",
                f"Expected: '{canonical}' (found '{original}')",
                i,
                raw,
                anchor_token=original
            ))

        # ----------------------------
        # U2.6 Full-word time -> abbreviations
        # ----------------------------
        for m in FULL_WORD_TIME_PATTERN.finditer(text):
            num = m.group("num")
            word = m.group("word").lower()
            if word.startswith("h"):
                canonical = f"{num} h"
            elif word.startswith("m") and not word.startswith("mo"):
                canonical = f"{num} min"
            elif word.startswith("s"):
                canonical = f"{num} s"
            elif word.startswith("d"):
                canonical = f"{num} day" if num == "1" else f"{num} days"
            elif word.startswith("w"):
                canonical = f"{num} week" if num == "1" else f"{num} weeks"
            else:
                canonical = f"{num} s"
            original = m.group(0)
            # Guard: if the original already matches canonical, nothing to flag
            if original == canonical:
                continue
            _flagged_spans.add((m.start(), m.end()))
            highlight_token(doc, i, original)
            results.append(QCResult(
                "U2.6 Time abbreviations",
                "FAIL",
                f"Expected: '{canonical}' (found '{original}')",
                i,
                raw,
                anchor_token=original
            ))

        # ----------------------------
        # U2.10 Definition operator spacing + p-values
        # ----------------------------
        for m in DEF_OPERATOR_PATTERN.finditer(text):
            if m.group('term').lower() == 'p':
                continue
            term, op, num = m.group("term"), m.group("op"), m.group("num")
            canonical = f"{term} {op} {num}"
            original = m.group(0)
            if original != canonical:
                highlight_token(doc, i, original)
                results.append(QCResult(
                    "U2.10 Definition operator spacing",
                    "FAIL",
                    f"Expected: '{canonical}' (found '{original}')",
                    i,
                    raw,
                    anchor_token=original
                ))

        for m in PVAL_PATTERN.finditer(text):
            if not is_index_italic(meta, m.start("p")):
                # Only flag italic issue once per paragraph AND within doc cap
                if _pval_doc_count < _PVAL_DOC_CAP:
                    if not any(r.check == "U2.10 P-Value Format" and r.anchor_para_index == i
                               for r in results):
                        highlight_token(doc, i, m.group(0))
                        results.append(QCResult(
                            "U2.10 P-Value Format",
                            "FAIL",
                            "The letter 'p' must be italicized.",
                            i,
                            raw,
                            anchor_token=m.group(0)
                        ))
                        _pval_doc_count += 1
            op, num = m.group("op"), m.group("num")
            canonical = f"p {op} {num}"
            original = m.group(0)
            if original.lower() != canonical.lower() or original != canonical:
                # Only flag format issue once per paragraph AND within doc cap
                if _pval_doc_count < _PVAL_DOC_CAP:
                    if not any(r.check == "U2.10 p-value formatting" and r.anchor_para_index == i
                               for r in results):
                        highlight_token(doc, i, original)
                        results.append(QCResult(
                            "U2.10 p-value formatting",
                            "FAIL",
                            f"Expected: '{canonical}' (found '{original}')",
                            i,
                            raw,
                            anchor_token=original
                        ))
                        _pval_doc_count += 1

        # ----------------------------
        # U2.13 Chemical dot notation -> middle dot
        # ----------------------------
        for m in DOT_TOKEN.finditer(text):
            token = m.group(0)
            if is_chemical_dot_token(token):
                suggested = token.replace(".", "·")
                highlight_token(doc, i, token)
                results.append(QCResult(
                    "U2.13 Chemical dot notation (use middle dot)",
                    "FAIL",
                    f"Use middle dot for chemical dot-adducts/hydrates: '{suggested}' (found '{token}')",
                    i,
                    raw,
                    anchor_token=token
                ))

        # ----------------------------
        # U2.4 Percent spacing
        # ----------------------------
        for m in PERCENT_SPACE_PATTERN.finditer(text):
            original = m.group(0)
            canonical = original.replace(" ", "")
            highlight_token(doc, i, original)
            results.append(QCResult(
                "U2.4 Percent spacing",
                "FAIL",
                f"Expected: '{canonical}' (found '{original}')",
                i,
                raw,
                anchor_token=original
            ))

        # ----------------------------
        # U2.1 Unit spacing + U2.2 Unit case normalization
        # (Protected by Genetics Whitelist)
        # ----------------------------
        for m in NUM_UNIT_PATTERN.finditer(text):
            original = m.group(0)

            # Guard: skip if this span overlaps with a U2.3/U2.6 flagged span
            # (prevents "6 hours" being flagged by both U2.6 and U2.2)
            if any(m.start() < fe and m.end() > fs for fs, fe in _flagged_spans):
                continue

            # Guard: skip ONLY if the matched token itself is structural superscript token
            if is_structural_superscript_token(original):
                continue

            num = m.group("num")
            sep = m.group("sep") or ""
            unit = m.group("unit") or ""
            exp = m.group("exp") or ""

            # ignore tab-aligned spacing
            if "\t" in sep:
                continue

            # collision / false-positive guards
            if unit in {"C", "c", "F", "f", "X", "x"}:
                continue

            unit_norm = normalize_unicode(unit)
            canonical_unit = canonicalize_unit(unit_norm)
            
            # GENETICS GUARD: Only enforce spacing/case if the unit is explicitly whitelisted
            if canonical_unit in VALID_UNIT_WHITELIST:
                canonical_full = f"{num} {canonical_unit}{exp}"

                if sep != " ":
                    highlight_token(doc, i, original)
                    results.append(QCResult(
                        "U2.1 Unit spacing",
                        "FAIL",
                        f"Expected: '{canonical_full}' (found '{original}')",
                        i,
                        raw,
                        anchor_token=original
                    ))

                elif unit_norm != canonical_unit:
                    highlight_token(doc, i, original)
                    results.append(QCResult(
                        "U2.2 Unit case normalization",
                        "FAIL",
                        f"Expected unit: '{canonical_unit}' (found '{unit}')",
                        i,
                        raw,
                        anchor_token=original
                    ))

    # U2.14 Magnification capping: emit only first and last to avoid flooding
    if len(mag_hits) == 1:
        results.extend(mag_hits)
    elif len(mag_hits) >= 2:
        first = mag_hits[0]
        last  = mag_hits[-1]
        results.append(QCResult(
            first.check, first.status,
            f"{first.message} (First of {len(mag_hits)} instance(s) — check full document.)",
            first.anchor_para_index, first.anchor_preview, first.anchor_token
        ))
        if first.anchor_para_index != last.anchor_para_index:
            results.append(QCResult(
                last.check, last.status,
                f"{last.message} (Last instance found in document.)",
                last.anchor_para_index, last.anchor_preview, last.anchor_token
            ))

    return results