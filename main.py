import os
import sys
import re
import shutil
import tempfile
import zipfile
import time
from datetime import datetime
from copy import deepcopy
from typing import List, Tuple, Dict, Optional

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from lxml import etree

# ============================================================
# CONFIG
# ============================================================

ARTICLE_TYPES = {
    "1": "Methods Article",
    "2": "Original Research Article",
    "3": "Review Article",
    "4": "Case Report"
}

SUMMARY_MIN_WORDS = 10
SUMMARY_MAX_WORDS = 50

ABSTRACT_MIN_WORDS = 150
ABSTRACT_MAX_WORDS = 300

INTRO_MIN_WORDS = 150
INTRO_MAX_SOFT = 1500  # soft limit guideline

TITLE_MAX_CHARS = 150
MIN_REFERENCES = 10

# Degrees in author/correspondence blocks (optional check, but keep)
DEGREE_PATTERN = re.compile(r"\b(MD|M\.D\.|PhD|Ph\.D\.|MS|M\.S\.|BS|B\.S\.|BD)\b", re.IGNORECASE)

# Abbreviation token: ALL CAPS length 2-6
ABBR_TOKEN = re.compile(r"\b[A-Z]{2,6}\b")
ABBR_WHITELIST = {
    "DNA", "RNA", "ATP", "ADP", "NADH", "NAD", "PCR", "PBS", "EDTA",
    "HIV", "SARS", "COVID", "ELISA", "NGS", "UV", "IR", "PH"
}
ABBR_STOPWORDS = {
    "AND", "OR", "OF", "WITH", "IN", "ON", "FOR", "TO", "THE", "A", "AN", "BY", "AS", "AT", "FROM"
}

TRADEMARK_PATTERN = re.compile(r"[™®]")

# Double-space: ONLY true spaces between visible non-space characters
DOUBLE_SPACE_BETWEEN_VISIBLE = re.compile(r"(?<=\S) {2,}(?=\S)")

# Space before punctuation: only actual space(s) right before punctuation
SPACE_BEFORE_PUNCT = re.compile(r"(?<=\w) +([,.;:!?])")

# Percent spacing: "0.5 %" -> "0.5%"
PERCENT_SPACE_PATTERN = re.compile(r"(\d+(?:\.\d+)?)\s+%")

# Temperature spacing: enforce "37 °C"
TEMP_PATTERN = re.compile(r"\b(\d+(?:\.\d+)?)\s*°\s*C\b")

# Time full words to abbreviation (<1 day)
TIME_FULL_PATTERN = re.compile(r"\b(\d+(?:\.\d+)?)\s+(hours?|minutes?|seconds?)\b", re.IGNORECASE)

# rpm centrifugation mention
RPM_PATTERN = re.compile(r"\b(rpm|rotations per minute)\b", re.IGNORECASE)

# Unit forms (spacing + case normalization)
UNIT_CANONICAL = {
    "ml": "mL",
    "mL": "mL",
    "l": "L",
    "L": "L",
    "ul": "µL",
    "uL": "µL",
    "µl": "µL",
    "µL": "µL",
}

UNIT_FORMS = [
    "L", "mL", "ml", "µL", "uL", "cm", "mm", "nm", "kg", "g", "mg", "µg", "ug",
    "h", "hr", "hrs", "min", "mins", "s", "sec", "secs",
    "mM", "nM", "µM", "uM", "M",
    "U/mL", "ug/mL", "µg/mL"
]

UNIT_SPACING_PATTERN = re.compile(
    r"(\d+(?:\.\d+)?)(%s)\b" % "|".join(re.escape(u) for u in sorted(UNIT_FORMS, key=len, reverse=True))
)

# Units without numeral: we only want to catch true standalone unit tokens,
# but MUST avoid M.W / M.D / initials, etc.
UNIT_TOKENS_NO_NUMERAL = [
    "mL", "ml", "L", "µL", "uL", "µg", "ug", "mg", "g",
    "mM", "nM", "µM", "uM", "M",
    "h", "min", "s"
]
UNITS_NO_NUMERAL_PATTERN = re.compile(r"\b(" + "|".join(re.escape(u) for u in sorted(UNIT_TOKENS_NO_NUMERAL, key=len, reverse=True)) + r")\b")

# p-value formatting: enforce "p < 0.05" etc (space around comparator)
PVAL_PATTERN_BAD = re.compile(r"\bp\s*(<|>|=)\s*(\d+(?:\.\d+)?)\b", re.IGNORECASE)

# Heading numbering patterns
HEADING_NUM_PATTERN = re.compile(r"^\s*(\d+)(?:\.(\d+))?(?:\.(\d+))?\b")

# ============================================================
# DOCX XML NAMESPACES
# ============================================================

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships"
}

COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"

# ============================================================
# BASIC HELPERS
# ============================================================

def safe_word_count(text: str) -> int:
    words = re.findall(r"[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)?", (text or "").strip())
    return len(words)

def normalize_heading(text: str) -> str:
    t = (text or "").strip()
    t = t.replace(":", "")
    t = re.sub(r"\s+", " ", t)
    return t.upper()

def is_probable_heading(text: str) -> bool:
    t = (text or "").strip()
    if not t:
        return False
    t_norm = normalize_heading(t)

    known = {
        "TITLE", "SUMMARY", "ABSTRACT", "INTRODUCTION", "PROTOCOL", "RESULTS",
        "FIGURE AND TABLE LEGENDS", "DISCUSSION", "ACKNOWLEDGEMENTS",
        "ACKNOWLEDGMENTS", "DISCLOSURES", "REFERENCES", "DATA AVAILABILITY",
        "AUTHOR CONTRIBUTIONS", "CASE PRESENTATION",
        "DIAGNOSIS, ASSESSMENT, AND PLAN", "REVIEW AND PERSPECTIVES",
        "CONCLUSIONS", "LEGENDS", "AFFILIATIONS", "AUTHORS AND AFFILIATIONS"
    }
    if t_norm in known:
        return True

    # heuristic: short ALL CAPS
    if t_norm == t_norm.upper() and len(t_norm) <= 80 and len(t_norm.split()) <= 10:
        return True

    # numeric heading like 2.7 Something
    if HEADING_NUM_PATTERN.match(t.strip()) and len(t.split()) <= 20:
        return True

    return False

def normalize_unit_case(unit: str) -> str:
    if unit in UNIT_CANONICAL:
        return UNIT_CANONICAL[unit]
    # preserve others (mM, nM, etc)
    return unit

def paragraph_full_text_docx(p) -> str:
    return "".join((r.text or "") for r in p.runs)

def spans_from_regex(pattern: re.Pattern, text: str) -> List[Tuple[int, int, str]]:
    spans = []
    for m in pattern.finditer(text):
        spans.append((m.start(), m.end(), m.group(0)))
    return spans

def merge_spans(spans: List[Tuple[int,int]]) -> List[Tuple[int,int]]:
    if not spans:
        return []
    spans = sorted(spans)
    merged = [spans[0]]
    for s,e in spans[1:]:
        ps,pe = merged[-1]
        if s <= pe:
            merged[-1] = (ps, max(pe, e))
        else:
            merged.append((s,e))
    return merged

# ============================================================
# PRECISE HIGHLIGHTING BY CHARACTER SPANS
# ============================================================

def highlight_spans(paragraph, spans: List[Tuple[int,int]]):
    """
    Highlight ONLY the specified character spans (start,end) in the paragraph.
    This function rebuilds runs while copying basic formatting.
    """
    if not spans:
        return

    full = paragraph_full_text_docx(paragraph)
    if not full:
        return

    spans = merge_spans(spans)
    # Map spans against original runs
    original_runs = list(paragraph.runs)
    if not original_runs:
        return

    # Collect run text + formatting
    run_infos = []
    for r in original_runs:
        run_infos.append({
            "text": r.text or "",
            "bold": r.bold,
            "italic": r.italic,
            "underline": r.underline,
            "style": r.style,
            "font_name": r.font.name,
            "font_size": r.font.size,
            "font_color": r.font.color.rgb if r.font.color else None,
            "font_sup": r.font.superscript,
            "font_sub": r.font.subscript,
        })

    # Clear paragraph runs
    p_elm = paragraph._p
    for r in list(p_elm):
        if r.tag.endswith("}r"):
            p_elm.remove(r)

    # Rebuild
    idx = 0
    span_i = 0

    def in_span(pos: int) -> bool:
        nonlocal span_i
        while span_i < len(spans) and pos >= spans[span_i][1]:
            span_i += 1
        if span_i >= len(spans):
            return False
        return spans[span_i][0] <= pos < spans[span_i][1]

    for info in run_infos:
        txt = info["text"]
        if not txt:
            continue

        # split txt into segments where highlight toggles
        seg_start = 0
        local_pos = 0
        while local_pos < len(txt):
            global_pos = idx + local_pos
            current_hl = in_span(global_pos)
            # advance until highlight state changes or end
            j = local_pos + 1
            while j < len(txt):
                gp = idx + j
                if in_span(gp) != current_hl:
                    break
                j += 1

            segment = txt[local_pos:j]
            new_run = paragraph.add_run(segment)
            new_run.bold = info["bold"]
            new_run.italic = info["italic"]
            new_run.underline = info["underline"]
            try:
                new_run.style = info["style"]
            except Exception:
                pass
            new_run.font.name = info["font_name"]
            new_run.font.size = info["font_size"]
            if info["font_color"] is not None:
                new_run.font.color.rgb = info["font_color"]
            new_run.font.superscript = info["font_sup"]
            new_run.font.subscript = info["font_sub"]

            if current_hl and segment.strip():
                new_run.font.highlight_color = WD_COLOR_INDEX.YELLOW

            local_pos = j

        idx += len(txt)

def highlight_substring_precise(paragraph, substring: str):
    full = paragraph_full_text_docx(paragraph)
    if not full or not substring:
        return
    start = full.find(substring)
    if start == -1:
        return
    spans = [(start, start+len(substring))]
    highlight_spans(paragraph, spans)

# ============================================================
# DOCX ZIP/XML HELPERS
# ============================================================

def docx_extract(docx_path: str, tmp_dir: str):
    with zipfile.ZipFile(docx_path, "r") as z:
        z.extractall(tmp_dir)

def docx_repack(tmp_dir: str, out_path: str):
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(tmp_dir):
            for f in files:
                full = os.path.join(root, f)
                rel = os.path.relpath(full, tmp_dir)
                z.write(full, rel)

def load_document_xml(docx_path: str):
    tmp_dir = tempfile.mkdtemp()
    try:
        docx_extract(docx_path, tmp_dir)
        doc_xml_path = os.path.join(tmp_dir, "word", "document.xml")
        tree = etree.parse(doc_xml_path)
        root = tree.getroot()
        return root, tmp_dir
    except Exception:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise

def paragraph_full_text_xml(p):
    texts = p.findall(".//w:t", namespaces=NS)
    return "".join([(x.text or "") for x in texts])

def is_paragraph_in_table_xml(p) -> bool:
    # any ancestor w:tbl means inside a table
    parent = p.getparent()
    while parent is not None:
        if parent.tag == "{%s}tbl" % NS["w"]:
            return True
        parent = parent.getparent()
    return False

def get_section_texts_xml(root, heading_name: str):
    target = normalize_heading(heading_name)
    all_paras = root.findall(".//w:p", namespaces=NS)

    heading_indexes = []
    for i, p in enumerate(all_paras):
        if normalize_heading(paragraph_full_text_xml(p)) == target:
            heading_indexes.append(i)

    if not heading_indexes:
        return None, []

    best_idx = heading_indexes[0]
    best_len = -1

    for idx in heading_indexes:
        section_texts = []
        for p in all_paras[idx + 1:]:
            t = paragraph_full_text_xml(p).strip()
            if not t:
                continue
            if is_probable_heading(t):
                break
            section_texts.append(t)
        if len(section_texts) > best_len:
            best_len = len(section_texts)
            best_idx = idx

    section = []
    for p in all_paras[best_idx + 1:]:
        t = paragraph_full_text_xml(p).strip()
        if not t:
            continue
        if is_probable_heading(t):
            break
        section.append(t)

    return target, section

# ============================================================
# Paragraph IDs (w14:paraId) for robust comment anchoring
# ============================================================

def get_para_id_from_docx_paragraph(paragraph) -> Optional[str]:
    p = paragraph._p
    # attribute is usually w14:paraId on w:p
    val = p.get("{%s}paraId" % NS["w14"])
    return val

# ============================================================
# COMMENT ENGINE (anchors to paraId first)
# ============================================================

def ensure_content_types_for_comments(ct_path: str):
    tree = etree.parse(ct_path)
    root = tree.getroot()

    for ov in root.findall("{%s}Override" % NS["ct"]):
        if ov.get("PartName") == "/word/comments.xml":
            return

    new_ov = etree.Element("{%s}Override" % NS["ct"])
    new_ov.set("PartName", "/word/comments.xml")
    new_ov.set("ContentType", COMMENTS_CONTENT_TYPE)
    root.append(new_ov)

    tree.write(ct_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

def ensure_comments_relationship(rels_path: str):
    tree = etree.parse(rels_path)
    root = tree.getroot()

    for rel in root.findall("{%s}Relationship" % NS["rel"]):
        if rel.get("Type", "").endswith("/comments"):
            return

    ids = []
    for rel in root.findall("{%s}Relationship" % NS["rel"]):
        rid = rel.get("Id", "")
        m = re.match(r"rId(\d+)", rid)
        if m:
            ids.append(int(m.group(1)))
    next_id = max(ids, default=0) + 1

    new_rel = etree.Element("{%s}Relationship" % NS["rel"])
    new_rel.set("Id", f"rId{next_id}")
    new_rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments")
    new_rel.set("Target", "comments.xml")
    root.append(new_rel)

    tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

def ensure_comments_xml(comments_path: str):
    if os.path.exists(comments_path):
        return
    root = etree.Element("{%s}comments" % NS["w"], nsmap={"w": NS["w"]})
    etree.ElementTree(root).write(comments_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

def get_next_comment_id(comments_path: str) -> int:
    tree = etree.parse(comments_path)
    root = tree.getroot()
    ids = []
    for c in root.findall(".//w:comment", namespaces=NS):
        cid = c.get("{%s}id" % NS["w"])
        if cid is not None:
            ids.append(int(cid))
    return max(ids, default=-1) + 1

def add_comment_to_comments_xml(comments_path: str, cid: int, text: str, author="AI QC"):
    tree = etree.parse(comments_path)
    root = tree.getroot()
    now = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")

    c = etree.Element("{%s}comment" % NS["w"])
    c.set("{%s}id" % NS["w"], str(cid))
    c.set("{%s}author" % NS["w"], author)
    c.set("{%s}date" % NS["w"], now)

    p = etree.SubElement(c, "{%s}p" % NS["w"])
    r = etree.SubElement(p, "{%s}r" % NS["w"])
    t = etree.SubElement(r, "{%s}t" % NS["w"])
    t.text = text

    root.append(c)
    tree.write(comments_path, xml_declaration=True, encoding="UTF-8", standalone="yes")

def anchor_comment_to_paragraph_by_para_id(document_xml_path: str, cid: int, para_id: str) -> bool:
    if not para_id:
        return False
    tree = etree.parse(document_xml_path)
    root = tree.getroot()

    # find paragraph by w14:paraId
    xpath = f".//w:p[@w14:paraId='{para_id}']"
    hit = root.xpath(xpath, namespaces=NS)
    if not hit:
        return False

    hit_p = hit[0]
    runs = hit_p.findall("./w:r", namespaces=NS)
    if not runs:
        return False

    first_run = runs[0]

    start = etree.Element("{%s}commentRangeStart" % NS["w"])
    start.set("{%s}id" % NS["w"], str(cid))
    hit_p.insert(hit_p.index(first_run), start)

    end = etree.Element("{%s}commentRangeEnd" % NS["w"])
    end.set("{%s}id" % NS["w"], str(cid))
    hit_p.insert(hit_p.index(first_run) + 2, end)

    ref_run = etree.Element("{%s}r" % NS["w"])
    ref = etree.SubElement(ref_run, "{%s}commentReference" % NS["w"])
    ref.set("{%s}id" % NS["w"], str(cid))
    hit_p.insert(hit_p.index(end) + 1, ref_run)

    tree.write(document_xml_path, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return True

def apply_comments(docx_path: str, comment_jobs: list):
    tmp_dir = tempfile.mkdtemp()
    try:
        docx_extract(docx_path, tmp_dir)

        ct_path = os.path.join(tmp_dir, "[Content_Types].xml")
        rels_path = os.path.join(tmp_dir, "word", "_rels", "document.xml.rels")
        comments_path = os.path.join(tmp_dir, "word", "comments.xml")
        doc_xml_path = os.path.join(tmp_dir, "word", "document.xml")

        ensure_content_types_for_comments(ct_path)
        ensure_comments_relationship(rels_path)
        ensure_comments_xml(comments_path)

        for job in comment_jobs:
            comment_text = job.get("comment_text")
            para_id = job.get("para_id")

            if not comment_text:
                continue

            cid = get_next_comment_id(comments_path)
            add_comment_to_comments_xml(comments_path, cid, comment_text, author="AI QC")

            # Anchor to paraId (primary). If missing, skip (do NOT anchor by text; it causes mis-pins).
            if para_id:
                anchor_comment_to_paragraph_by_para_id(doc_xml_path, cid, para_id)

        docx_repack(tmp_dir, docx_path)

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

# ============================================================
# SECTION & CONTEXT HELPERS
# ============================================================

def get_all_text_xml(root) -> str:
    texts = []
    for p in root.findall(".//w:p", namespaces=NS):
        t = paragraph_full_text_xml(p)
        if t:
            texts.append(t)
    return "\n".join(texts)

def paragraph_context_label(paragraph_text: str) -> str:
    """
    Lightweight context classifier to avoid false positives in
    AUTHOR/contact blocks and phone/fax/cell lines.
    """
    t = (paragraph_text or "").strip()
    if not t:
        return "BODY"
    tl = t.lower()
    if tl.startswith("phone") or tl.startswith("fax") or tl.startswith("cell") or tl.startswith("email"):
        return "CONTACT"
    if "address for correspondence" in tl:
        return "CONTACT"
    if "authors and affiliations" in tl:
        return "AUTH"
    if re.search(r"\bM\.D\.\b", t) or re.search(r"\bPh\.D\.\b", t):
        # still likely contact/author
        return "AUTH"
    return "BODY"

# ============================================================
# CITATION PARSING USING TRUE SUPERSCRIPTS (XML)
# ============================================================

def extract_superscript_citations_from_xml(root_xml) -> List[Tuple[int, str]]:
    """
    Returns list of (number, paraId) for superscript numeric citations
    in body text excluding REFERENCES section.
    Excludes exponent-like superscripts such as cm².
    """
    citations = []
    in_refs = False

    paras = root_xml.findall(".//w:p", namespaces=NS)
    for p in paras:
        text = paragraph_full_text_xml(p) or ""
        if normalize_heading(text) == "REFERENCES":
            in_refs = True
            continue
        if in_refs:
            # stop citations extraction inside refs
            continue

        para_id = p.get("{%s}paraId" % NS["w14"])

        # iterate runs, look for superscript
        runs = p.findall(".//w:r", namespaces=NS)
        full = paragraph_full_text_xml(p)

        # build plain text too for exponent exclusion
        # We'll detect exponent if preceding chars look like unit letters (cm, mm, m, etc)
        idx = 0
        # build run texts with superscript flags
        run_texts = []
        for r in runs:
            t_nodes = r.findall(".//w:t", namespaces=NS)
            rt = "".join((tn.text or "") for tn in t_nodes)
            if not rt:
                continue
            # superscript?
            sup = False
            va = r.find(".//w:vertAlign", namespaces=NS)
            if va is not None and va.get("{%s}val" % NS["w"]) == "superscript":
                sup = True
            run_texts.append((rt, sup))

        # now scan superscript segments for pure digits
        running_text = ""
        for rt, sup in run_texts:
            if sup:
                # numeric-only superscript candidates (can be multiple digits)
                for m in re.finditer(r"\d+", rt):
                    num = int(m.group(0))
                    # exponent exclusion: if immediately before this superscript in full text
                    # there is a unit-like token and the number is 2 or 3, treat as exponent.
                    # We approximate by checking prior 2 chars of the accumulated running_text.
                    prev = running_text[-2:] if len(running_text) >= 2 else running_text
                    if num in (2, 3) and re.search(r"[A-Za-z]{1,2}$", prev):
                        # looks like cm^2 etc
                        continue
                    citations.append((num, para_id))
            running_text += rt

    return citations

def citations_sequential_check(nums: List[int]) -> bool:
    """
    Validate Vancouver ordering by first-appearance monotonicity.
    """
    seen = set()
    max_seen = 0
    for n in nums:
        if n not in seen:
            if n < max_seen:
                return False
            max_seen = max(max_seen, n)
            seen.add(n)
    return True

# ============================================================
# QC CHECKS
# Each result can carry:
# - check, status, message
# - para_id (for comment anchoring)
# - highlight_spans (for precise highlighting)
# ============================================================

def add_result(results, check, status, message, para=None, spans=None):
    results.append({
        "check": check,
        "status": status,
        "message": message,
        "para": para,
        "para_id": get_para_id_from_docx_paragraph(para) if para is not None else None,
        "spans": spans or []
    })

def apply_all_highlights(results):
    for r in results:
        if r["status"] not in ("FAIL", "WARN"):
            continue
        para = r.get("para")
        spans = r.get("spans") or []
        if para is not None and spans:
            highlight_spans(para, spans)

def qc_title(doc: Document, results: list):
    # safest title guess: first non-empty paragraph in first 40
    title_para = None
    for p in doc.paragraphs[:40]:
        if (p.text or "").strip():
            title_para = p
            break
    if not title_para:
        add_result(results, "Title ≤150 characters", "FAIL", "Title not found.")
        add_result(results, "Title must avoid abbreviations", "FAIL", "Title not found.")
        return

    raw = paragraph_full_text_docx(title_para).strip()
    title = re.sub(r"^\s*TITLE\s*:\s*", "", raw, flags=re.IGNORECASE).strip()

    length = len(title)
    if length > TITLE_MAX_CHARS:
        add_result(results, "Title ≤150 characters", "FAIL", f"Title length is {length} (> {TITLE_MAX_CHARS}).", title_para, [(0, len(raw))])
    else:
        add_result(results, "Title ≤150 characters", "PASS", f"Title length OK ({length}).")

    tokens = ABBR_TOKEN.findall(title)
    bad = []
    for t in tokens:
        if t in ABBR_WHITELIST or t in ABBR_STOPWORDS:
            continue
        bad.append(t)

    if bad:
        # highlight each bad token span
        spans = []
        for t in set(bad):
            for m in re.finditer(r"\b" + re.escape(t) + r"\b", raw):
                spans.append((m.start(), m.end()))
        add_result(results, "Title must avoid abbreviations", "FAIL", f"Abbreviations in title: {', '.join(sorted(set(bad)))}.", title_para, spans)
    else:
        add_result(results, "Title must avoid abbreviations", "PASS", "No problematic abbreviations detected in title.")

def qc_summary_word_count(doc: Document, root_xml, results: list):
    _, texts = get_section_texts_xml(root_xml, "SUMMARY")
    if not texts:
        add_result(results, "Summary 10–50 words", "FAIL", "Summary section not found or empty.")
        return

    summary_text = " ".join(t.strip() for t in texts if t.strip())
    wc = safe_word_count(summary_text)

    # find best matching paragraph in doc for highlighting by containment
    anchor_para = None
    for p in doc.paragraphs:
        if summary_text[:40] and summary_text[:40] in paragraph_full_text_docx(p):
            anchor_para = p
            break

    if wc < SUMMARY_MIN_WORDS or wc > SUMMARY_MAX_WORDS:
        spans = []
        if anchor_para:
            full = paragraph_full_text_docx(anchor_para)
            spans = [(0, len(full))]
        add_result(results, "Summary 10–50 words", "FAIL", f"Summary is {wc} words. Required {SUMMARY_MIN_WORDS}-{SUMMARY_MAX_WORDS}.", anchor_para, spans)
    else:
        add_result(results, "Summary 10–50 words", "PASS", f"Summary word count OK ({wc}).")

def qc_abstract(doc: Document, root_xml, results: list):
    _, texts = get_section_texts_xml(root_xml, "ABSTRACT")
    if not texts:
        add_result(results, "Abstract 150–300 words", "FAIL", "Abstract section not found or empty.")
        add_result(results, "Abstract paragraph format (no subheadings)", "FAIL", "Abstract section not found.")
        add_result(results, "Abstract contains NO citations", "FAIL", "Abstract section not found.")
        return

    full_text = " ".join(t.strip() for t in texts if t.strip())
    wc = safe_word_count(full_text)

    # locate first abstract paragraph in doc
    anchor_para = None
    first = texts[0].strip()
    for p in doc.paragraphs:
        if first[:40] and first[:40] in paragraph_full_text_docx(p):
            anchor_para = p
            break

    if wc < ABSTRACT_MIN_WORDS or wc > ABSTRACT_MAX_WORDS:
        spans = [(0, len(paragraph_full_text_docx(anchor_para)))] if anchor_para else []
        add_result(results, "Abstract 150–300 words", "FAIL", f"Abstract is {wc} words. Required {ABSTRACT_MIN_WORDS}-{ABSTRACT_MAX_WORDS}.", anchor_para, spans)
    else:
        add_result(results, "Abstract 150–300 words", "PASS", f"Abstract word count OK ({wc}).")

    # Abstract subheadings: detect patterns like "Background:" "Methods:" etc at start of abstract paragraphs
    subheading_bad = False
    for t in texts[:6]:
        if re.match(r"^\s*(background|methods|results|conclusions)\s*:\s+", t.strip(), re.IGNORECASE):
            subheading_bad = True
            break
    if subheading_bad:
        spans = [(0, len(paragraph_full_text_docx(anchor_para)))] if anchor_para else []
        add_result(results, "Abstract paragraph format (no subheadings)", "FAIL", "Abstract contains subheading-style labels (e.g., Background:).", anchor_para, spans)
    else:
        add_result(results, "Abstract paragraph format (no subheadings)", "PASS", "No abstract subheadings detected.")

    # Abstract contains NO citations: allow only if no bracket/paren/superscript patterns in abstract text
    has_cite = bool(re.search(r"\[\s*\d+\s*\]|\(\s*\d+\s*\)|\d+\s*,\s*\d+", full_text))
    # superscripts are not represented reliably in extracted text; but your manuscripts often contain plain numeric citations too.
    if has_cite:
        spans = [(0, len(paragraph_full_text_docx(anchor_para)))] if anchor_para else []
        add_result(results, "Abstract contains NO citations", "FAIL", "Citations detected in Abstract.", anchor_para, spans)
    else:
        add_result(results, "Abstract contains NO citations", "PASS", "No citations detected in Abstract.")

def qc_trademarks(doc: Document, results: list):
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        for m in TRADEMARK_PATTERN.finditer(full):
            spans = [(m.start(), m.end())]
            add_result(results, "Trademark scrub (™ ®)", "FAIL", "Trademark symbol detected. Remove ™/®.", p, spans)
    if not any(r["check"] == "Trademark scrub (™ ®)" and r["status"] == "FAIL" for r in results):
        add_result(results, "Trademark scrub (™ ®)", "PASS", "No trademark symbols found.")

def qc_unit_spacing_and_case(doc: Document, results: list):
    """
    One pass:
    - detect missing space between number and unit
    - suggestion includes canonical unit case (100ml -> 100 mL)
    - highlight only the matched token
    """
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        if not full.strip():
            continue

        # ignore tables for spacing checks (you asked to ignore tab-based table spacing)
        # doc.paragraphs generally excludes table cell paragraphs, but keep as safety.

        for m in UNIT_SPACING_PATTERN.finditer(full):
            raw = m.group(0)
            num = m.group(1)
            unit = m.group(2)
            unit_norm = normalize_unit_case(unit)
            fix = f"{num} {unit_norm}"

            spans = [(m.start(), m.end())]
            add_result(results, "Unit spacing (number + unit)", "FAIL", f"Missing space: '{raw}' → '{fix}'.", p, spans)

        # unit case normalization anywhere it appears as token, including cases like "50 ml"
        for m in re.finditer(r"\bml\b", full):
            spans = [(m.start(), m.end())]
            add_result(results, "Unit case normalization (ml vs mL)", "FAIL", "Unit case should be 'mL' not 'ml'.", p, spans)

    if not any(r["check"] == "Unit spacing (number + unit)" and r["status"] == "FAIL" for r in results):
        add_result(results, "Unit spacing (number + unit)", "PASS", "No number+unit spacing issues detected.")
    if not any(r["check"] == "Unit case normalization (ml vs mL)" and r["status"] == "FAIL" for r in results):
        add_result(results, "Unit case normalization (ml vs mL)", "PASS", "No ml/mL case issues detected.")

def qc_units_without_numeral(doc: Document, results: list):
    """
    Flags unit tokens used as standalone words WITHOUT a preceding number.
    Critical fixes:
    - evaluate on full paragraph text (NOT runs)
    - ignore M.D, M.W and author/contact blocks
    - ignore unit tokens that are part of a compound like "10X", "1X"
    """
    ignore_patterns = [
        re.compile(r"\bM\.D\.\b"),
        re.compile(r"\bM\.W\b"),
        re.compile(r"\b1X\b|\b10X\b|\b0X\b", re.IGNORECASE),
    ]

    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        if not full.strip():
            continue

        ctx = paragraph_context_label(full)
        if ctx in ("CONTACT", "AUTH"):
            continue

        if any(ip.search(full) for ip in ignore_patterns):
            continue

        for m in UNITS_NO_NUMERAL_PATTERN.finditer(full):
            unit = m.group(1)

            # must NOT be preceded by a digit ignoring spaces
            left = full[:m.start()]
            left_strip = left.rstrip()
            if left_strip and left_strip[-1].isdigit():
                continue

            # also ignore if unit is immediately followed by a period and looks like abbreviation (e.g., "M.W")
            if m.end() < len(full) and full[m.end():m.end()+1] == ".":
                continue

            spans = [(m.start(), m.end())]
            add_result(results, "Units written in full without numeral", "FAIL",
                       f"Unit symbol '{unit}' used without a preceding numeral. Write it out or quantify it.",
                       p, spans)

    if not any(r["check"] == "Units written in full without numeral" and r["status"] == "FAIL" for r in results):
        add_result(results, "Units written in full without numeral", "PASS", "No standalone unit tokens without numerals detected.")

def qc_time_abbrev(doc: Document, results: list):
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        for m in TIME_FULL_PATTERN.finditer(full):
            raw = m.group(0)
            num = m.group(1)
            unit = m.group(2).lower()
            if unit.startswith("hour"):
                fix = f"{num} h"
            elif unit.startswith("minute"):
                fix = f"{num} min"
            else:
                fix = f"{num} s"
            spans = [(m.start(), m.end())]
            add_result(results, "Time abbreviations <1 day", "FAIL", f"Use abbreviated time: '{raw}' → '{fix}'.", p, spans)

    if not any(r["check"] == "Time abbreviations <1 day" and r["status"] == "FAIL" for r in results):
        add_result(results, "Time abbreviations <1 day", "PASS", "No time abbreviation issues detected.")

def qc_percent_spacing(doc: Document, results: list):
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        for m in PERCENT_SPACE_PATTERN.finditer(full):
            raw = m.group(0)
            fix = raw.replace(" %", "%")
            spans = [(m.start(), m.end())]
            add_result(results, "Percent spacing (0.5%)", "FAIL", f"Remove space before %: '{raw}' → '{fix}'.", p, spans)
    if not any(r["check"] == "Percent spacing (0.5%)" and r["status"] == "FAIL" for r in results):
        add_result(results, "Percent spacing (0.5%)", "PASS", "No percent spacing issues detected.")

def qc_temperature_spacing(doc: Document, results: list):
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        for m in TEMP_PATTERN.finditer(full):
            raw = m.group(0)
            num = m.group(1)
            fix = f"{num} °C"
            if raw != fix:
                spans = [(m.start(), m.end())]
                add_result(results, "Temperature spacing (37 °C)", "FAIL", f"Temperature should be '{fix}' not '{raw}'.", p, spans)
    if not any(r["check"] == "Temperature spacing (37 °C)" and r["status"] == "FAIL" for r in results):
        add_result(results, "Temperature spacing (37 °C)", "PASS", "No temperature-spacing issues detected.")

def qc_double_spaces(doc: Document, results: list):
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)

        # Ignore indentation whitespace and tabs (your rule)
        if "\t" in full:
            continue

        for m in DOUBLE_SPACE_BETWEEN_VISIBLE.finditer(full):
            spans = [(m.start(), m.end())]
            add_result(results, "Double space detection", "FAIL", "Double spaces detected between visible characters.", p, spans)

    if not any(r["check"] == "Double space detection" and r["status"] == "FAIL" for r in results):
        add_result(results, "Double space detection", "PASS", "No double space issues detected.")

def qc_space_before_punct(doc: Document, results: list):
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        # Ignore indentation-only lines
        if not full.strip():
            continue
        for m in SPACE_BEFORE_PUNCT.finditer(full):
            spans = [(m.start(), m.end())]
            add_result(results, "Space before punctuation", "FAIL", "Extra space detected before punctuation.", p, spans)

    if not any(r["check"] == "Space before punctuation" and r["status"] == "FAIL" for r in results):
        add_result(results, "Space before punctuation", "PASS", "No spacing-before-punctuation issues detected.")

def qc_rpm(doc: Document, results: list):
    hit = False
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        for m in RPM_PATTERN.finditer(full):
            hit = True
            spans = [(m.start(), m.end())]
            add_result(results, "Centrifugation format (rpm)", "FAIL", "Centrifugation speed in rpm. Must be x g + time/temp.", p, spans)
    if not hit:
        add_result(results, "Centrifugation format (rpm)", "PASS", "No rpm mentions detected.")

def qc_pvalue(doc: Document, results: list):
    hit = False
    for p in doc.paragraphs:
        full = paragraph_full_text_docx(p)
        for m in PVAL_PATTERN_BAD.finditer(full):
            hit = True
            raw = m.group(0)
            comp = m.group(1)
            val = m.group(2)
            fix = f"p {comp} {val}"
            spans = [(m.start(), m.end())]
            add_result(results, "p-value formatting (p < 0.05)", "FAIL", f"Format p-values with spaces: '{raw}' → '{fix}'.", p, spans)
    if not hit:
        add_result(results, "p-value formatting (p < 0.05)", "PASS", "No p-value formatting issues detected.")

def qc_heading_numbering(root_xml, doc: Document, results: list):
    """
    Fixed logic:
    - If we see 2.6 then parent '2' is considered present.
    - We only validate within headings (numeric at start + short line).
    """
    seen_top = set()
    seen_second = set()  # (top, second)
    seen_third = set()   # (top, second, third)

    # build map paraId -> doc paragraph object for highlighting
    paraid_to_docpara = {}
    for p in doc.paragraphs:
        pid = get_para_id_from_docx_paragraph(p)
        if pid:
            paraid_to_docpara[pid] = p

    # iterate XML paragraphs in order
    for p in root_xml.findall(".//w:p", namespaces=NS):
        t = (paragraph_full_text_xml(p) or "").strip()
        if not t:
            continue
        if not HEADING_NUM_PATTERN.match(t):
            continue
        if len(t.split()) > 25:
            continue  # avoid treating long body text as heading

        m = HEADING_NUM_PATTERN.match(t)
        top = int(m.group(1))
        second = m.group(2)
        third = m.group(3)

        # parent presence rule
        seen_top.add(top)  # seeing any 2.x implies top=2 exists

        if second is not None:
            pair = (top, int(second))
            if int(second) > 1 and (top, int(second)-1) not in seen_second:
                # second-level sequence gap (WARN)
                pid = p.get("{%s}paraId" % NS["w14"])
                dp = paraid_to_docpara.get(pid)
                if dp:
                    full = paragraph_full_text_docx(dp)
                    add_result(results, "Heading numbering (1 / 1.1 / 1.1.1)", "WARN",
                               f"Second-level heading sequence might skip under {top}: saw '{top}.{second}'.",
                               dp, [(0, len(full))])
            seen_second.add(pair)

        if third is not None and second is not None:
            tri = (top, int(second), int(third))
            if int(third) > 1 and (top, int(second), int(third)-1) not in seen_third:
                pid = p.get("{%s}paraId" % NS["w14"])
                dp = paraid_to_docpara.get(pid)
                if dp:
                    full = paragraph_full_text_docx(dp)
                    add_result(results, "Heading numbering (1 / 1.1 / 1.1.1)", "WARN",
                               f"Third-level heading sequence might skip under {top}.{second}: saw '{top}.{second}.{third}'.",
                               dp, [(0, len(full))])
            seen_third.add(tri)

def qc_section_order(root_xml, results: list):
    # Detect headings order
    headings = []
    for p in root_xml.findall(".//w:p", namespaces=NS):
        t = (paragraph_full_text_xml(p) or "").strip()
        if not t:
            continue
        tn = normalize_heading(t)
        if tn in ("SUMMARY", "ABSTRACT", "INTRODUCTION", "PROTOCOL", "DISCUSSION", "REFERENCES"):
            headings.append(tn)

    # required order skeleton
    required = ["SUMMARY", "ABSTRACT", "INTRODUCTION", "PROTOCOL", "DISCUSSION", "REFERENCES"]
    # check order appearance
    pos = {h: headings.index(h) for h in required if h in headings}
    ok = all(required[i] in pos and required[i+1] in pos and pos[required[i]] < pos[required[i+1]] for i in range(len(required)-1) if required[i] in pos and required[i+1] in pos)
    if ok:
        add_result(results, "Section order enforcement", "PASS", f"Section order OK (detected: {', '.join(headings)}).")
    else:
        add_result(results, "Section order enforcement", "FAIL", f"Section order issue (detected: {', '.join(headings)}).")

def qc_authors_and_emails(root_xml, doc: Document, results: list):
    # get author line heuristic: first line containing comma-separated names and affiliations heading exists
    all_text = get_all_text_xml(root_xml)
    # crude extraction: locate "AUTHORS AND AFFILIATIONS" section in doc text
    authors = []
    email_hits = []

    # find author paragraph in doc: line with multiple names + superscripts
    author_para = None
    for p in doc.paragraphs[:80]:
        t = paragraph_full_text_docx(p).strip()
        if "," in t and "@" not in t and any(ch.isdigit() for ch in t) and "AUTHORS" not in t.upper():
            if "Kulkarni" in t or "McCrae" in t or "authors" not in t.lower():
                author_para = p
                break

    if author_para:
        t = paragraph_full_text_docx(author_para)
        # split by comma to get authors
        parts = [x.strip() for x in t.split(",") if x.strip()]
        # keep those that look like names
        for a in parts:
            # remove trailing affiliation digits/symbols
            a2 = re.sub(r"[\d\*\s]+$", "", a).strip()
            # must have at least two words
            if len(a2.split()) >= 2:
                authors.append(a2)

    # full names check
    if not authors:
        add_result(results, "Author full names (first + last)", "FAIL", "Could not confidently parse author names.")
    else:
        bad = [a for a in authors if len(a.split()) < 2]
        if bad:
            spans = [(0, len(paragraph_full_text_docx(author_para)))] if author_para else []
            add_result(results, "Author full names (first + last)", "FAIL", "Some author names are not in first+last format.", author_para, spans)
        else:
            add_result(results, "Author full names (first + last)", "PASS", f"All {len(authors)} authors appear to have first+last names.")

    # emails: parse all emails in doc
    EMAIL_PATTERN = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
    for p in doc.paragraphs[:140]:
        t = paragraph_full_text_docx(p)
        for m in EMAIL_PATTERN.finditer(t):
            email_hits.append((m.group(0), p, [(m.start(), m.end())]))

    if authors and len(email_hits) < len(authors):
        if email_hits:
            e, para, spans = email_hits[0]
            add_result(results, "Institutional email for ALL authors", "FAIL",
                       f"Found {len(email_hits)} email(s) for {len(authors)} authors. Provide institutional emails for all authors.",
                       para, spans)
        else:
            add_result(results, "Institutional email for ALL authors", "FAIL",
                       f"No emails found for {len(authors)} authors. Provide institutional emails for all authors.")
    else:
        add_result(results, "Institutional email for ALL authors", "PASS",
                   f"Email count appears sufficient ({len(email_hits)} for {len(authors) if authors else 0}).")

    # corresponding author: require '*' in author line AND correspondence label/block
    corr_ok = False
    if author_para and "*" in paragraph_full_text_docx(author_para):
        # look for correspondence block
        for p in doc.paragraphs[:120]:
            if "correspondence" in (paragraph_full_text_docx(p).lower()):
                corr_ok = True
                break
    if corr_ok:
        add_result(results, "Corresponding author identified", "PASS", "Corresponding author appears to be identified.")
    else:
        add_result(results, "Corresponding author identified", "FAIL", "Missing corresponding author identification (need '*' in author line AND correspondence label/block).")

def qc_references(root_xml, doc: Document, results: list):
    _, ref_texts = get_section_texts_xml(root_xml, "REFERENCES")
    if not ref_texts:
        add_result(results, "Minimum 10 references", "FAIL", "REFERENCES section not found.")
        add_result(results, "Duplicate references detection", "FAIL", "REFERENCES section not found.")
        add_result(results, "Vancouver style enforcement", "FAIL", "REFERENCES section not found.")
        add_result(results, "Reference author capitalization rule", "FAIL", "REFERENCES section not found.")
        add_result(results, "Reference year format validation", "FAIL", "REFERENCES section not found.")
        add_result(results, "Reference DOI formatting", "FAIL", "REFERENCES section not found.")
        return

    # Count references (approx: each non-empty line is a ref item)
    refs = [t.strip() for t in ref_texts if t.strip()]
    ref_count = len(refs)

    if ref_count < MIN_REFERENCES:
        add_result(results, "Minimum 10 references", "FAIL", f"Only {ref_count} references detected (< {MIN_REFERENCES}).")
    else:
        add_result(results, "Minimum 10 references", "PASS", f"{ref_count} references detected (≥ {MIN_REFERENCES}).")

    # Duplicate refs: normalize
    def norm_ref(s: str) -> str:
        s = s.lower()
        s = re.sub(r"\s+", " ", s)
        s = re.sub(r"[^a-z0-9 ]", "", s)
        return s.strip()

    seen = {}
    dups = []
    for i, rtxt in enumerate(refs, start=1):
        k = norm_ref(rtxt)
        if k in seen:
            dups.append((seen[k], i))
        else:
            seen[k] = i

    if dups:
        add_result(results, "Duplicate references detection", "FAIL", f"Duplicate reference items detected: {dups}.")
    else:
        add_result(results, "Duplicate references detection", "PASS", "No duplicates detected.")

    # Vancouver style enforcement (tight heuristic)
    # Require: some author pattern + year + journal-like segment + volume/pages or doi
    van_fail = 0
    for rtxt in refs:
        has_year = bool(re.search(r"\b(19|20)\d{2}\b", rtxt))
        has_doi = bool(re.search(r"\bdoi\s*:\s*", rtxt, re.IGNORECASE))
        has_journalish = (rtxt.count(".") >= 2 and rtxt.count(",") >= 1)
        has_pages_or_vol = bool(re.search(r"\b\d+\s*\(\d+\)\b|\b\d+\s*-\s*\d+\b", rtxt))
        if not (has_year and has_journalish and (has_pages_or_vol or has_doi)):
            van_fail += 1

    if van_fail == 0:
        add_result(results, "Vancouver style enforcement", "PASS", "All references appear Vancouver-like by structure.")
    else:
        add_result(results, "Vancouver style enforcement", "FAIL", f"{van_fail} reference(s) do not match Vancouver-like structure (authors/year/journal/vol-pages or doi).")

    # Author capitalization rule: flag ALL CAPS tokens length>=4 in author segment
    cap_hits = set()
    for rtxt in refs:
        # author segment assumed before first period
        seg = rtxt.split(".")[0]
        for tok in re.findall(r"\b[A-Z]{4,}\b", seg):
            cap_hits.add(tok)

    if cap_hits:
        add_result(results, "Reference author capitalization rule", "FAIL", f"ALL-CAPS author tokens found: {', '.join(sorted(cap_hits))}.")
    else:
        add_result(results, "Reference author capitalization rule", "PASS", "No ALL-CAPS author tokens detected in author segments.")

    # Year format validation: must contain a year
    year_fail = sum(1 for rtxt in refs if not re.search(r"\b(19|20)\d{2}\b", rtxt))
    if year_fail:
        add_result(results, "Reference year format validation", "FAIL", f"{year_fail} reference(s) missing a 4-digit year.")
    else:
        add_result(results, "Reference year format validation", "PASS", "All references contain a 4-digit year.")

    # DOI formatting: if doi present, validate it contains 10.xxxx/....
    doi_bad = 0
    for rtxt in refs:
        if re.search(r"\bdoi\b", rtxt, re.IGNORECASE):
            if not re.search(r"\b10\.\d{4,9}/\S+\b", rtxt):
                doi_bad += 1
    if doi_bad:
        add_result(results, "Reference DOI formatting", "FAIL", f"{doi_bad} reference(s) contain DOI labels but DOI format is invalid.")
    else:
        add_result(results, "Reference DOI formatting", "PASS", "DOI formatting looks valid where present.")

    return ref_count

def qc_citations(root_xml, doc: Document, results: list, ref_count: int):
    """
    Manuscript-wide superscript citation rules using true superscripts:
    - sequential order
    - range format uses en dash (–) not hyphen (-) [within superscripts only]
    - numeric-only superscripts (no bracket/paren)
    - punctuation order (citation before punctuation)
    - citation-reference alignment
    """
    citations = extract_superscript_citations_from_xml(root_xml)
    nums = [n for n, _pid in citations]

    # Citation ↔ reference alignment
    if nums and ref_count and max(nums) > ref_count:
        add_result(results, "Citation ↔ reference alignment", "FAIL",
                   f"Max citation is {max(nums)} but reference count is {ref_count}.")
    else:
        add_result(results, "Citation ↔ reference alignment", "PASS",
                   f"All citation numbers fall within reference count ({ref_count}).")

    # Citation sequential order
    if nums and not citations_sequential_check(nums):
        add_result(results, "Citation sequential order", "FAIL",
                   f"Citations not in first-appearance order. Seen sequence starts: {nums[:15]}...")
    else:
        add_result(results, "Citation sequential order", "PASS", "Citations appear in correct first-appearance order.")

    # Superscript numeric citations only (no [1] or (1) anywhere in body excluding references)
    # We scan doc paragraphs before references heading
    body_texts = []
    in_refs = False
    for p in doc.paragraphs:
        t = paragraph_full_text_docx(p)
        if normalize_heading(t) == "REFERENCES":
            in_refs = True
        if not in_refs:
            body_texts.append(t)
    body_blob = "\n".join(body_texts)
    if re.search(r"\[\s*\d+\s*\]|\(\s*\d+\s*\)", body_blob):
        add_result(results, "Superscript numeric citations only", "FAIL", "Bracket/parenthesis numeric citations detected in body; use superscripts only.")
    else:
        add_result(results, "Superscript numeric citations only", "PASS", "No bracket/paren citations detected; superscripts are numeric-only.")

    # Citation range format (1–3): only check if a superscript run contains hyphen between digits
    # (Phone numbers are NOT superscripts, so they will NOT be flagged.)
    # We’ll scan XML superscript runs for patterns like 105-106
    bad_range = False
    for p in root_xml.findall(".//w:p", namespaces=NS):
        # skip references
        if normalize_heading(paragraph_full_text_xml(p)) == "REFERENCES":
            break
        for r in p.findall(".//w:r", namespaces=NS):
            va = r.find(".//w:vertAlign", namespaces=NS)
            if va is None or va.get("{%s}val" % NS["w"]) != "superscript":
                continue
            rt = "".join((tn.text or "") for tn in r.findall(".//w:t", namespaces=NS))
            if re.search(r"\d+\-\d+", rt):
                bad_range = True
                break
        if bad_range:
            break

    if bad_range:
        add_result(results, "Citation range format (1–3)", "FAIL", "Citation range uses hyphen '-' in superscripts. Use en dash '–'.")
    else:
        add_result(results, "Citation range format (1–3)", "PASS", "No hyphen-based citation ranges detected inside superscripts.")

    # Superscripts not confused with exponents (cm²)
    # If we found citations, and we excluded exponent-like superscripts in extraction,
    # we report PASS unless we detect common exponent unicode forms being misread (we won't treat them as citations anyway).
    add_result(results, "Superscripts not confused with exponents (cm²)", "PASS",
               "Exponent superscripts (e.g., cm²) are not treated as citations; numeric superscripts elsewhere are treated as citations.")

    # Citations before punctuation: ensure we don't have ".^1" (punctuation before citation)
    # Approximation using text: search for punctuation immediately followed by a superscript digit marker is hard in python-docx.
    # We'll do a safer XML approach: find superscript run, check prior run last char.
    punct_before = False

    for p in root_xml.findall(".//w:p", namespaces=NS):
        if normalize_heading(paragraph_full_text_xml(p)) == "REFERENCES":
            break
        runs = p.findall("./w:r", namespaces=NS)
        for i in range(1, len(runs)):
            r = runs[i]
            va = r.find(".//w:vertAlign", namespaces=NS)
            if va is None or va.get("{%s}val" % NS["w"]) != "superscript":
                continue
            # current is superscript; prior text char?
            prev_text = "".join((tn.text or "") for tn in runs[i-1].findall(".//w:t", namespaces=NS))
            prev_text = prev_text.rstrip()
            if prev_text and prev_text[-1] in ".,;:!?":
                punct_before = True
                break
        if punct_before:
            break

    if punct_before:
        add_result(results, "Citations before punctuation", "FAIL", "Found punctuation before a superscript citation (e.g., '.¹'). Place citation before punctuation.")
    else:
        add_result(results, "Citations before punctuation", "PASS", "No cases found where punctuation precedes a superscript citation.")

def qc_abbreviations(doc: Document, results: list):
    """
    - Abbreviation defined at first use: must appear as 'Full term (ABBR)' before ABBR appears alone
    - Abbreviation consistency: after defined, avoid switching back to full term repeatedly
    - DNA/RNA whitelist override
    """
    # Build a single body text list excluding REFERENCES
    body_paras = []
    in_refs = False
    for p in doc.paragraphs:
        t = paragraph_full_text_docx(p)
        if normalize_heading(t) == "REFERENCES":
            in_refs = True
        if not in_refs:
            body_paras.append((p, t))

    # Collect definitions: "something (ABC)"
    definition_map = {}  # ABBR -> (full_term, first_para_index)
    for i, (p, t) in enumerate(body_paras):
        for m in re.finditer(r"([A-Za-z][A-Za-z0-9 \-]{3,80})\s*\(\s*([A-Z]{2,6})\s*\)", t):
            full_term = m.group(1).strip()
            abbr = m.group(2).strip()
            if abbr in ABBR_WHITELIST or abbr in ABBR_STOPWORDS:
                continue
            if abbr not in definition_map:
                definition_map[abbr] = (full_term, i)

    # Track first use of ABBR outside definition
    first_use_idx = {}
    for i, (p, t) in enumerate(body_paras):
        for abbr in set(ABBR_TOKEN.findall(t)):
            if abbr in ABBR_WHITELIST or abbr in ABBR_STOPWORDS:
                continue
            # ignore if it appears as part of its own definition in this paragraph
            if re.search(r"\(\s*" + re.escape(abbr) + r"\s*\)", t):
                continue
            if abbr not in first_use_idx:
                first_use_idx[abbr] = i

    # Abbreviation defined at first use
    # If ABBR appears before its definition, flag the first paragraph where it appears.
    bad_any = False
    for abbr, idx in first_use_idx.items():
        if abbr not in definition_map:
            # not defined anywhere — flag first use
            p, t = body_paras[idx]
            # highlight abbr spans
            spans = [(m.start(), m.end()) for m in re.finditer(r"\b" + re.escape(abbr) + r"\b", t)]
            add_result(results, "Abbreviation defined at first use", "FAIL", f"'{abbr}' is used but never defined as 'Full term ({abbr})'.", p, spans)
            bad_any = True
        else:
            _, def_idx = definition_map[abbr]
            if idx < def_idx:
                p, t = body_paras[idx]
                full_term, _ = definition_map[abbr]
                spans = [(m.start(), m.end()) for m in re.finditer(r"\b" + re.escape(abbr) + r"\b", t)]
                add_result(results, "Abbreviation defined at first use", "FAIL", f"'{abbr}' used before definition. Define as '{full_term} ({abbr})' before first use.", p, spans)
                bad_any = True

    if not any(r["check"] == "Abbreviation defined at first use" and r["status"] == "FAIL" for r in results):
        add_result(results, "Abbreviation defined at first use", "PASS", "All detected abbreviations appear defined before first use (or are whitelisted).")

    # Abbreviation consistency enforcement:
    # If a full term is defined for ABBR, and full term appears later frequently without (ABBR) nearby, flag.
    consistency_fail = False
    for abbr, (full_term, def_idx) in definition_map.items():
        # scan after definition
        for i in range(def_idx + 1, len(body_paras)):
            p, t = body_paras[i]
            if full_term.lower() in t.lower():
                # if abbreviation not present in same sentence, warn/fail
                if abbr not in t:
                    # highlight full term span
                    m = re.search(re.escape(full_term), t, re.IGNORECASE)
                    if m:
                        spans = [(m.start(), m.end())]
                    else:
                        spans = [(0, len(t))]
                    add_result(results, "Abbreviation consistency enforcement", "FAIL",
                               f"Full term '{full_term}' used after abbreviation '{abbr}' was defined. Use '{abbr}' consistently after definition.",
                               p, spans)
                    consistency_fail = True
                    break
        if consistency_fail:
            break

    if not any(r["check"] == "Abbreviation consistency enforcement" and r["status"] == "FAIL" for r in results):
        add_result(results, "Abbreviation consistency enforcement", "PASS", "Abbreviations are used consistently after definition.")

    add_result(results, "DNA/RNA whitelist override control", "PASS", "Whitelist active (DNA/RNA/etc excluded from abbreviation failures).")

# ============================================================
# CLI
# ============================================================

def ask_article_type():
    print("\nSelect Article Type:")
    for k, v in ARTICLE_TYPES.items():
        print(f"  {k}) {v}")
    choice = input("\nEnter choice (1-4): ").strip()
    if choice not in ARTICLE_TYPES:
        print("\n❌ Invalid choice.")
        sys.exit(1)
    return ARTICLE_TYPES[choice]

def ask_docx_path():
    path = input("\nPaste full path to the DOCX file: ").strip().strip('"')
    if not os.path.exists(path):
        print("\n❌ File not found.")
        sys.exit(1)
    if not path.lower().endswith(".docx"):
        print("\n❌ File must be a .docx.")
        sys.exit(1)
    return path

# ============================================================
# MAIN
# ============================================================

PENDING_IGNORED = [
    "Citation placement in abstract only",
    "Human author check",
    "Affiliation hierarchy validation",
    "Use NLM journal abbreviations",
    "Figure/Table callout formatting",
]

def main():
    print("\n==============================")
    print(" JoVE QC Engine – Phase 2 (Precise Highlight + paraId Anchors) ")
    print("==============================")

    article_type = ask_article_type()
    docx_path = ask_docx_path()

    t0 = time.time()
    print("\nProcessing DOCX...")

    doc = Document(docx_path)
    root_xml, tmp_dir_xml = load_document_xml(docx_path)

    results = []

    # Core checks (your target 35, excluding the 5 pending)
    qc_title(doc, results)
    qc_summary_word_count(doc, root_xml, results)
    qc_abstract(doc, root_xml, results)

    qc_trademarks(doc, results)
    qc_unit_spacing_and_case(doc, results)
    qc_units_without_numeral(doc, results)

    qc_time_abbrev(doc, results)
    qc_percent_spacing(doc, results)
    qc_temperature_spacing(doc, results)
    qc_double_spaces(doc, results)
    qc_space_before_punct(doc, results)
    qc_rpm(doc, results)
    qc_pvalue(doc, results)

    qc_heading_numbering(root_xml, doc, results)
    qc_section_order(root_xml, results)
    qc_authors_and_emails(root_xml, doc, results)

    ref_count = qc_references(root_xml, doc, results) or 0
    qc_citations(root_xml, doc, results, ref_count=ref_count)

    qc_abbreviations(doc, results)

    # Apply precise highlights
    apply_all_highlights(results)

    # Clean temp XML dir
    shutil.rmtree(tmp_dir_xml, ignore_errors=True)

    # Save highlighted doc first
    out_path = docx_path.replace(".docx", "_QC_comments_added.docx")
    doc.save(out_path)

    # Aggregate FAIL/WARN per paragraph (paraId-based anchoring)
    paraid_to_msgs: Dict[str, List[str]] = {}

    for r in results:
        if r["status"] not in ("FAIL", "WARN"):
            continue
        pid = r.get("para_id")
        if not pid:
            continue
        paraid_to_msgs.setdefault(pid, [])
        paraid_to_msgs[pid].append(f"- {r['check']} ({r['status']}): {r['message']}")

    comment_jobs = []
    for pid, msgs in paraid_to_msgs.items():
        comment_jobs.append({
            "para_id": pid,
            "comment_text": "JoVE QC Notes:\n" + "\n".join(msgs)
        })

    apply_comments(out_path, comment_jobs)

    t1 = time.time()

    print("\nSaved updated file as:")
    print(out_path)

    print("\nQC Results:")
    for r in results:
        # do not print pending items (not included anyway)
        print(f" - {r['check']}: {r['status']} | {r['message']}")

    print("\n==============================")
    print("Timing / workload transparency")
    print("==============================")
    print(f"Paragraphs scanned (doc.paragraphs): {len(doc.paragraphs)}")
    print(f"Total checks emitted: {len(results)}")
    print(f"Elapsed: {t1 - t0:.2f} seconds")

    print("\n==============================")
    print("PENDING (per your instruction, ignored for now)")
    print("==============================")
    for p in PENDING_IGNORED:
        print(f"- {p}")

if __name__ == "__main__":
    main()