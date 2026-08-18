"""
summary_creator.py
──────────────────
Reads raw QC command-prompt output, consolidates all FAIL lines
into one message per unique check, prints a console summary, and
generates a formatted Word document for the author.

Requires:  pip install python-docx

USAGE (standalone — pipe from CMD):
    python qc_engine.py manuscript.docx | python summary_creator.py

USAGE (called from master engine):
    from summary_creator import create_summary_doc, parse_qc_output, print_console_summary
    create_summary_doc(raw_qc_output, manuscript_path="C:/path/to/file.docx")
"""

import re
import sys
import os
from collections import OrderedDict
from datetime import datetime

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ================================================================
#  RULES DICTIONARY
#  Maps check name (exactly as printed in CMD) -> friendly message.
#  Any check NOT listed here auto-falls back to the raw QC message.
# ================================================================
RULES = {

    # STRUCTURE & METADATA
    "S1.X Section Heading Formatting":
        "Update section headings to match JoVE standard terminology "
        "(e.g., 'Figure Legends' must be renamed 'FIGURE AND TABLE LEGENDS').",
    "Title <=150 characters":
        "Shorten the title to 150 characters or fewer.",
    "Title must avoid abbreviations":
        "Remove all abbreviations from the title.",
    "Summary length 10-50 words":
        "Add a SUMMARY section. It must be 10-50 words in length.",
    "Abstract boundary leak":
        "The Abstract is exceeding logical limits - a required section heading "
        "immediately following the Abstract is missing or incorrectly formatted. "
        "Ensure all subsequent section headings (e.g., INTRODUCTION) are present "
        "and correctly styled.",
    "Abstract paragraph format":
        "Remove all subheadings from inside the Abstract (e.g., Purpose, Methods, "
        "Results, Conclusion, Keywords). The Abstract must be a single plain paragraph.",
    "Section order enforcement":
        "Manuscript is missing one or more required JoVE sections. Ensure all of the "
        "following are present in order: AFFILIATIONS, SUMMARY, INTRODUCTION, "
        "PROTOCOL, RESULTS, DISCUSSION, DISCLOSURES.",
    "Author full names":
        "Provide full names (First Last) for all authors. "
        "Note: Affiliations section was not detected.",
    "Academic degrees on author line":
        "Remove all academic degrees (e.g., MD, PhD, MSc) from the author line.",
    "Institutional email for ALL authors (1:1 minimum)":
        "Each author must have one institutional email address. Verify the "
        "Affiliations section is present and each author is listed with an email.",
    "Email section separation (Co-authors vs Corresponding)":
        "Separate co-author emails and corresponding author emails into "
        "clearly labelled distinct sections.",
    "Corresponding author identified":
        "Identify the corresponding author with an asterisk (*) and a "
        "matching label. Note: Affiliations section was not detected.",
    "Ethical statement placement (below PROTOCOL)":
        "Place the unnumbered ethical approval statement immediately "
        "below the PROTOCOL heading.",
    "Figure/Table Legends Format":
        "Correct the format of Figure/Table legends to match JoVE requirements.",
    "Introduction length (150-1,500 words)":
        "Add an INTRODUCTION section. It must be 150-1,500 words in length.",
    "Introduction paragraph count (>=2 paragraphs)":
        "The Introduction must contain at least 2 paragraphs.",
    "Data Availability links":
        "Provide a direct URL or DOI to a public data repository. "
        "'Available upon request' is not permitted.",
    "Review and Perspectives length (1,000-3,500 words)":
        "Adjust the Review/Perspectives section to fall within 1,000-3,500 words.",
    "Conclusions length (100-400 words)":
        "Adjust the Conclusions section to fall within 100-400 words.",

    # UNITS & OPERATORS
    "Unit spacing":
        "Add a space between all numerals and their units throughout the manuscript "
        "(e.g., '37 \u00b0C' not '37\u00b0C', '10 mL' not '10mL').",
    "Unit case normalization":
        "Correct unit capitalisation throughout. Use: mL, \u00b5g, nM, mM, \u00b5M, h, min, s. "
        "Do not spell out units after a numeral (e.g., 'h' not 'hours', "
        "'min' not 'minutes', 's' not 'seconds').",
    "Units written in full after numeral":
        "Abbreviate all units that follow a numeral (e.g., '5 mL' not '5 milliliters').",
    "Percent spacing":
        "Remove spaces before percent signs throughout (e.g., '5%' not '5 %').",
    "Temperature formatting":
        "Format all temperatures with a space before the degree symbol "
        "(e.g., '37 \u00b0C' not '37\u00b0C'). Apply this correction throughout the manuscript.",
    "Time abbreviations":
        "Replace all written-out time units with standard abbreviations: "
        "'h' for hours, 'min' for minutes, 's' for seconds. "
        "Apply this correction throughout the entire manuscript.",
    "Definition operator spacing":
        "Ensure spaces surround mathematical operators used in definitions "
        "(e.g., 'p < 0.05' not 'p<0.05').",
    "P-Value Format":
        "Italicise the letter 'p' for all p-values throughout the manuscript.",
    "En-dash for numeric ranges":
        "Replace all hyphens (-) and the word 'to' with an en dash (\u2013) for every "
        "numeric range in the manuscript (e.g., '1\u201310' not '1-10' or '1 to 10').",
    "Operator spacing (entity modifier)":
        "Remove the space after operators that act as modifiers before a value "
        "(e.g., '>90%' not '> 90%', '<0.01' not '< 0.01').",
    "Chemical dot notation (use middle dot)":
        "Use middle dots (\u00b7) for all chemical adducts and hydrates.",
    "Magnification":
        "Format magnification with no space between the number and the \u00d7 symbol "
        "(e.g., '100\u00d7' not '100 \u00d7').",
    "Slash unit formatting":
        "Standardise all ratio and slash units (e.g., \u00b5g/mL).",
    "Centrifugation format":
        "Convert all centrifugation speeds from rpm to \u00d7 g (relative centrifugal "
        "force). Apply this correction everywhere rpm appears in the manuscript.",
    "Trademark symbol":
        "Remove all trademark (\u2122) and registered (\u00ae) symbols from the manuscript.",

    # TYPOGRAPHY & HYGIENE
    "Double spaces detected":
        "Remove all consecutive double spaces throughout. Replace with a single space.",
    "Space before punctuation":
        "Remove spaces before punctuation marks and closing brackets throughout.",
    "Missing space after punctuation":
        "Add a single space after all punctuation marks (commas, colons, semicolons) "
        "and after all sentence-ending periods throughout.",
    "Missing space after period":
        "Add a space after all sentence-ending periods throughout.",
    "Centrifugation rpm format":
        "Convert centrifugation speeds to \u00d7 g (RCF). If RCF is unavailable, "
        "use lowercase 'rpm' with a space (e.g., '3000 rpm').",
    "Figure callout formatting":
        "Use full-word figure callouts (e.g., 'Figure 1') instead of abbreviations.",
    "Table callout formatting":
        "Use full-word table callouts (e.g., 'Table 1') instead of abbreviations.",
    "Commercial/proprietary term capitalization":
        "Ensure correct capitalisation for all commercial brand names "
        "(e.g., Milli-Q, Invitrogen, Thermo Fisher).",
    "Repeated word":
        "Remove accidentally repeated words throughout (e.g., 'the the').",
    "Protocol lettered pointers":
        "Replace all alphabetical or Roman numeral step pointers in the Protocol "
        "with decimal numbering (e.g., 1., 1.1, 1.1.1).",

    # CITATIONS
    "Superscript numeric citations only":
        "Convert all bracket-style citations (e.g., [1], [2,3]) to superscript "
        "numeric format throughout the manuscript.",
    "Abstract contains NO citations":
        "Remove all citations from the Abstract section.",
    "Citations before punctuation":
        "Move all superscript citations to before/outside punctuation marks.",
    "Citation format (No spaces)":
        "Remove spaces within citation clusters (e.g., use \u00b9\u02d2\u00b2 not \u00b9 , \u00b2).",
    "Citation range format (1-3)":
        "Use en dashes for citation ranges (e.g., \u00b9\u207b\u00b3).",
    "Citation sequential order":
        "Renumber all citations in strict sequential order of first appearance "
        "(1, 2, 3...). Ensure the reference list matches.",
    "Citation \u2194 reference alignment":
        "Ensure every cited number corresponds to an entry in the References list "
        "and vice versa.",

    # REFERENCES
    "REFERENCE_RULE":
        "Reformat all references to strict Vancouver style: "
        "Author(s). Title. Journal Abbrev. Year;Volume(Issue):Pages. "
        "Ensure sequential numbering with no gaps.",
    "Minimum references requirement not met":
        "The manuscript must contain a minimum of 10 references.",

    # PROTOCOL
    "Protocol section presence":
        "A PROTOCOL section is required. Ensure the heading reads exactly 'PROTOCOL' "
        "(all caps). All protocol formatting checks are blocked until this is resolved.",
    "Protocol step pointers must be numeric":
        "Use decimal numbering for all protocol steps (e.g., 1., 1.1, 1.1.1). "
        "Remove all letters, bullets, or auto-formatting.",
    "Protocol step spacing":
        "Ensure exactly one blank line exists between consecutive protocol steps.",
    "Protocol step numbering consistency":
        "Check the protocol decimal hierarchy for gaps or out-of-order step numbers.",
}


# ================================================================
#  SECTION GROUPING
# ================================================================
SECTION_ORDER = [
    "Structure & Metadata",
    "Units & Operators",
    "Typography & Text Hygiene",
    "Citations",
    "References",
    "Protocol",
    "Other",
]

CHECK_TO_SECTION: dict = {
    # Structure & Metadata (was S1.x)
    "Section Heading Formatting":                               "Structure & Metadata",
    "Title <=150 characters":                                   "Structure & Metadata",
    "Title ≤150 characters":                                    "Structure & Metadata",
    "Title must avoid abbreviations":                           "Structure & Metadata",
    "Summary length 10-50 words":                               "Structure & Metadata",
    "Summary length 10–50 words":                               "Structure & Metadata",
    "Summary boundary leak":                                    "Structure & Metadata",
    "Abstract length 150-300 words":                            "Structure & Metadata",
    "Abstract length 150–300 words":                            "Structure & Metadata",
    "Abstract boundary leak":                                   "Structure & Metadata",
    "Abstract paragraph format":                                "Structure & Metadata",
    "Section order enforcement":                                "Structure & Metadata",
    "Author full names":                                        "Structure & Metadata",
    "Academic degrees on author line":                          "Structure & Metadata",
    "Institutional email for ALL authors (1:1 minimum)":        "Structure & Metadata",
    "Email section separation (Co-authors vs Corresponding)":   "Structure & Metadata",
    "Corresponding author identified":                          "Structure & Metadata",
    "Ethical statement placement (below PROTOCOL)":             "Structure & Metadata",
    "Figure/Table Legends Format":                              "Structure & Metadata",
    "Introduction length (150-1,500 words)":                    "Structure & Metadata",
    "Introduction length (150–1,500 words)":                    "Structure & Metadata",
    "Introduction paragraph count (>=2 paragraphs)":            "Structure & Metadata",
    "Introduction paragraph count (≥2 paragraphs)":             "Structure & Metadata",
    "Introduction boundary leak":                               "Structure & Metadata",
    "Data Availability links":                                  "Structure & Metadata",
    "Review and Perspectives length (1,000-3,500 words)":       "Structure & Metadata",
    "Review and Perspectives length (1,000–3,500 words)":       "Structure & Metadata",
    "Review and Perspectives boundary leak":                    "Structure & Metadata",
    "Conclusions length (100-400 words)":                       "Structure & Metadata",
    "Conclusions length (100–400 words)":                       "Structure & Metadata",
    "Conclusions boundary leak":                                "Structure & Metadata",
    # Units & Operators (was U2.x)
    "Unit spacing":                                             "Units & Operators",
    "Unit case normalization":                                  "Units & Operators",
    "Units written in full after numeral":                      "Units & Operators",
    "Percent spacing":                                          "Units & Operators",
    "Temperature formatting":                                   "Units & Operators",
    "Time abbreviations":                                       "Units & Operators",
    "Definition operator spacing":                              "Units & Operators",
    "P-Value Format":                                           "Units & Operators",
    "p-value formatting":                                       "Units & Operators",
    "En-dash for numeric ranges":                               "Units & Operators",
    "Operator spacing (entity modifier)":                       "Units & Operators",
    "Chemical dot notation (use middle dot)":                   "Units & Operators",
    "Magnification":                                            "Units & Operators",
    "Slash unit formatting":                                    "Units & Operators",
    "Centrifugation format":                                    "Units & Operators",
    "Trademark symbol":                                         "Units & Operators",
    # Typography & Text Hygiene (was S3.x)
    "Double spaces detected":                                   "Typography & Text Hygiene",
    "Space before punctuation":                                 "Typography & Text Hygiene",
    "Missing space after punctuation":                          "Typography & Text Hygiene",
    "Missing space after period":                               "Typography & Text Hygiene",
    "Centrifugation rpm format":                                "Typography & Text Hygiene",
    "Figure callout formatting":                                "Typography & Text Hygiene",
    "Table callout formatting":                                 "Typography & Text Hygiene",
    "Commercial/proprietary term capitalization":               "Typography & Text Hygiene",
    "Repeated word":                                            "Typography & Text Hygiene",
    "Protocol lettered pointers":                               "Typography & Text Hygiene",
    # Citations
    "Superscript numeric citations only":                       "Citations",
    "Abstract contains NO citations":                           "Citations",
    "Citations before punctuation":                             "Citations",
    "Citation format (No spaces)":                              "Citations",
    "Citation range format (1-3)":                              "Citations",
    "Citation sequential order":                                "Citations",
    "Citation ↔ reference alignment":                           "Citations",
    # References
    "REFERENCE_RULE":                                           "References",
    "Minimum references requirement not met":                   "References",
    # Protocol (was P7.x)
    "Protocol section presence":                                "Protocol",
    "Protocol step pointers must be numeric":                   "Protocol",
    "Protocol step spacing":                                    "Protocol",
    "Protocol step numbering consistency":                      "Protocol",
    "Ethical statement":                                        "Protocol",
}


def _get_section(check_name: str) -> str:
    """Map a (prefix-stripped) check name to its display section."""
    if check_name in CHECK_TO_SECTION:
        return CHECK_TO_SECTION[check_name]
    # Partial-match fallback for minor wording variants
    cl = check_name.lower()
    for key, section in CHECK_TO_SECTION.items():
        if key.lower() in cl or cl in key.lower():
            return section
    return "Other"


# ================================================================
#  PARSER
# ================================================================
def parse_qc_output(raw_output: str) -> list:
    seen = OrderedDict()
    for line in raw_output.splitlines():
        line = line.strip(" -\t")
        if ": FAIL |" not in line:
            continue
        match = re.match(r"(.+?):\s+FAIL\s+\|\s+(.+)", line)
        if not match:
            continue
        check_name  = match.group(1).strip()
        raw_message = match.group(2).strip()
        if check_name not in seen:
            seen[check_name] = raw_message
    results = []
    for check_name, raw_message in seen.items():
        results.append({
            "check":   check_name,
            "section": _get_section(check_name),
            "message": RULES.get(check_name, raw_message),
        })
    return results


# ================================================================
#  XML / FORMATTING HELPERS
# ================================================================
C_DARK_BLUE  = RGBColor(0x1F, 0x4E, 0x79)
C_MID_BLUE   = RGBColor(0x2E, 0x75, 0xB6)
C_LIGHT_BLUE = RGBColor(0xD6, 0xE4, 0xF0)
C_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
C_BODY       = RGBColor(0x1A, 0x1A, 0x1A)
C_MUTED      = RGBColor(0x55, 0x55, 0x55)
C_FOOTER_CLR = RGBColor(0x77, 0x77, 0x77)


def _set_cell_bg(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)


def _set_cell_borders(cell, color="CCCCCC", size="4"):
    tcPr    = cell._tc.get_or_add_tcPr()
    tcBords = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"),   "single")
        el.set(qn("w:sz"),    size)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        tcBords.append(el)
    tcPr.append(tcBords)


def _set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    mar  = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom),
                      ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"),    str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _set_col_width(cell, width_dxa: int):
    tcPr = cell._tc.get_or_add_tcPr()
    tcW  = OxmlElement("w:tcW")
    tcW.set(qn("w:w"),    str(width_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.insert(0, tcW)


def _apply_col_widths(table, widths):
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            _set_col_width(cell, widths[i])


def _banner_para(doc, text, bg_hex, font_color, font_pt,
                 bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
                 space_before=0, space_after=0):
    p   = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  bg_hex)
    pPr.append(shd)
    run = p.add_run(text)
    run.bold           = bold
    run.font.size      = Pt(font_pt)
    run.font.color.rgb = font_color
    run.font.name      = "Arial"
    return p


def _section_heading(doc, text):
    p   = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after  = Pt(4)
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "8")
    bot.set(qn("w:space"), "4")
    bot.set(qn("w:color"), "2E75B6")
    pBdr.append(bot)
    pPr.append(pBdr)
    run = p.add_run(text)
    run.bold           = True
    run.font.size      = Pt(13)
    run.font.color.rgb = C_DARK_BLUE
    run.font.name      = "Arial"


def _header_row(table):
    row = table.rows[0]
    for cell, label in zip(row.cells, ["#", "Check", "Required Action"]):
        _set_cell_bg(cell, "1F4E79")
        _set_cell_borders(cell, color="2E75B6", size="6")
        _set_cell_margins(cell)
        run = cell.paragraphs[0].add_run(label)
        run.bold           = True
        run.font.size      = Pt(10)
        run.font.color.rgb = C_WHITE
        run.font.name      = "Arial"


def _issue_row(table, idx, check, message):
    row = table.add_row()

    # Index cell
    c0 = row.cells[0]
    _set_cell_bg(c0, "D6E4F0")
    _set_cell_borders(c0)
    _set_cell_margins(c0)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p0.add_run(str(idx))
    r0.bold = True
    r0.font.size = Pt(9)
    r0.font.color.rgb = C_DARK_BLUE
    r0.font.name = "Arial"

    # Check cell
    c1 = row.cells[1]
    _set_cell_bg(c1, "F2F2F2")
    _set_cell_borders(c1)
    _set_cell_margins(c1)
    r1 = c1.paragraphs[0].add_run(check)
    r1.bold = True
    r1.font.size = Pt(8)
    r1.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    r1.font.name = "Arial"

    # Message cell
    c2 = row.cells[2]
    _set_cell_borders(c2)
    _set_cell_margins(c2, left=160)
    r2 = c2.paragraphs[0].add_run(message)
    r2.font.size = Pt(9)
    r2.font.color.rgb = C_BODY
    r2.font.name = "Arial"


# ================================================================
#  MAIN WORD DOC BUILDER
# ================================================================
def create_summary_doc(raw_qc_output: str,
                       manuscript_path: str = "",
                       output_dir: str = "") -> str:
    issues = parse_qc_output(raw_qc_output)
    if not issues:
        print("[summary_creator] No FAIL lines found — no summary doc created.")
        return ""

    # Output path
    manuscript_name = ""
    if manuscript_path:
        manuscript_name = os.path.splitext(os.path.basename(manuscript_path))[0]
        if not output_dir:
            output_dir = os.path.dirname(os.path.abspath(manuscript_path))
    if not output_dir:
        output_dir = os.getcwd()

    timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name   = (f"{manuscript_name}_AuthorSummary_{timestamp}.docx"
                   if manuscript_name else f"AuthorSummary_{timestamp}.docx")
    output_path = os.path.join(output_dir, base_name)

    # Group issues by section
    grouped = OrderedDict((s, []) for s in SECTION_ORDER)
    for item in issues:
        grouped[item["section"]].append(item)

    doc = Document()

    # Page margins
    for sec in doc.sections:
        sec.top_margin    = Inches(1)
        sec.bottom_margin = Inches(1)
        sec.left_margin   = Inches(1)
        sec.right_margin  = Inches(1)

    # Banner header
    _banner_para(doc, " ", "1F4E79", C_WHITE, 4)
    _banner_para(doc, "AUTHOR REVISION SUMMARY", "1F4E79", C_WHITE, 18,
                 bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _banner_para(doc,
                 f"Manuscript: {manuscript_name}" if manuscript_name
                 else "JoVE Manuscript QC Report",
                 "1F4E79", C_LIGHT_BLUE, 11,
                 align=WD_ALIGN_PARAGRAPH.CENTER)
    _banner_para(doc,
                 f"Generated: {datetime.now().strftime('%d %B %Y, %H:%M')}   |   "
                 f"Total unique issues: {len(issues)}",
                 "1F4E79", C_LIGHT_BLUE, 9,
                 align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

    # Intro note
    intro = doc.add_paragraph()
    intro.paragraph_format.space_before = Pt(10)
    intro.paragraph_format.space_after  = Pt(6)
    run = intro.add_run(
        "The following issues were detected during automated QC. Each item below "
        "represents a unique rule violation. Please address all points before resubmitting."
    )
    run.italic         = True
    run.font.size      = Pt(9)
    run.font.color.rgb = C_MUTED
    run.font.name      = "Arial"

    # Column widths in DXA (1 inch = 1440 DXA; total = 9360 = 6.5 inches)
    col_widths = [480, 2160, 6720]
    global_idx = 1

    for sec_name, sec_issues in grouped.items():
        if not sec_issues:
            continue
        _section_heading(doc, sec_name)
        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.style     = "Table Grid"
        _header_row(table)
        for item in sec_issues:
            _issue_row(table, global_idx, item["check"], item["message"])
            global_idx += 1
        _apply_col_widths(table, col_widths)
        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_after = Pt(4)

    # Footer note
    fp  = doc.add_paragraph()
    fp.paragraph_format.space_before = Pt(12)
    pPr  = fp._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top  = OxmlElement("w:top")
    top.set(qn("w:val"),   "single")
    top.set(qn("w:sz"),    "4")
    top.set(qn("w:space"), "4")
    top.set(qn("w:color"), "CCCCCC")
    pBdr.append(top)
    pPr.append(pBdr)
    fr = fp.add_run(
        f"This summary was auto-generated by the JoVE QC Engine. "
        f"{len(issues)} unique issue type(s) require attention."
    )
    fr.italic         = True
    fr.font.size      = Pt(8)
    fr.font.color.rgb = C_FOOTER_CLR
    fr.font.name      = "Arial"

    # ── Bulleted Quick-Reference List ─────────────────────────────────────────
    # Repeats every Required Action as a numbered bullet at the bottom of the
    # document so editors/authors have a single scannable checklist.
    doc.add_paragraph()  # breathing space

    # Section banner
    _banner_para(doc, " ", "1F4E79", C_WHITE, 3)
    _banner_para(doc, "QUICK-REFERENCE CHECKLIST", "1F4E79", C_WHITE, 13,
                 bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

    # Intro line
    ql = doc.add_paragraph()
    ql.paragraph_format.space_before = Pt(6)
    ql.paragraph_format.space_after  = Pt(4)
    qr = ql.add_run(
        "All required actions listed below in order. Use this checklist "
        "to confirm each item has been addressed before resubmitting."
    )
    qr.italic         = True
    qr.font.size      = Pt(9)
    qr.font.color.rgb = C_MUTED
    qr.font.name      = "Arial"

    # Numbered bullet for every issue in section order
    bullet_idx = 1
    for sec_name, sec_issues in grouped.items():
        if not sec_issues:
            continue

        # Sub-heading per section
        sh = doc.add_paragraph()
        sh.paragraph_format.space_before = Pt(10)
        sh.paragraph_format.space_after  = Pt(2)
        sr = sh.add_run(sec_name.upper())
        sr.bold           = True
        sr.font.size      = Pt(9)
        sr.font.color.rgb = C_MID_BLUE
        sr.font.name      = "Arial"

        for item in sec_issues:
            bp = doc.add_paragraph(style="List Number")
            bp.paragraph_format.space_before = Pt(1)
            bp.paragraph_format.space_after  = Pt(1)
            bp.paragraph_format.left_indent  = Inches(0.25)

            # Required action only — no check-name prefix
            action = bp.add_run(item["message"])
            action.font.size      = Pt(9)
            action.font.color.rgb = C_BODY
            action.font.name      = "Arial"

            bullet_idx += 1

    doc.save(output_path)
    print(f"[summary_creator] Summary doc saved -> {output_path}")
    print(f"[summary_creator] Total unique issues: {len(issues)}")
    return output_path


# ================================================================
#  CONSOLE PREVIEW
# ================================================================
def print_console_summary(issues: list):
    print("\n" + "=" * 65)
    print("  AUTHOR REVISION SUMMARY")
    print("=" * 65)
    current_section = None
    for i, item in enumerate(issues, 1):
        if item["section"] != current_section:
            current_section = item["section"]
            print(f"\n  -- {current_section} --")
        print(f"\n  {i}. [{item['check']}]")
        words, line = item["message"].split(), ""
        for word in words:
            if len(line) + len(word) + 1 > 60:
                print(f"     {line}")
                line = word
            else:
                line = f"{line} {word}".strip()
        if line:
            print(f"     {line}")
    print(f"\n{'=' * 65}")
    print(f"  Total unique issues to resolve: {len(issues)}")
    print("=" * 65 + "\n")


# ================================================================
#  ENTRY POINT
# ================================================================
if __name__ == "__main__":
    raw = sys.stdin.read()
    if not raw.strip():
        print("[summary_creator] No input received. Pipe QC output into this script.")
        sys.exit(1)
    manuscript_arg = sys.argv[1] if len(sys.argv) > 1 else ""
    issues = parse_qc_output(raw)
    print_console_summary(issues)
    create_summary_doc(raw, manuscript_path=manuscript_arg)