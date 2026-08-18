# JoVE QC Engine — Rule Library
**Version 2.0 | April 2026**

This document is the single source of truth for all rules enforced by the JoVE QC Engine. Every rule is documented with contextual guidance for the AI review layer. The AI uses this library to decide whether each balloon comment placed by the deterministic engines should be **Kept** or **Removed**.

**Default behaviour: Keep when uncertain. Remove only when confident the flag is wrong.**

---

## How to Read This Document

Each rule entry contains:
- **Rule ID** — matches the check name in QCResult output
- **What it checks** — the specific formatting requirement
- **Keep when** — conditions under which the flag is correct and must stay
- **Remove when** — conditions under which the flag is a false positive and must go
- **Examples** — real manuscript text illustrating correct vs incorrect

---

## ENGINE S1 — Structural Engine

### S1.1 Title ≤150 characters
**What it checks:** The manuscript title must not exceed 150 characters including spaces.

**Keep when:** The raw title text (after stripping the "TITLE:" label) is genuinely over 150 characters.

**Remove when:** The character count was inflated by a formatting artifact, extra whitespace, or the "TITLE:" prefix being included in the count.

**Examples:**
- ✗ FAIL: A 175-character title
- ✓ PASS: "A Protocol for Isolation of Primary Cortical Neurons from Neonatal Mice" (72 chars)

---

### S1.2 Title must avoid abbreviations
**What it checks:** The title must not contain unexpanded abbreviations — sequences of 2–6 consecutive uppercase letters that a general reader would not immediately understand.

**Keep when:** A genuine unexpanded abbreviation appears in the title that requires prior definition for a general scientific audience.

**Remove when:** The AI determines, using its scientific knowledge and the context of the full title, that the abbreviated token is:
- A universally recognised scientific term that appears in standard dictionaries or textbooks without needing definition (e.g. DNA, RNA, PCR, HIV, ELISA, NGS, ATP, COVID — but this list is not exhaustive; use contextual judgement)
- A common English conjunction or preposition written in capitals (AND, OR, OF, IN, FOR, etc.)
- A gene name, species abbreviation, or standard chemical symbol used correctly
- The journal name (JoVE)

**Note:** Do not rely on any hardcoded list. Use reasoning about whether a general scientific reader would need the term defined to understand the title.

**Examples:**
- ✗ FAIL: "A Protocol for PBMC Isolation" — PBMC (peripheral blood mononuclear cells) is not universally self-evident in a title
- ✓ PASS: "A Protocol for DNA Extraction from SARS-CoV-2 Infected Cells" — DNA and SARS-CoV-2 are universally understood

---

### S1.3 Summary length 10–50 words
**What it checks:** The Summary section must be between 10 and 50 words.

**Keep when:** Word count is genuinely outside the 10–50 range AND the content is clearly just the summary (not a section that has absorbed subsequent content due to a missing heading).

**Remove when:** A "boundary leak" flag fires — this means a downstream heading is missing or misformatted causing summary content to appear inflated. If the word count is over 350, this is almost always a boundary issue, not a real summary problem.

---

### S1.4 Abstract length 150–300 words
**What it checks:** The Abstract section must be between 150 and 300 words.

**Keep when:** Word count is genuinely under 150 or over 300.

**Remove when:** The boundary leak guard fires (>800 words detected) — a heading below the abstract is missing, not the abstract itself.

---

### S1.5 Abstract paragraph format
**What it checks:** The abstract must be a single plain paragraph with no subheadings.

**Keep when:** Any "Label: text" pattern appears at the start of a line within the abstract — e.g. "Background:", "Methods:", "Objective:".

**Remove when:**
- The flagged label is **"Keywords"** — this is a separate section that sometimes follows the abstract and must not be treated as part of it. This is a confirmed real-world false positive.
- The colon-containing text is a URL (http://, www.)
- The label is a gene name, chemical formula, or species designation followed by a colon in normal prose

**Examples:**
- ✗ FAIL: "Background: Traumatic brain injury affects... Methods: We used..."
- ✓ PASS: "Traumatic brain injury (TBI) affects millions annually. This protocol describes..."
- ✓ REMOVE flag: "Keywords: TBI, neuroinflammation, rodent model" — Keywords is its own section, not an abstract subheading

---

### S1.6 Section order enforcement
**What it checks:** All required sections must be present and appear in the correct order for the article type.

**Article type section orders:**
- **Methods Article:** TITLE → AUTHORS AND AFFILIATIONS → SUMMARY → ABSTRACT → INTRODUCTION → PROTOCOL → RESULTS → FIGURE AND TABLE LEGENDS → DISCUSSION → ACKNOWLEDGMENTS → DISCLOSURES → REFERENCES
- **Original Research:** adds DATA AVAILABILITY and AUTHOR CONTRIBUTIONS before REFERENCES
- **Review Article:** TITLE → AUTHORS AND AFFILIATIONS → SUMMARY → ABSTRACT → INTRODUCTION → REVIEW AND PERSPECTIVES → CONCLUSIONS → FIGURE AND TABLE LEGENDS → ACKNOWLEDGMENTS → DISCLOSURES → REFERENCES
- **Case Report:** TITLE → AUTHORS AND AFFILIATIONS → SUMMARY → ABSTRACT → INTRODUCTION → CASE PRESENTATION → DIAGNOSIS, ASSESSMENT, AND PLAN → RESULTS → DISCUSSION → ACKNOWLEDGMENTS → DISCLOSURES → REFERENCES

**Keep when:** A required section is genuinely absent or two sections appear in the wrong order.

**Remove when:**
- The section exists but uses an accepted alternate form — e.g. "REPRESENTATIVE RESULTS" satisfies RESULTS; "ACKNOWLEDGMENTS" (US spelling) satisfies ACKNOWLEDGEMENTS; "BIBLIOGRAPHY" satisfies REFERENCES
- "AUTHORS AND AFFILIATIONS" is the correct and standard JoVE heading — never flag it as needing correction to "AFFILIATIONS" alone
- The AUTHOR CONTRIBUTIONS section is merged with DISCLOSURES under a combined heading — flag for human review rather than treating as missing
- The article type selected by the editor may be incorrect — flag for human review

**Known confirmed false positives from real manuscripts:**
- "Representative Results" being flagged as missing RESULTS — this is an accepted alias
- All sections present in a Case Report being flagged as missing due to heading format differences
- AUTHOR_CONTRIBUTIONS flagged as missing when merged into DISCLOSURES

---

### S1.X Section Heading Formatting
**What it checks:** Detected section headings must match exact JoVE standard terminology.

**Keep when:** A heading uses genuinely non-standard wording that is not in the accepted alias list.

**Remove when:** The heading matches any of the following accepted forms:

| Section | Accepted forms |
|---|---|
| AUTHORS AND AFFILIATIONS | AUTHORS AND AFFILIATIONS, AUTHORS & AFFILIATIONS, AFFILIATIONS, AUTHOR AND AFFILIATIONS, AUTHOR AFFILIATIONS |
| ACKNOWLEDGMENTS | ACKNOWLEDGMENTS, ACKNOWLEDGEMENTS, ACKNOWLEDGMENT, ACKNOWLEDGEMENT |
| RESULTS | RESULTS, REPRESENTATIVE RESULTS, KEY RESULTS, MAIN RESULTS, RESULTS AND DISCUSSION |
| ABSTRACT | ABSTRACT, STRUCTURED ABSTRACT |
| INTRODUCTION | INTRODUCTION, BACKGROUND, BACKGROUND AND INTRODUCTION |
| REFERENCES | REFERENCES, BIBLIOGRAPHY, REFERENCE LIST, CITATIONS |
| DATA AVAILABILITY | DATA AVAILABILITY, DATA AVAILABILITY STATEMENT, DATA SHARING STATEMENT, AVAILABILITY OF DATA AND MATERIALS |
| AUTHOR CONTRIBUTIONS | AUTHOR CONTRIBUTIONS, AUTHOR CONTRIBUTION, AUTHORS' CONTRIBUTIONS, CONTRIBUTIONS |
| REVIEW AND PERSPECTIVES | REVIEW AND PERSPECTIVES, REVIEW AND PERSPECTIVE, REVIEWS AND PERSPECTIVES |
| CONCLUSIONS | CONCLUSIONS, CONCLUSION, CONCLUDING REMARKS |
| CASE PRESENTATION | CASE PRESENTATION, CASE REPORT, CLINICAL PRESENTATION |
| FIGURE AND TABLE LEGENDS | FIGURE AND TABLE LEGENDS, FIGURE LEGENDS, LEGENDS, FIGURE AND TABLE CAPTIONS |

**Critical note:** "AUTHORS AND AFFILIATIONS" is the official JoVE template heading — it must never be flagged as incorrect.

---

### S1.7 Author full names
**What it checks:** Every author listed must have at least two name tokens (first name + last name minimum).

**Keep when:** An author entry contains only a single token — just a surname with no given name or initial.

**Remove when:**
- The flagged token is an institutional affiliation line or department name, not an author name
- The flagged token is a degree or credential abbreviation that was incorrectly parsed as a name token — this is covered separately by S1.7b

**Known false positive:** Two-letter tokens like "BD" being flagged as an author with missing full name when it is actually an abbreviation or credential in the affiliations block.

---

### S1.7b Academic degrees on author line
**What it checks:** Academic degrees (MD, PhD, MBBS, etc.) must not appear on the author/affiliations line.

**Keep when:** Any recognisable degree abbreviation — MD, PhD, MBBS, DO, PharmD, DVM, MSc, BSc, FACS, FRCS, RN, etc. — appears inline with author names on the author line.

**Remove when:** The degree abbreviation appears in the **body text** of the manuscript in a clearly non-author context:
- "MD simulation" (molecular dynamics) in the Methods or Protocol section
- "MD" as part of a clinical scale name (e.g. "MD Anderson criteria")
- "BSc" or "MSc" used descriptively in the Introduction or Discussion

**This rule must almost never be removed when the flag fires on the author/affiliations line. The whole point is that degrees do not belong there.**

**Examples:**
- ✗ FAIL: "John Smith, MD¹, Emily Jones, PhD²" on the author line
- ✓ PASS: "John Smith¹, Emily Jones²"
- ✓ REMOVE only if: "The MD simulation revealed..." — clearly not an author context

---

### S1.8 Institutional email for ALL authors (1:1 minimum)
**What it checks:** Every author must have one institutional email address. Free email domains (Gmail, Yahoo, Hotmail, Outlook, iCloud, AOL, ProtonMail, QQ, 163.com, etc.) are not acceptable.

**Keep when:** The number of institutional emails found is fewer than the number of authors detected, or no emails are found at all.

**Do not add conditions that weaken this rule.** Emails are required for all authors per the JoVE template instructions. The requirement is explicit and non-negotiable.

**Known false positive to watch for:** The email parsing sometimes fails to count correctly when emails are formatted in a table or inside a content control. If the flag fires but the editor has confirmed all emails are present, flag for human review rather than removing automatically.

---

### S1.9 Email section separation (Co-authors vs Corresponding)
**What it checks:** Emails must be split into two clearly labelled sections — one for co-authors and one for the corresponding author.

**Keep when:** No "Corresponding author" or "Correspondence" label is detected anywhere in the affiliations block.

**Remove when:** The manuscript has only one author — no co-author section is needed in that case.

---

### S1.10 Corresponding author identified
**What it checks:** The corresponding author must be identified by an asterisk (*) on the author line OR a clearly labelled "Corresponding author" / "Correspondence" section.

**Keep when:** Neither an asterisk on the author line nor a correspondence label appears anywhere in the affiliations block.

**Remove when:** Nothing. If neither marker is found, the flag is correct. Do not invent conditions for removal here.

**Note:** The asterisk may appear after the affiliation superscript number rather than directly after the name — this is still a valid corresponding author marker and should not trigger a flag.

---

### S1.11 Ethical statement placement (below PROTOCOL)
**What it checks:** An ethics/IRB/IACUC/ARRIVE/Helsinki statement must appear as an unnumbered paragraph immediately below the PROTOCOL heading, before any numbered steps begin.

**Keep when:** The first content after PROTOCOL is a numbered step (e.g. 1.1) with no preceding ethics statement.

**Remove when:**
- The article type is **Review Article** — no protocol or ethics statement required
- The manuscript explicitly states that no human or vertebrate animal subjects were used (e.g. "This study used only commercially available cell lines and did not require ethics approval") — in this confirmed case the absence of an ethics statement is valid. This requires reading the manuscript content, not just checking for the statement's presence.
- The ethics statement is present but uses a label prefix ("NOTE:", "Ethics:", "Declaration:") — this is still a valid placement

**Key issue confirmed from real manuscripts:** The script currently flags every protocol that lacks the statement, even when the work involves no human or animal subjects. The AI must read the surrounding context to determine whether an ethics statement is actually required before keeping this flag.

---

### S1.12 Figure/Table Legends Format
**What it checks:** Every figure and table legend must follow the format: "Figure/Table N: Title. Description."

**Keep when:** A legend entry is missing the colon or period delimiter, has no description after the title, or the title is excessively long (over 40 words).

**Remove when:**
- The legend uses a period as delimiter instead of a colon — both are acceptable per JoVE templates
- The flagged item is a figure panel sub-label (e.g. "(A) Overview...") within a multi-panel legend, not the main legend entry
- The legend formatting appears correct to a human reader — confirmed false positive pattern: Figures 6 and 8 in real manuscripts were flagged despite being correctly formatted

**When uncertain, default to Remove for this rule. It has a confirmed high false positive rate.**

---

### S1.13 Introduction length (Methods Article only)
**What it checks:** For Methods Articles only, the Introduction must be 150–1,500 words and contain at least 2 paragraphs.

**Keep when:** Word count is genuinely outside 150–1,500, or only one paragraph is present.

**Remove when:**
- Article type is not Methods Article
- Review Article Introduction max is 800 words (not 1,500) — apply correct limit per article type
- Boundary leak detected (>5,000 words) — missing downstream heading

---

### S1.14 Data Availability links (Original Research only)
**What it checks:** For Original Research Articles only, the Data Availability section must contain a verifiable link to publicly accessible data.

**Keep when:** No URL/DOI is present AND no mention of supplementary files is made.

**Remove when:**
- Article type is not Original Research
- The section states that raw data is available as supplementary files submitted with the manuscript — supplementary data submission is an accepted alternative to a repository link
- A legitimate repository URL is present even if the domain is unfamiliar (GitHub, Zenodo, NCBI GEO, SRA, Dryad, Figshare, OSF, Mendeley Data, GenBank all qualify)
- "Available upon request" — **Keep this flag always.** Upon-request statements are explicitly not acceptable per JoVE policy.

---

### S1.15 Review and Perspectives length (Review Article only)
**What it checks:** For Review Articles only, 1,000–3,500 words.

**Remove when:** Article type is not Review Article, or boundary leak detected.

---

### S1.16 Conclusions length (Review Article only)
**What it checks:** For Review Articles only, Conclusions must be 100–400 words.

**Remove when:** Article type is not Review Article, or boundary leak detected.

---

## ENGINE U2 — Unit Normalization Engine

### U2.1 Unit spacing
**What it checks:** A single space must appear between a numeral and its unit — "5 mL" not "5mL".

**Keep when:** No space exists between a number and a recognised SI unit.

**Remove when:**
- The token after the number is a figure panel label — e.g. "Figure 1K" where K is panel K, not Kelvin. **Confirmed false positive from real manuscripts.**
- The letter following the number is part of a gene name, protein name, or catalogue reference
- The unit is ambiguous — see U2.2 note on nm/nM and mm/mM

---

### U2.2 Unit case normalization
**What it checks:** Units must use correct capitalisation — ml → mL, ul → µL, etc.

**Keep when:** A clearly identifiable unit is written in incorrect case and the context makes the unit identity unambiguous.

**Remove when — CRITICAL AMBIGUITY CASES:**
- **nm vs nM**: "nm" can be nanometer (length) or the script may suggest "nM" (nanomolar). The AI cannot reliably resolve this without reading the sentence context. If the surrounding text discusses **length, size, wavelength, or distance**, the correct unit is "nm" — do not flag. If discussing **concentration**, "nM" may be correct. When genuinely ambiguous, **Remove and add a note for human review**.
- **mm vs mM**: "mm" can be millimeter (length) or the script may suggest "mM" (millimolar). Apply the same logic — length context = mm (correct), concentration context = mM (correct). **This is a confirmed recurring false positive across multiple manuscripts.**
- **µm vs µM**: Same ambiguity — micrometer vs micromolar. Context determines correctness.
- **m vs M**: meter vs molar. "0.02 m/s" is meters per second, not molar per second. **Confirmed false positive: script suggested M when m/s was correct.**
- **M vs m**: Molar vs meter. Context is essential.
- The flagged token is a figure panel label letter (K, A, B, C, etc.) following a number

**These ambiguity cases are the most common false positive in the entire engine. When in doubt, Remove.**

---

### U2.3 Units written in full after numeral
**What it checks:** Volume and time units written as full words after a numeral must use standard abbreviations.

**Keep when:** Words like "milliliters", "microliters", "hours", "minutes", "seconds" appear directly after a number.

**Remove when:**
- The full word is used without a preceding numeral ("incubation for several hours")
- **"days"** — "10 days" is acceptable and should NOT be flagged. Days is not abbreviated in standard SI usage for manuscripts. **Confirmed false positive.**
- **"weeks"** — same as days; do not flag "2 weeks"

**Examples:**
- ✗ FAIL: "Incubate for 2 hours" → "2 h"
- ✓ PASS: "Incubate for 10 days" — days is acceptable, no flag needed
- ✓ PASS: "Observe for 3 weeks" — weeks is acceptable

---

### U2.4 Percent spacing
**What it checks:** No space between number and percent sign — "5%" not "5 %".

**Keep when:** A space appears between numeral and %.

**Remove when:** Statistical notation or equation context where spacing is part of a defined format.

---

### U2.5 Temperature formatting
**What it checks:** Temperatures formatted as "37 °C" — numeral, space, degree symbol, C.

**Keep when:** Temperature is written as "37°C" (no space), "37 ° C" (space between ° and C), or with wrong degree symbol.

**Remove when:**
- The number is part of a gene name containing C (TMEM16C, FOXC2, etc.)
- Hyphen before the number belongs to a catalogue code or compound name
- The flag fires repeatedly on the same temperature value throughout a long protocol section — the script currently fires once per occurrence. If this creates excessive repeated comments for the same value, flag for human review as a noise issue rather than removing the rule entirely.

---

### U2.6 Time abbreviations
**What it checks:** h (not hr/hours), min (not minutes), s (not seconds) after a numeral.

**Keep when:** "hr", "hrs", "hour", "hours", "minute", "minutes", "sec", "secs", "second", "seconds" appear after a number.

**Remove when:**
- **"days"** — do not flag. "10 days" is correct and acceptable.
- **"weeks"** — do not flag.
- The full word appears without a preceding numeral

---

### U2.10 Definition operator spacing / P-value formatting
**What it checks:** Spaces around operators (=, <, >, <=, >=) when used with numerals; lowercase italic "p" for p-values.

**Keep when:** An operator directly connects a term and a numeral without spaces — "n=3", "p=0.05", "CI=95%".

**Remove when:**
- **The operator modifies only one side** — e.g. "-1", "±10", ">5", "<10" as standalone expressions. The flag should only fire when there are terms or numerals on BOTH sides of the operator. **Confirmed false positive: "of <24" was flagged when only a numeral followed the operator.**
- The expression is inside a URL, file path, or code block
- The expression is inside a reference or citation
- **The "P" being flagged is not a statistical p-value** — e.g. "P" as a variable in a physics equation, "P" as a label in a diagram, "P" as part of a gene name. The AI must read context to determine if "P" is genuinely a p-value before keeping this flag. **Confirmed false positive: "P" in an unrelated equation was flagged as requiring italicisation.**

---

### U2.11 En-dash for numeric ranges
**What it checks:** Numeric ranges must use en-dash (–) not hyphen (-) or "to".

**Keep when:** A hyphen or "to" connects two numbers that clearly form a range — "4-12 weeks", "2 to 5 mL".

**Remove when:**
- The hyphen is part of a phone number, postal code, or ZIP+4 code
- The hyphen is part of a gene name, protein name, or chemical identifier (IL-6, TGF-β1, IL-2)
- The numbers represent subtraction or a negative value
- **The numbers form a catalogue number, submission ID, DOI, or any identifier string** — e.g. "2024110107-4103" is an ID, not a range. **Confirmed false positive.**
- **Superscript exponents** — "10-1" where the -1 is a superscript exponent is not a range. **Confirmed false positive: "10–1" was flagged when it was 10 to the power of -1.**
- The "range" detected contains non-meaningful numbers (dates, article IDs, version numbers)

---

### U2.12 Operator spacing (entity modifier)
**What it checks:** Correct use of × for concentration/dilution modifiers.

**Keep when:** "x" or "X" is used as a concentration multiplier with incorrect spacing.

**Remove when:** The "x" is part of a gene name, equation variable, or the expression involves "× g" (centrifugal force — this is a valid and separate format).

---

### U2.13 Chemical dot notation (use middle dot)
**What it checks:** Chemical hydrate notation uses middle dot (·) not period.

**Keep when:** A period separates a chemical formula from a hydration number — "Na₂SO₄.10H₂O".

**Remove when:**
- The period is a sentence-ending period before a new sentence starting with a number
- **The pattern involves a middle dot already present in a product name** — e.g. "pMD2·G" uses a middle dot which the script may misidentify as a period before a number. **Confirmed false positive.**
- The pattern is a version number (v1.0), decimal, or abbreviation with dots (M.D., M.W.)

---

### U2.14 Magnification
**What it checks:** Magnification formatted as "40×" — number immediately followed by × with no space.

**Keep when:** "40x", "40 x", "40X", "40 X" are used.

**Remove when:** The × is followed by "g" — centrifugal force notation ("300 × g") is not magnification.

---

### U2.15 Slash unit formatting
**What it checks:** Correct formatting of compound slash units — "µg/mL" not "ug/ml".

**Keep when:** Numerator or denominator unit is recognisable and written incorrectly.

**Remove when:**
- The slash is in a date, URL, or file path
- **The denominator is "s" in "m/s"** — meters per second is valid scientific notation. Replacing "m" with "M" (molar) in a velocity expression is wrong. **Confirmed false positive: "0.02 m/s" was flagged as suggesting "0.02 M/s".**
- The slash expression is a frequency or rate using non-unit terms ("samples/patient")

---

### U2.17 Centrifugation format
**What it checks:** Centrifugation speed as "300 × g" not "300 rpm" or "300xg".

**Keep when:** Speed is written as rpm, xg, or × G without correct formatting.

**Remove when:** The number and "g" are in a mass context — "300 mg" is not centrifugation.

---

### U2.18 Trademark symbol
**What it checks:** ™/® symbols must not appear in manuscript text — commercial details go to Table of Materials.

**Keep when:** ™ or ® appears in the manuscript body text.

**Remove when:** The symbol appears in the Table of Materials itself or in a reference title where original formatting must be preserved.

---

## ENGINE S3 — Text Hygiene Engine

### S3.1 Double spaces detected
**What it checks:** Two or more consecutive spaces anywhere in the body.

**Keep when:** Double spaces appear in running prose.

**Remove when:** The double space is within a code block, equation, or formatted table where spacing is intentional.

---

### S3.2 Space before punctuation
**What it checks:** No space immediately before punctuation (period, comma, semicolon, colon, closing bracket).

**Keep when:** A space appears before closing punctuation — "mix well ," or "result )".

**Remove when:** Space before an opening bracket is correct formatting — "result (p = 0.05)" is fine.

---

### S3.3 Missing space after punctuation
**What it checks:** A space must follow every comma, semicolon, colon, and sentence-ending period.

**Keep when:** Text runs together — "mix well,then centrifuge".

**Remove when:**
- The period is a decimal point ("3.14"), an abbreviation ("Fig.", "et al.", "vs.", "e.g.", "i.e.")
- The colon is inside a URL
- The comma is inside a number ("1,000")
- **The period is a middle dot in a chemical name** — "pMD2·G" — the parser may misidentify the dot as a sentence-ending period. **Confirmed false positive.**
- The period is part of a decimal-numbered protocol step at the end of a line (e.g. step "1.1.1.")

---

### S3.4 Centrifugation rpm format
**What it checks:** "rpm" must be lowercase and preceded by a space — "3,000 rpm".

**Keep when:** "rpm" is uppercase or lacks a space before it.

**Remove when:** The term appears in a product name or catalogue reference where uppercase is part of the brand formatting.

---

### S3.5 Figure callout formatting
**What it checks:** Figure and table references in body text must use "Figure N" or "Table N" format — not abbreviated or lowercase forms.

**Keep when:** A reference uses "fig.", "Fig.", "figure" (lowercase), "table" (lowercase), or "(Fig. 1)".

**Remove when:**
- The reference is inside a legend itself (legends define figures, they don't call them out)
- **The word "figure" appears in a general descriptive context** — "the figure illustrates..." does not require capitalisation when referring to figures generally rather than citing a specific numbered figure
- **Numbers in parentheses in figure legends** — figure panel denotations like "(2)" in a legend are not citations. **Confirmed false positive: numbered denotations in figure legends were wrongly flagged as citation format violations.**

---

### S3.6 Commercial/proprietary term capitalization
**What it checks:** Known commercial product names must use registered capitalisation.

**Current confirmed brand list:** Milli-Q, MitoTracker, Prolytix, Invitrogen, Beckman Coulter.

**Keep when:** A brand from the confirmed list appears with wrong capitalisation.

**Remove when:**
- The word is used in a genuinely generic descriptive context unrelated to the brand
- The brand name appears in a reference title

**Important note:** This list covers only brands confirmed in the codebase. Unknown commercial terms cannot be auto-flagged by this rule and must be passed to human editor review.

---

### S3.7 Repeated word
**What it checks:** Same word appearing twice consecutively — "the the", "is is".

**Keep when:** A word genuinely appears twice in a row in prose.

**Remove when:**
- **"in in vivo"** — the phrase "in in vivo model" is grammatically valid (as in "in an in vivo model"). The two "in" tokens are not an error. **Confirmed false positive.**
- The repeated token is a number or symbol
- The repetition is in a quoted passage where it is intentional

---

### S3.8 Protocol lettered pointers
**What it checks:** Protocol steps must not use letter (a., b.) or Roman numeral (i., ii.) pointers — only decimal numbering.

**Keep when:** Steps use letter or Roman numeral pointers.

**Remove when:**
- The lettered item is within a NOTE or CAUTION block subordinate to a numbered step — notes are often written in paragraph form and may use internal lists that are not protocol steps
- **The distinction between a NOTE and a numbered step is important** — the script cannot always tell the difference. When the surrounding paragraph begins with "NOTE:" or "CAUTION:", lettered sub-items within it are not protocol steps.
- The letter is a figure panel label within a step description

---

## ENGINE — Citation Engine

### Superscript numeric citations only
**What it checks:** All in-text citations must be superscript numerals — not brackets, parentheses, or inline.

**Keep when:** A citation appears in bracket, parenthesis, or plain inline format at a sentence boundary.

**Remove when:**
- **The number in parentheses is a figure panel denotation or numbered item in a figure legend**, not a citation. **Confirmed false positive: "(2)" in a legend was flagged as a citation.**
- **The parenthetical is a year in author-year citation style** — e.g. "(2024)" is not a numeric citation. **Confirmed false positive: "(2024)" was flagged as a bracket-style citation.**
- **The parenthetical is an equation number** — numbered equations like "(1)" are not citations. **Confirmed false positive from multiple manuscripts.**
- **Numbered bullet points** — "(1)", "(2)" used as list markers in a non-protocol context are not citations. **Confirmed false positive.**
- The brackets are part of a chemical formula or mathematical expression
- The flagged text is inside the References section

---

### Citation spacing
**What it checks:** No space between the preceding word and a superscript citation; citation must appear before punctuation.

**Keep when:** A space appears before the superscript number, or the citation appears after a comma/period.

**Remove when:** The flagged space is part of normal prose that does not precede a citation at all.

---

### Citation format (Comma separation) / Citation format (No spaces)
**What it checks:** Multiple citations separated by commas with no spaces — "¹˒²˒³" not "¹, ², ³".

**Keep when:** Spaces appear between citation numbers in a cluster in body text.

**Remove when:** The flagged cluster is inside the references section, not in-text.

---

### Citation range format
**What it checks:** Citation ranges use en-dash (–) not hyphen (-).

**Keep when:** A hyphen connects two citation numbers in a range.

**Remove when:** The flagged hyphen is in nearby text and was incorrectly captured as part of a citation.

---

### Abstract contains NO citations
**What it checks:** No citations of any kind in the Abstract.

**Keep when:** Any superscript number, bracket reference, or parenthetical citation appears within the abstract body.

**Remove when:**
- The number is a unit exponent ("10⁶ cells") not a citation
- The number is a footnote marker, not a citation

---

### Deduplicate citations per paragraph
**What it checks:** Same citation number not repeated within the same paragraph.

**Keep when:** The same citation number genuinely appears multiple times in one paragraph.

**Remove when:** The duplication is detected across paragraph boundaries — this rule is per-paragraph only.

---

## ENGINE — Reference Engine

### REFERENCE_RULE: Section presence / Empty section
**What it checks:** REFERENCES section must exist and must not be empty.

**Keep when:** No references section is found or it is genuinely empty.

**Remove when:** References exist inside a content control or table the parser cannot reach — flag for human review.

**Note on comment label:** Editors have noted that the "REFERENCE_RULE:" prefix in comments is confusing. This is a display issue for the development team, not a reason to remove the flag.

---

### REFERENCE_RULE: Numbering (start at 1, sequential, ascending)
**What it checks:** References numbered starting at 1, with no gaps, in ascending order.

**Keep when:** Numbers skip, restart, or appear out of order.

**Remove when:** The document uses author-year (Harvard) style where numeric ordering rules do not apply.

---

### REFERENCE_RULE: 4-digit publication year
**What it checks:** Every reference must contain a 4-digit year.

**Keep when:** No year detectable in a reference entry.

**Remove when:** Preprint, dataset, or software reference with non-standard year format — flag for human review.

---

### REFERENCE_RULE: Vancouver author style
**What it checks:** Author names must follow Vancouver style — Surname followed by initials (Smith J, Jones E).

**Keep when:** Author names appear as "FirstName LastName" format.

**Remove when:**
- **East Asian names** — the regex systematically fails on East Asian name ordering. When author names appear to be East Asian (Chinese, Japanese, Korean), **default to Remove** and flag for human review. This is a confirmed high false positive.
- **Multi-part surnames** — van den Berg, de la Cruz, etc. cause pattern mismatch. Flag for human review rather than removing.

---

### REFERENCE_RULE: Journal name present
**What it checks:** Every journal article reference must contain a journal name.

**Keep when:** No journal name detectable.

**Remove when:** The reference is a book, book chapter, conference proceeding, website, patent, or dataset — these do not have journal names and are valid reference types.

---

### REFERENCE_RULE: YVP pattern (Volume/Issue/Pages/Year)
**What it checks:** References must not use Nature-style format: Volume(Issue), Pages (Year). JoVE requires Vancouver: Year;Volume(Issue):Pages.

**Keep when:** A reference clearly uses the Nature-style pattern.

**Remove when:**
- **The manuscript is an older submission that predates JoVE's Vancouver requirement** — editors have confirmed that Vancouver format is not enforced on old manuscripts. If the editor indicates this is an older manuscript, **Remove**.
- This rule has a confirmed very high false positive rate — it fires on every reference in many manuscripts. When it fires on every single reference in a manuscript, flag once for human review rather than keeping all flags.

---

## ENGINE P7 — Protocol Engine

### P7.0 Protocol section presence
**What it checks:** PROTOCOL section must exist; if it does, numbered steps must be present.

**Keep when:** PROTOCOL heading exists but contains only unnumbered prose with no decimal-numbered steps.

**Remove when:** Article type is Review Article — no protocol required.

---

### P7.0 Ethical statement
**What it checks:** An unnumbered ethics/IRB/IACUC statement must appear immediately below PROTOCOL heading before any numbered steps.

**Keep when:** The first content after PROTOCOL is a numbered step with no preceding ethics statement AND the manuscript involves human or vertebrate animal subjects.

**Remove when:**
- Article type is Review Article
- **The manuscript explicitly states no human or animal subjects were used** — e.g. "This study used only commercially available cell lines" or "no animal or human subjects were involved." In this case absence of ethics statement is correct. **This is a confirmed real-world false positive across multiple manuscripts.**
- Ethics statement is present but uses a label prefix (NOTE:, Ethics:, Declaration:) — valid placement

---

### P7.1 Protocol step pointers must be numeric
**What it checks:** All protocol steps must use decimal numbering (1., 1.1, 1.1.1) — not letters or Roman numerals.

**Keep when:** Steps use letter or Roman numeral pointers.

**Remove when:**
- **The items are inside NOTE or CAUTION blocks** — notes are written in paragraph form and may contain internal structure that is not a numbered protocol step. **Confirmed false positive across multiple manuscripts.**
- The letters are figure panel labels embedded within a step description
- **The script cannot reliably distinguish hyphenated words from periods** — e.g. "anti-CD3" may trigger false period detection. When the flagged "pointer" appears to be a hyphenated word rather than a step label, Remove.

---

### P7.2 Protocol step spacing
**What it checks:** Each numbered step separated by exactly one blank line.

**Keep when:** Steps are run together with no blank line.

**Remove when:**
- Spacing appears incorrect due to Word paragraph formatting settings (space-before/after) rather than actual blank line paragraphs — requires human editor judgement
- A NOTE or CAUTION block between steps acts as a visual separator

---

### P7.3 Protocol step numbering consistency
**What it checks:** Decimal step numbering must be internally consistent — no skipped numbers, no mid-section restarts.

**Keep when:** Step numbers jump (1.1 → 1.3) or restart unexpectedly within a section.

**Remove when:**
- Sub-steps correctly restart at .1 for each new parent step (1.1, 1.2, 2.1, 2.2) — this is correct behaviour, not an error
- A numbering gap exists because a step was deleted during revision — flag for editor review

---

## APPENDIX A: Rules Not Yet in Scripts (Flag for Human Editor)

The following checks are documented in the QC process and templates but are NOT currently enforced by the deterministic engines. The AI must flag these for human review but cannot auto-flag them:

| Check | Where required | Note |
|---|---|---|
| Personal pronouns (we, I, our, you) | All article types | Not in current scripts — confirmed miss in real manuscripts. Flag for human if detected in context. |
| Abbreviations defined at first use | All article types | Requires tracking first use across document — not in scripts |
| Centrifugation must specify time, speed, AND temperature | Protocol | Context-dependent |
| Citations sequentially ordered in text | All article types | Sequential numbering check was intentionally removed per project decision |
| Imperative tense in Protocol | Methods Article | Linguistic check — not in scripts |

---

## APPENDIX B: Article Type Reference

| Type | Protocol required | Ethics statement | Data Availability | Author Contributions | Intro length |
|---|---|---|---|---|---|
| Methods Article | Yes | Yes (if human/animal subjects) | No | No | 150–1,500 words |
| Original Research | Yes | Yes (if human/animal subjects) | Yes | Yes | 150–1,500 words |
| Review Article | No | No | No | No | 150–800 words |
| Case Report | Yes | Yes (if applicable) | No | No | 150–1,500 words |

---

## APPENDIX C: Confirmed High False Positive Rules

Apply maximum caution — default to Remove when uncertain:

| Rule | Confirmed issue |
|---|---|
| REFERENCE_RULE: Vancouver author style | East Asian names and multi-part surnames fail systematically |
| REFERENCE_RULE: YVP pattern | Fires on every reference in many manuscripts |
| U2.2 Unit case normalization | nm/nM, mm/mM, µm/µM, m/M ambiguity is unresolvable without context |
| S1.12 Figure/Table Legends Format | Correct legends frequently flagged |
| Superscript citations | Equation numbers, years, panel labels wrongly flagged |
| S1.11 Ethical statement | Fires even when no human/animal subjects involved |
| P7.1 Protocol step pointers | NOTEs and CAUTION blocks incorrectly flagged |
| S1.6 Section order | Representative Results, merged sections, heading variants |
| S3.5 Figure callout | Figure panel denotations in legends |

---

*Last updated: April 2026. Update this document whenever editors flag incorrect AI decisions.*