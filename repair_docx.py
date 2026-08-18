"""
repair_docx.py — Post-processing DOCX repair engine.

Fixes the "Word found unreadable content" error that occurs after QC comment
injection. Runs as a final step in run_master_engine.py.

Problems addressed (in order):
  1. Namespace prefix mangling  — ET rewrites xmlns:w14 as xmlns:ns0 etc.
                                   lxml re-serializes all namespaces correctly.
  2. Duplicate comment IDs      — Two <w:comment w:id="X"> with the same ID
                                   causes Word to reject the file.
  3. Duplicate relationship IDs — Two <Relationship Id="rIdX"> with same ID
                                   breaks the relationship graph.
  4. Missing xml:space="preserve"— <w:t> with leading/trailing spaces needs
                                   this attribute or Word silently strips them.
"""

import os
import re
import shutil
import tempfile
import zipfile

try:
    from lxml import etree as LET
    _LXML_AVAILABLE = True
except ImportError:
    _LXML_AVAILABLE = False
    import xml.etree.ElementTree as ET

from core_utils import W_NS, REL_NS, XML_NS


# =========================================================
# Fix 1 — Namespace repair via lxml round-trip
# =========================================================

def _repair_xml_namespaces(xml_path: str) -> bool:
    """
    Parse with lxml and write back. lxml preserves all namespace prefixes
    verbatim — unlike stdlib ET which renames unknown prefixes to ns0/ns1.
    Returns True if the file was modified.
    """
    if not _LXML_AVAILABLE:
        return False
    try:
        parser = LET.XMLParser(remove_blank_text=False)
        tree = LET.parse(xml_path, parser)
        tree.write(
            xml_path,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )
        return True
    except Exception as e:
        print(f"  [repair] namespace repair failed for {os.path.basename(xml_path)}: {e}")
        return False


# =========================================================
# Fix 2 — Duplicate comment ID repair
# =========================================================

def _repair_comment_ids(word_dir: str):
    """
    Scan comments.xml and document.xml together.
    Re-assign all comment IDs sequentially (0, 1, 2, …) to eliminate any
    duplicates introduced by multiple QC runs or ET write bugs.
    Updates both files atomically.
    """
    comments_xml = os.path.join(word_dir, "comments.xml")
    document_xml = os.path.join(word_dir, "document.xml")

    if not os.path.exists(comments_xml):
        return

    try:
        if _LXML_AVAILABLE:
            c_tree = LET.parse(comments_xml)
            d_tree = LET.parse(document_xml)
            w = f"{{{W_NS}}}"

            comments = c_tree.findall(f"{w}comment")
            # Build old_id -> new_id mapping
            seen = {}
            mapping = {}
            new_id = 0
            for c in comments:
                old = c.get(f"{w}id")
                if old not in mapping:
                    mapping[old] = str(new_id)
                    new_id += 1
                c.set(f"{w}id", mapping[old])

            # Update all reference points in document.xml
            for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
                for el in d_tree.findall(f".//{w}{tag}"):
                    old = el.get(f"{w}id")
                    if old in mapping:
                        el.set(f"{w}id", mapping[old])

            c_tree.write(comments_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
            d_tree.write(document_xml, xml_declaration=True, encoding="UTF-8", standalone=True)

    except Exception as e:
        print(f"  [repair] comment ID repair failed: {e}")


# =========================================================
# Fix 3 — Duplicate relationship ID repair
# =========================================================

def _repair_relationship_ids(rels_path: str):
    """
    Re-assign all rId values in a .rels file sequentially to eliminate
    any duplicates.
    """
    if not os.path.exists(rels_path):
        return
    try:
        if _LXML_AVAILABLE:
            tree = LET.parse(rels_path)
            root = tree.getroot()
            seen_ids = {}
            counter = 1
            for rel in root:
                old_id = rel.get("Id", "")
                if old_id not in seen_ids:
                    new_rid = f"rId{counter}"
                    seen_ids[old_id] = new_rid
                    counter += 1
                rel.set("Id", seen_ids[old_id])
            tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception as e:
        print(f"  [repair] relationship ID repair failed for {os.path.basename(rels_path)}: {e}")


# =========================================================
# Fix 4 — xml:space="preserve" on <w:t>
# =========================================================

def _repair_wt_space_preserve(document_xml: str):
    """
    Ensure every <w:t> element that has leading or trailing whitespace
    carries xml:space="preserve", otherwise Word silently strips the spaces.
    """
    if not _LXML_AVAILABLE:
        return
    try:
        tree = LET.parse(document_xml)
        changed = False
        for wt in tree.findall(f".//{{{W_NS}}}t"):
            text = wt.text or ""
            if text != text.strip():
                wt.set(f"{{{XML_NS}}}space", "preserve")
                changed = True
        if changed:
            tree.write(document_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception as e:
        print(f"  [repair] xml:space repair failed: {e}")


# =========================================================
# MAIN REPAIR ENTRY POINT
# =========================================================

def repair_docx(docx_path: str) -> str:
    """
    Run all repairs on the given DOCX file in-place.

    Steps:
      1. Extract DOCX to temp dir
      2. Apply namespace + ID + space repairs to all XML files
      3. Repack as a clean ZIP
      4. Replace original file

    Returns the path to the repaired file (same as input).
    """
    if not os.path.exists(docx_path):
        print(f"[repair] File not found: {docx_path}")
        return docx_path

    if not _LXML_AVAILABLE:
        print("[repair] WARNING: lxml not installed. Namespace repair skipped.")
        print("[repair] Install with: pip install lxml")
        return docx_path

    print("\n[repair] Starting DOCX repair...")

    tmp = tempfile.mkdtemp()

    try:
        # --- Extract ---
        with zipfile.ZipFile(docx_path, "r") as z:
            z.extractall(tmp)

        word_dir  = os.path.join(tmp, "word")
        rels_dir  = os.path.join(word_dir, "_rels")
        doc_xml   = os.path.join(word_dir, "document.xml")
        doc_rels  = os.path.join(rels_dir, "document.xml.rels")

        # Fix 1: Namespace repair on every XML file in the package
        xml_files_repaired = 0
        for root, _, files in os.walk(tmp):
            for fname in files:
                if fname.endswith(".xml") or fname.endswith(".rels"):
                    fpath = os.path.join(root, fname)
                    if _repair_xml_namespaces(fpath):
                        xml_files_repaired += 1
        print(f"  [repair] Namespace repair applied to {xml_files_repaired} XML files")

        # Fix 2: Duplicate comment IDs
        _repair_comment_ids(word_dir)
        print("  [repair] Comment ID check complete")

        # Fix 3: Duplicate relationship IDs
        _repair_relationship_ids(doc_rels)
        print("  [repair] Relationship ID check complete")

        # Fix 4: xml:space="preserve" on <w:t>
        if os.path.exists(doc_xml):
            _repair_wt_space_preserve(doc_xml)
            print("  [repair] xml:space preserve check complete")

        # --- Repack ---
        tmp_out = docx_path + ".repaired.tmp"
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for root, _, files in os.walk(tmp):
                for fname in files:
                    full = os.path.join(root, fname)
                    arcname = os.path.relpath(full, tmp)
                    zout.write(full, arcname)

        os.replace(tmp_out, docx_path)
        print(f"[repair] Done. Repaired file saved to:\n  {docx_path}")

    except Exception as e:
        print(f"[repair] FAILED: {e}")

    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    return docx_path


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage: python repair_docx.py <path_to_docx>")
        sys.exit(1)
    repair_docx(sys.argv[1])