"""
run_editor_engine.py — Standalone runner for the JoVE QC Editor Engine.

Run this when you want to inject editor tracked changes WITHOUT running
full QC first. Point it at any DOCX — original or _QC_comments_added.

The file is modified IN PLACE. No third file is created.
Open the same file in Word → Review → Accept / Reject Changes.

Usage:
    python run_editor_engine.py
"""

import os
import sys
from repair_docx import repair_docx
from editor_engine import run_editor_engine


def main():
    print("\n" + "=" * 60)
    print("  JoVE QC Engine — EDITOR (Tracked Changes)")
    print("=" * 60 + "\n")
    print("  The file will be modified IN PLACE.")
    print("  No third file is created.\n")

    path = input("Paste full path to the DOCX file: ").strip().strip('"')

    # Security: resolve to real absolute path to prevent traversal inputs.
    path = os.path.realpath(os.path.abspath(path))

    if not os.path.exists(path):
        print("File not found.")
        sys.exit(1)
    if not path.lower().endswith(".docx"):
        print("Please provide a .docx file.")
        sys.exit(1)

    print("\nAnalysing and injecting tracked changes...")
    fixes = run_editor_engine(docx_path=path)

    if not fixes:
        print("No auto-fixable issues found — file unchanged.")
        return

    print("Running post-save repair...")
    repair_docx(path)

    unit_fixes = [f for f in fixes if not f.rule.startswith("CIT")]
    cit_fixes  = [f for f in fixes if f.rule.startswith("CIT")]

    print(f"\n{'─' * 60}")
    print(f"  Total tracked changes : {len(fixes)}")
    print(f"  Unit / formatting     : {len(unit_fixes)}")
    print(f"  Citation              : {len(cit_fixes)}")
    print(f"{'─' * 60}\n")

    show = input("Show full change log? (y/n) [default: n]: ").strip().lower()
    if show == "y":
        for f in fixes:
            o = f.original[:55] + ("…" if len(f.original) > 55 else "")
            p = f.proposed[:55] + ("…" if len(f.proposed) > 55 else "")
            print(f"  ¶{f.para_index:>4}  [{f.rule}]  '{o}'  →  '{p}'")

    print(f"\n✓ File modified in place:\n  {path}")
    print("\nOpen in Word → Review → Show Markup → Accept / Reject Changes\n")


if __name__ == "__main__":
    main()