import os
from docx import Document

from unit_engine import run_unit_engine

def main():

    print("\n==============================")
    print(" JoVE QC Engine — PART 2: Script 2 (Unit Normalization)")
    print("==============================\n")

    path = input("Paste full path to the DOCX file: ").strip().strip('"')

    # Security: resolve to real absolute path to prevent traversal inputs.
    path = os.path.realpath(os.path.abspath(path))

    if not os.path.exists(path):
        print("File not found.")
        return

    print("\nProcessing DOCX...\n")

    doc = Document(path)

    results = run_unit_engine(doc)

    if not results:
        print("No unit normalization issues found.")
        return

    print("QC Results:\n")

    for r in results:
        print(f" - {r.check}: {r.status} | {r.message}")

if __name__ == "__main__":
    main()