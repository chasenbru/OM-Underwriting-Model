"""
main.py — Orchestrates the OM underwriting pipeline.

Usage:
    python main.py                  # process first PDF found in ./input
    python main.py path/to/file.pdf # process a specific PDF
"""

import sys
from pathlib import Path

from extract import extract_om_data, summarize_extraction
from build_model import build_excel_model

INPUT_DIR = Path(__file__).parent / "input"
OUTPUT_DIR = Path(__file__).parent / "output"
OUTPUT_FILE = OUTPUT_DIR / "underwriting_model.xlsx"


def find_pdf() -> Path | None:
    if not INPUT_DIR.exists():
        return None
    pdfs = sorted(INPUT_DIR.glob("*.pdf"))
    return pdfs[0] if pdfs else None


def print_summary(found: list[str], missing: list[str]) -> None:
    print(f"\n{'─'*60}")
    print(f"  EXTRACTION SUMMARY")
    print(f"{'─'*60}")
    print(f"  Found  : {len(found)} fields")
    print(f"  Missing: {len(missing)} fields")

    if missing:
        print(f"\n  Fields marked INPUT NEEDED in model:")
        for f in missing:
            print(f"    • {f}")

    print(f"{'─'*60}\n")


def main() -> None:
    # Resolve PDF path
    if len(sys.argv) > 1:
        pdf_path = Path(sys.argv[1])
        if not pdf_path.exists():
            print(f"ERROR: File not found: {pdf_path}")
            sys.exit(1)
    else:
        pdf_path = find_pdf()
        if pdf_path is None:
            print(f"ERROR: No PDF found in {INPUT_DIR}")
            print("  Drop an Offering Memorandum PDF into the ./input folder and re-run.")
            sys.exit(1)

    print(f"\n{'='*60}")
    print(f"  OM UNDERWRITING PIPELINE")
    print(f"{'='*60}")
    print(f"  Input : {pdf_path.name}")
    print(f"  Output: {OUTPUT_FILE}")
    print(f"{'='*60}\n")

    # Step 1 — Extract
    print("Step 1/2  Extracting data from PDF...")
    data = extract_om_data(pdf_path)

    found, missing = summarize_extraction(data)
    print_summary(found, missing)

    # Step 2 — Build Excel model
    print("Step 2/2  Building Excel model...")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    metrics = build_excel_model(data, OUTPUT_FILE)

    # Final report
    print(f"\n{'='*60}")
    print(f"  MODEL COMPLETE")
    print(f"{'='*60}")

    prop = data.get("property_name") or data.get("address") or "Unknown Property"
    print(f"  Property : {prop}")

    if metrics.get("asking_price"):
        print(f"  Ask Price: ${metrics['asking_price']:,.0f}")
    if metrics.get("noi_year1"):
        print(f"  NOI Yr 1 : ${metrics['noi_year1']:,.0f}")
    if metrics.get("going_in_cap"):
        print(f"  Going-in Cap: {metrics['going_in_cap']*100:.2f}%")
    if metrics.get("lp_irr") is not None:
        print(f"  LP IRR   : {metrics['lp_irr']*100:.1f}%")
    if metrics.get("lp_em") is not None:
        print(f"  LP EM    : {metrics['lp_em']:.2f}x")

    print(f"\n  Saved to: {OUTPUT_FILE}")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
