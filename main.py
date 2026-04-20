"""
MVP orchestrator: Final BULK PDF → SBD Excel + BOM Excel
Usage: python3 main.py [path/to/final_bulk.pdf]
"""
import json
import sys
from pathlib import Path

from parse_bom import extract_bom
from generate_sbd import write_sbd
from generate_bom import write_bom

DEFAULT_PDF = str(
    Path(__file__).parent.parent /
    "21_11001_Tiburon Pant_VVG-FINAL_210225- FINAL BULK.pdf"
)

OUTPUT_DIR = Path(__file__).parent / "output"


def main():
    pdf_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_PDF

    if not Path(pdf_path).exists():
        print(f"ERROR: PDF not found: {pdf_path}")
        sys.exit(1)

    OUTPUT_DIR.mkdir(exist_ok=True)

    # ── Step 1: Extract BOM from PDF ─────────────────────────────────────────
    print(f"\n[1/3] Parsing PDF: {Path(pdf_path).name}")
    bom_data = extract_bom(pdf_path)

    json_out = OUTPUT_DIR / "bom_extracted.json"
    json_out.write_text(json.dumps(bom_data, indent=2, ensure_ascii=False))
    print(f"  Extracted {len(bom_data['materials'])} materials, "
          f"{len(bom_data['colorways'])} colorways")
    print(f"  Saved: {json_out}")

    # ── Step 2: Generate SBD Excel ────────────────────────────────────────────
    print("\n[2/3] Generating SBD Excel...")
    sbd_out = str(OUTPUT_DIR / "SBD_11001_MVP.xlsx")
    write_sbd(sbd_out)

    # ── Step 3: Generate BOM Excel ────────────────────────────────────────────
    print("\n[3/3] Generating BOM Excel...")
    bom_out = str(OUTPUT_DIR / "BOM_11001_MVP.xlsx")
    write_bom(bom_data, bom_out)

    print(f"\nDone! Outputs in {OUTPUT_DIR}/")
    print(f"  • bom_extracted.json")
    print(f"  • SBD_11001_MVP.xlsx")
    print(f"  • BOM_11001_MVP.xlsx")


if __name__ == "__main__":
    main()
