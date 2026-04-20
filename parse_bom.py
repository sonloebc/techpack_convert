"""
Extract BOM from KUIU Final BULK PDF using Claude API.
Returns structured dict with style info, colorways, and materials list.
"""
import anthropic
import base64
import json
import re
import sys
from pathlib import Path


EXTRACTION_PROMPT = """You are extracting data from a garment tech pack PDF (KUIU brand, manufactured by Viet Vuong factory).

Find the BILL OF MATERIALS table near the end of the document. It has:
- Header row: MATERIAL | SUPPLIER/COUNTRY | MATERIAL NO. | DESCRIPTION | SIZE | USE POINTS | [colorway columns] | QTY
- The colorways are: VIAS (VC), VERDE V2, VALO (VL), BLACK (BL), GUNMETAL (GM), STONE (SN), MAJOR BROWN (MB), LODEN (LD), KHAKI (KH), BOURBON (BU)

Return ONLY a JSON object with exactly this structure (no markdown, no explanation):

{
  "style": {
    "number": "11001",
    "name": "TIBURON PANT",
    "season": "2021",
    "factory": "VIET VUONG",
    "date": "02/02/2021",
    "shell_fabric_code": "DA1804DWRMK",
    "dev_status": "APPROVED FOR BULK",
    "bom_status": "APPROVED FOR BULK"
  },
  "colorways": [
    {"abbr": "VC", "name": "VIAS"},
    {"abbr": "V2", "name": "VERDE"},
    {"abbr": "VL", "name": "VALO"},
    {"abbr": "BL", "name": "BLACK"},
    {"abbr": "GM", "name": "GUNMETAL"},
    {"abbr": "SN", "name": "STONE"},
    {"abbr": "MB", "name": "MAJOR BROWN"},
    {"abbr": "LD", "name": "LODEN"},
    {"abbr": "KH", "name": "KHAKI"},
    {"abbr": "BU", "name": "BOURBON"}
  ],
  "materials": [
    {
      "material": "FABRIC A",
      "supplier": "KUIU / JAPAN",
      "material_no": "DA1804DWRMK",
      "description": "DOT AIR WEAVE FABRIC",
      "size": "",
      "use_points": "OUTER SHELL",
      "colors": {
        "VC": "VIAS CAMO",
        "V2": "VERDE 2.0 CAMO",
        "VL": "VALO CAMO",
        "BL": "BLACK Ref#A21-2841-1",
        "GM": "GUNMETAL (602576N-1/26100517)",
        "SN": "STONE (20110092)",
        "MB": "MAJOR BROWN (23X0231K/23102038)",
        "LD": "LODEN (602576N-2/IN6-0722L)",
        "KH": "KHAKI (26070113)",
        "BU": "BOURBON (20120409)"
      },
      "qty_per_garment": null
    }
  ]
}

Extract ALL material rows. Expected rows include:
FABRIC A, FABRIC B, INTERLINING 1, INTERLINING 2, ZIPPER 1, ZIPPER 2, ZIPPER 3, ZIPPER 4, ZIPPER 5,
ZIPPER PULLER, BUTTON, GROSGRAIN TAPE 1, GROSGRAIN TAPE 2, THREAD 1, THREAD 2, THREAD 3,
SCREEN PRINT, WOVEN LABEL 1, WOVEN LABEL 2, STICKER, POLY BAG, DESICCANT, BULK CARTON.

For qty_per_garment: integer if explicitly shown (1, 2, 7), null if blank/not applicable."""


def extract_bom(pdf_path: str) -> dict:
    """Call Claude API to extract BOM from PDF. Returns parsed dict."""
    client = anthropic.Anthropic()

    with open(pdf_path, "rb") as f:
        pdf_b64 = base64.standard_b64encode(f.read()).decode("utf-8")

    messages = [{
        "role": "user",
        "content": [
            {
                "type": "document",
                "source": {
                    "type": "base64",
                    "media_type": "application/pdf",
                    "data": pdf_b64,
                },
            },
            {"type": "text", "text": EXTRACTION_PROMPT},
        ],
    }]

    accumulated = ""
    for attempt in range(1, 4):
        print(f"  Calling Claude API (attempt {attempt})...")
        message = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=8192,
            messages=messages,
        )
        chunk = message.content[0].text
        accumulated += chunk

        if message.stop_reason != "max_tokens":
            break

        # Response was cut off — ask Claude to continue exactly where it left off
        print(f"  Response truncated (max_tokens), continuing...")
        messages = messages + [
            {"role": "assistant", "content": accumulated},
            {"role": "user",      "content": "Continue the JSON exactly from where you stopped. Output only the remaining JSON, no preamble."},
        ]

    text = accumulated.strip()

    # Strip markdown code block if present
    text = re.sub(r'^```(?:json)?\s*', '', text)
    text = re.sub(r'\s*```$', '', text)

    # Find outermost JSON object
    match = re.search(r'\{[\s\S]*\}', text)
    if not match:
        raise ValueError(f"No JSON found in Claude response:\n{text[:500]}")

    data = json.loads(match.group())

    # Validate basic structure
    for key in ("style", "colorways", "materials"):
        if key not in data:
            raise ValueError(f"Missing key '{key}' in extracted data")

    return data


if __name__ == "__main__":
    pdf = sys.argv[1] if len(sys.argv) > 1 else str(
        Path(__file__).parent.parent /
        "21_11001_Tiburon Pant_VVG-FINAL_210225- FINAL BULK.pdf"
    )
    result = extract_bom(pdf)
    print(json.dumps(result, indent=2, ensure_ascii=False))
