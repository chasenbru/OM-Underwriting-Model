"""
extract.py — Uses Claude to parse an OM PDF and return structured underwriting data.
"""

import base64
import json
import os
import re
from pathlib import Path

# Load .env if present (one-time API key setup)
_env_file = Path(__file__).parent / ".env"
if _env_file.exists():
    for _line in _env_file.read_text().splitlines():
        _line = _line.strip()
        if _line and not _line.startswith("#") and "=" in _line:
            _k, _v = _line.split("=", 1)
            os.environ.setdefault(_k.strip(), _v.strip())

import anthropic

EXTRACTION_PROMPT = """You are an expert real estate underwriter. Extract all available data from this Offering Memorandum PDF.

Return a single JSON object with EXACTLY these keys (use null for any value you cannot find):

{
  "property_name": "string or null",
  "address": "string or null",
  "market": "string or null",
  "submarket": "string or null",
  "num_units": integer or null,
  "property_type": "string or null",
  "year_built": integer or null,
  "total_sf": number or null,
  "unit_mix": [
    {
      "type": "e.g. 1BR/1BA",
      "count": integer,
      "avg_sf": number or null,
      "in_place_rent": number or null,
      "market_rent": number or null
    }
  ],
  "gpr_annual": number or null,
  "vacancy_rate_inplace": number or null,
  "vacancy_rate_market": number or null,
  "expenses": {
    "taxes": number or null,
    "insurance": number or null,
    "utilities": number or null,
    "maintenance": number or null,
    "management_fee_pct": number or null,
    "payroll": number or null,
    "admin": number or null,
    "other": number or null
  },
  "noi_inplace": number or null,
  "noi_proforma": number or null,
  "asking_price": number or null,
  "implied_cap_rate": number or null,
  "debt": {
    "loan_amount": number or null,
    "interest_rate": number or null,
    "amortization_years": integer or null,
    "loan_term_years": integer or null
  }
}

Rules:
- All dollar amounts should be annual totals unless otherwise noted
- Rents should be monthly per-unit amounts
- Rates/percentages as decimals (e.g. 5% = 0.05)
- Return ONLY valid JSON, no commentary
"""


def extract_om_data(pdf_path: Path) -> dict:
    """Send PDF to Claude and return parsed underwriting data dict."""
    client = anthropic.Anthropic()

    pdf_bytes = pdf_path.read_bytes()
    pdf_b64 = base64.standard_b64encode(pdf_bytes).decode("utf-8")

    print(f"  Sending {pdf_path.name} ({len(pdf_bytes)/1024:.0f} KB) to Claude...")

    with client.messages.stream(
        model="claude-opus-4-7",
        max_tokens=4096,
        thinking={"type": "adaptive"},
        messages=[
            {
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
                    {
                        "type": "text",
                        "text": EXTRACTION_PROMPT,
                    },
                ],
            }
        ],
    ) as stream:
        response = stream.get_final_message()

    # Find the text block (thinking blocks come first)
    raw_text = ""
    for block in response.content:
        if block.type == "text":
            raw_text = block.text
            break

    # Strip markdown code fences if present
    raw_text = raw_text.strip()
    if raw_text.startswith("```"):
        raw_text = re.sub(r"^```[a-z]*\n?", "", raw_text)
        raw_text = re.sub(r"\n?```$", "", raw_text)

    try:
        data = json.loads(raw_text)
    except json.JSONDecodeError as e:
        print(f"  WARNING: JSON parse failed ({e}). Returning empty scaffold.")
        data = {}

    return data


def summarize_extraction(data: dict) -> tuple[list[str], list[str]]:
    """Return (found_fields, missing_fields) lists for reporting."""
    flat_fields = [
        "property_name", "address", "market", "submarket", "num_units",
        "property_type", "year_built", "total_sf", "gpr_annual",
        "vacancy_rate_inplace", "vacancy_rate_market", "noi_inplace",
        "noi_proforma", "asking_price", "implied_cap_rate",
    ]
    expense_fields = ["taxes", "insurance", "utilities", "maintenance",
                      "management_fee_pct", "payroll", "admin"]
    debt_fields = ["loan_amount", "interest_rate", "amortization_years"]

    found, missing = [], []

    for f in flat_fields:
        if data.get(f) is not None:
            found.append(f)
        else:
            missing.append(f)

    expenses = data.get("expenses") or {}
    for f in expense_fields:
        label = f"expenses.{f}"
        if expenses.get(f) is not None:
            found.append(label)
        else:
            missing.append(label)

    debt = data.get("debt") or {}
    for f in debt_fields:
        label = f"debt.{f}"
        if debt.get(f) is not None:
            found.append(label)
        else:
            missing.append(label)

    unit_mix = data.get("unit_mix") or []
    if unit_mix:
        found.append(f"unit_mix ({len(unit_mix)} types)")
    else:
        missing.append("unit_mix")

    return found, missing
