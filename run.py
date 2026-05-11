"""
run.py — Runs the model builder with data extracted directly from the OM by Claude.
No API key required; Claude reads the PDF and populates the data dict here.
"""

from pathlib import Path
from build_model import build_excel_model

OUTPUT_PATH = Path(__file__).parent / "output" / "underwriting_model.xlsx"

# Data extracted from: 1124 Victoria Street OM 04012026.pdf
data = {
    "property_name": "Victoria Street Apartments",
    "address": "1124 Victoria Street, Costa Mesa, CA 92627",
    "market": "Orange County",
    "submarket": "Costa Mesa",
    "num_units": 4,
    "property_type": "Multifamily",
    "year_built": 1961,
    "total_sf": 3449,
    "unit_mix": [
        {
            "type": "Studio",
            "count": 2,
            "avg_sf": None,
            "in_place_rent": 1950,
            "market_rent": 2300,
        },
        {
            "type": "3BR/2BA",
            "count": 2,
            "avg_sf": None,
            "in_place_rent": 3900,
            "market_rent": 4350,
        },
    ],
    "gpr_annual": 140400,
    "vacancy_rate_inplace": 0.03,
    "vacancy_rate_market": 0.03,
    "expenses": {
        "taxes": 26855,
        "insurance": 2300,
        "utilities": 3000,
        "maintenance": 2000,
        "management_fee_pct": None,
        "payroll": None,
        "admin": None,
        "other": 2500,   # landscaping $1,500 + operating reserves $1,000
    },
    "noi_inplace": 99533,
    "noi_proforma": 114898,
    "asking_price": 2250000,
    "implied_cap_rate": 0.0442,
    "debt": {
        "loan_amount": 1237500,
        "interest_rate": 0.06,
        "amortization_years": None,   # interest-only
        "loan_term_years": 5,
    },
}

def main():
    print("\n" + "="*60)
    print("  VICTORIA STREET APARTMENTS — UNDERWRITING MODEL")
    print("="*60)
    print(f"  Building Excel model...")

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    metrics = build_excel_model(data, OUTPUT_PATH)

    print(f"\n  Ask Price : ${data['asking_price']:,.0f}")
    print(f"  NOI (now) : ${data['noi_inplace']:,.0f}")
    print(f"  Going-in Cap: {data['implied_cap_rate']*100:.2f}%")
    if metrics.get("noi_year1"):
        print(f"  NOI Yr 1  : ${metrics['noi_year1']:,.0f}")
    if metrics.get("lp_irr") is not None:
        print(f"  LP IRR    : {metrics['lp_irr']*100:.1f}%")
    if metrics.get("lp_em") is not None:
        print(f"  LP EM     : {metrics['lp_em']:.2f}x")

    print(f"\n  Saved to  : {OUTPUT_PATH}")
    print("="*60 + "\n")

if __name__ == "__main__":
    main()
