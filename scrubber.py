"""
EIS M&A Scrubbing Tool
======================
Evaluates Revi.AI target lists against EIS investment criteria and outputs
a formatted Excel workbook with three tabs:

  Summary        — run stats and criteria reference
  Screened       — all targets scored and sorted by fit, best to worst
  Broker Package — Strong Fit + Partial Fit companies, clean for handoff
  Raw Data       — original Revi.AI input preserved

Usage:
  python scrubber.py <revi_export.csv>
  python scrubber.py <revi_export.csv> --output my_output.xlsx
"""

import sys
import argparse
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path
from datetime import datetime


# ── EIS INVESTMENT CRITERIA ───────────────────────────────────────────────────
#
# Three core acquisition types:
#   1. Value Added Distribution
#   2. Critical Power Services  (Replacement, Repair, Field Service)
#   3. Component Distribution & MRO  ("Need it now")
#
# Sector focus: Critical Power / Critical Infrastructure
# General themes: Industrial, Power Generation, PUI, Healthcare Products
# Revenue: $5M – $150M  |  Geography: US & Canada
# Business model: Distribution, Integrators, Manufacturer Reps, Field Service

# Keywords mapped to Critical Power / Critical Infrastructure (high value)
CRITICAL_POWER_KEYWORDS = [
    "generator", "genset", "diesel generator", "natural gas generator", "standby generator",
    "transformer", "distribution transformer", "power transformer", "pad-mount transformer",
    "switchgear", "switch gear", "low voltage switchgear", "medium voltage switchgear",
    "ups", "uninterruptible power supply", "uninterruptible power",
    "substation", "substations", "distribution substation",
    "utility line", "utility component", "utility infrastructure", "transmission line",
    "data center", "datacenter", "data centre", "colocation",
    "energy storage", "battery storage", "ess", "bess", "battery energy storage",
    "solar panel", "photovoltaic", "pv panel", "solar installation", "solar inverter",
    "wind turbine", "wind power", "wind energy", "wind farm",
    "wastewater", "water treatment", "water utility", "water infrastructure",
    "motor repair", "electromechanical", "electric motor", "motor winding", "motor rewinding",
    "critical power", "critical infrastructure",
    "power distribution", "electrical distribution", "distribution equipment",
    "mro", "maintenance repair", "maintenance repair and operations",
    "field service", "repair service", "replacement parts", "spare parts",
    "circuit breaker", "disconnect switch", "relay", "metering",
    "electrical contractor", "electrical service", "electrical maintenance",
    "industrial generator", "portable power", "rental power",
]

# General industrial / broader themes (lower weight)
GENERAL_INDUSTRIAL_KEYWORDS = [
    "industrial", "power generation", "power utility", "power utilities",
    "infrastructure", "electrical equipment", "electrical supply", "electrical components",
    "healthcare", "medical equipment", "medical supply", "hospital supply",
    "automation", "controls", "instrumentation", "plc", "scada", "dcs",
    "heavy equipment", "industrial distribution", "oem parts", "parts distribution",
    "mechanical", "hvac", "pump", "valve", "compressor", "fluid power",
    "construction equipment", "utility contractor", "utility services",
]

# Business model scoring map  {normalized term → score (0-3)}
BM_SCORES = {
    "value added distribution": 3,
    "value-added distribution": 3,
    "component distribution": 3,
    "distribution": 3,
    "distributor": 3,
    "mro": 3,
    "field service": 3,
    "repair": 3,
    "manufacturer rep": 3,
    "manufacturers rep": 3,
    "manufacturer's rep": 3,
    "rep firm": 3,
    "integrator": 3,
    "systems integrator": 3,
    "system integrator": 3,
    "service": 2,
    "maintenance": 2,
    "representative": 2,
}

# Explicitly disqualifying business models
BM_DISQUALIFIERS = [
    "manufacturer", "manufacturing", "oem manufacturer",
    "saas", "software as a service", "software",
    "staffing", "recruitment",
    "insurance", "financial services", "banking",
    "retail", "e-commerce", "ecommerce",
]

REVENUE_MIN = 5_000_000
REVENUE_MAX = 150_000_000

QUALIFYING_COUNTRIES = {
    "us", "usa", "united states", "united states of america",
    "canada", "ca",
}


# ── SCORING LOGIC ─────────────────────────────────────────────────────────────

def _norm(val) -> str:
    """Lowercase and strip a value for keyword matching."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return str(val).lower().strip()


def score_sector(row: dict) -> tuple[int, str]:
    """
    Score 0–3 based on sector / theme fit.

    Critical Power keywords are weighted heavily; general industrial terms
    provide a fallback signal.
    """
    corpus = " ".join([
        _norm(row.get("Description")),
        _norm(row.get("Analysis")),
        _norm(row.get("Business Model")),
        _norm(row.get("Tap Box Types Offered")),
    ])

    critical_hits = [kw for kw in CRITICAL_POWER_KEYWORDS if kw in corpus]
    general_hits  = [kw for kw in GENERAL_INDUSTRIAL_KEYWORDS if kw in corpus]

    if len(critical_hits) >= 2:
        return 3, f"Strong critical power signals: {', '.join(critical_hits[:4])}"
    if len(critical_hits) == 1:
        return 2, f"Critical power keyword: '{critical_hits[0]}'"
    if len(general_hits) >= 2:
        return 2, f"General industrial signals: {', '.join(general_hits[:3])}"
    if len(general_hits) == 1:
        return 1, f"Weak industrial signal: '{general_hits[0]}'"
    return 0, "No relevant sector keywords found"


def score_business_model(row: dict) -> tuple[int, str]:
    """
    Score 0–3 based on business model fit.

    Checks the explicit Business Model field first, then falls back to
    description inference (with a 1-point penalty for uncertainty).
    """
    bm_field = _norm(row.get("Business Model"))
    desc     = _norm(row.get("Description"))

    # Hard disqualifiers take priority
    for disq in BM_DISQUALIFIERS:
        if disq in bm_field:
            return 0, f"Disqualifying business model: '{row.get('Business Model')}'"

    # Explicit field match
    for term, pts in BM_SCORES.items():
        if term in bm_field:
            return pts, f"Business model '{row.get('Business Model')}' qualifies"

    # Infer from description
    for term, pts in BM_SCORES.items():
        if term in desc:
            return max(pts - 1, 1), f"Inferred from description ('{term}')"

    if bm_field:
        return 1, f"Business model '{row.get('Business Model')}' — manual review needed"
    return 1, "Business model not specified — manual review needed"


def _parse_revenue(val) -> float | None:
    """Parse revenue strings like '$12.5M', '12500000', '150K', etc."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).replace("$", "").replace(",", "").strip()
    if not s or s.lower() in ("nan", "none", "n/a", ""):
        return None
    try:
        if s.lower().endswith("b"):
            return float(s[:-1]) * 1_000_000_000
        if s.lower().endswith("m"):
            return float(s[:-1]) * 1_000_000
        if s.lower().endswith("k"):
            return float(s[:-1]) * 1_000
        return float(s)
    except ValueError:
        return None


def score_revenue(row: dict) -> tuple[int, str]:
    """
    Score 0–2 based on revenue fit ($5M–$150M).

    Uses Revenue field first; falls back to Revenue Estimate.
    """
    rev = _parse_revenue(row.get("Revenue")) or _parse_revenue(row.get("Revenue Estimate"))

    if rev is None:
        return 1, "Revenue unknown — verify before passing to broker"

    rev_str = f"${rev / 1_000_000:.1f}M"
    if REVENUE_MIN <= rev <= REVENUE_MAX:
        return 2, f"Revenue {rev_str} within $5M–$150M target range"
    if rev < REVENUE_MIN:
        return 0, f"Revenue {rev_str} below $5M minimum"
    return 0, f"Revenue {rev_str} above $150M maximum"


def score_geography(row: dict) -> tuple[int, str]:
    """Score 0–1 based on geography (US & Canada only)."""
    country = _norm(row.get("Country"))
    city    = str(row.get("City", "")).strip()
    state   = str(row.get("State", "")).strip()
    loc     = f"{city}, {state}".strip(", ")

    if not country:
        return 1, f"Geography not specified — assumed US/Canada ({loc})"
    if country in QUALIFYING_COUNTRIES:
        return 1, f"{loc} — qualifies (US/Canada)"
    return 0, f"Country '{row.get('Country')}' outside US & Canada"


def score_ownership(row: dict) -> tuple[int, str]:
    """
    Score 0–1 based on ownership suitability for tuck-in M&A.

    VC-backed and subsidiaries are disqualified.
    PE-backed is flagged but not disqualified (may be available).
    """
    ownership = _norm(row.get("Ownership"))

    def _has(field):
        v = row.get(field)
        return bool(v) and _norm(v) not in ("nan", "none", "")

    if _has("VC Investors"):
        return 0, f"VC-backed: {row.get('VC Investors')}"
    if _has("Parent Company"):
        return 0, f"Subsidiary of {row.get('Parent Company')}"
    if "public" in ownership:
        return 0, "Publicly traded — not a tuck-in candidate"
    if _has("PE Investors"):
        return 1, f"PE-backed — may be available for exit: {row.get('PE Investors')}"
    if "private" in ownership or not ownership:
        return 1, "Private / owner-operated"
    return 1, f"Ownership: {row.get('Ownership', 'Unknown')}"


def score_target(row: dict) -> dict:
    """
    Run all five scoring dimensions and return a results dict.

    Scoring:
      Sector (0–3) + Business Model (0–3) + Revenue (0–2) +
      Geography (0–1) + Ownership (0–1) = 0–10

    Fit thresholds:
      7–10 → Strong Fit   (pass to broker)
      4–6  → Partial Fit  (review before passing)
      0–3  → No Fit       (decline)
    """
    s_sec,  n_sec  = score_sector(row)
    s_bm,   n_bm   = score_business_model(row)
    s_rev,  n_rev  = score_revenue(row)
    s_geo,  n_geo  = score_geography(row)
    s_own,  n_own  = score_ownership(row)

    total = s_sec + s_bm + s_rev + s_geo + s_own

    if total >= 7:
        fit = "Strong Fit"
    elif total >= 4:
        fit = "Partial Fit"
    else:
        fit = "No Fit"

    reasoning = " | ".join(filter(None, [n_sec, n_bm, n_rev, n_geo, n_own]))

    return {
        "Score":                      total,
        "Max Score":                  10,
        "Fit":                        fit,
        "Sector Score (0-3)":         s_sec,
        "Business Model Score (0-3)": s_bm,
        "Revenue Score (0-2)":        s_rev,
        "Geography Score (0-1)":      s_geo,
        "Ownership Score (0-1)":      s_own,
        "Reasoning":                  reasoning,
    }


# ── EXCEL GENERATION ──────────────────────────────────────────────────────────

PALETTE = {
    "strong":      "C6EFCE",   # green
    "partial":     "FFEB9C",   # yellow
    "no_fit":      "FFC7CE",   # red/pink
    "header_bg":   "1F3864",   # dark navy
    "header_fg":   "FFFFFF",
    "accent":      "2E75B6",   # blue
    "title":       "1F3864",
}


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _fit_fill(fit: str) -> PatternFill:
    return _fill({"Strong Fit": PALETTE["strong"],
                  "Partial Fit": PALETTE["partial"],
                  "No Fit": PALETTE["no_fit"]}.get(fit, "FFFFFF"))


def _apply_header_row(ws, row_num: int, n_cols: int):
    fill = _fill(PALETTE["header_bg"])
    font = Font(bold=True, color=PALETTE["header_fg"], size=10)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in range(1, n_cols + 1):
        c = ws.cell(row=row_num, column=col)
        c.fill = fill
        c.font = font
        c.alignment = align
    ws.row_dimensions[row_num].height = 28


def _set_widths(ws, widths: dict):
    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w


def _write_sheet(ws, columns: list[str], df: pd.DataFrame,
                 fit_col: str = "Fit", freeze: str = "A2"):
    # Header
    for ci, col in enumerate(columns, 1):
        ws.cell(row=1, column=ci, value=col)
    _apply_header_row(ws, 1, len(columns))
    if freeze:
        ws.freeze_panes = freeze

    # Data
    for ri, (_, row) in enumerate(df.iterrows(), 2):
        for ci, col in enumerate(columns, 1):
            val = row.get(col, "")
            # Convert NaN / None to empty string for Excel
            if isinstance(val, float) and pd.isna(val):
                val = ""
            c = ws.cell(row=ri, column=ci, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if col == fit_col:
                c.fill = _fit_fill(str(val))
                c.font = Font(bold=True, size=9)
            if col == "Score":
                c.font = Font(bold=True)


def generate_excel(df_raw: pd.DataFrame, df_scored: pd.DataFrame, output_path: Path):
    wb = openpyxl.Workbook()

    df_sorted = df_scored.sort_values("Score", ascending=False).reset_index(drop=True)
    df_broker = df_sorted[df_sorted["Fit"].isin(["Strong Fit", "Partial Fit"])].copy()

    # ── SUMMARY ──────────────────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Summary"

    total   = len(df_scored)
    strong  = (df_scored["Fit"] == "Strong Fit").sum()
    partial = (df_scored["Fit"] == "Partial Fit").sum()
    no_fit  = (df_scored["Fit"] == "No Fit").sum()

    summary_rows = [
        ("EIS M&A Scrubbing Tool",              "",                                        "title"),
        ("",                                    "",                                        None),
        ("Run Date",                            datetime.now().strftime("%B %d, %Y"),      None),
        ("Total Targets Evaluated",             total,                                     None),
        ("",                                    "",                                        None),
        ("RESULTS",                             "",                                        "section"),
        ("Strong Fit  — Pass to Broker",        strong,                                    "strong"),
        ("Partial Fit — Needs Review",          partial,                                   "partial"),
        ("No Fit      — Decline",               no_fit,                                    "no_fit"),
        ("",                                    "",                                        None),
        ("EIS CRITERIA SUMMARY",                "",                                        "section"),
        ("Revenue Range",                       "$5M – $150M",                             None),
        ("Geography",                           "US & Canada",                             None),
        ("Business Models",                     "Distribution, Field Service, Integrators, Manufacturer Reps", None),
        ("Sectors",                             "Critical Power, Power Utilities Infrastructure, Industrial, Healthcare", None),
        ("",                                    "",                                        None),
        ("SCORING BREAKDOWN",                   "",                                        "section"),
        ("Sector Fit",                          "0–3 pts  (critical power keywords in description/analysis)", None),
        ("Business Model Fit",                  "0–3 pts  (distribution, field service, integrator, mfr rep)", None),
        ("Revenue Fit",                         "0–2 pts  ($5M–$150M = 2, unknown = 1, out of range = 0)", None),
        ("Geography Fit",                       "0–1 pt   (US or Canada)", None),
        ("Ownership Fit",                       "0–1 pt   (private/owner-op = 1, VC-backed/subsidiary = 0)", None),
        ("",                                    "",                                        None),
        ("Strong Fit threshold",                "≥ 7 / 10",                                None),
        ("Partial Fit threshold",               "4–6 / 10",                                None),
        ("No Fit threshold",                    "≤ 3 / 10",                                None),
    ]

    for ri, (label, value, style) in enumerate(summary_rows, 1):
        ca = ws_sum.cell(row=ri, column=1, value=label)
        cb = ws_sum.cell(row=ri, column=2, value=value)
        if style == "title":
            ca.font = Font(bold=True, size=16, color=PALETTE["title"])
        elif style == "section":
            ca.font = Font(bold=True, size=11, color=PALETTE["accent"])
        elif style in ("strong", "partial", "no_fit"):
            cb.fill = _fill(PALETTE[style])
            cb.font = Font(bold=True)

    ws_sum.column_dimensions["A"].width = 38
    ws_sum.column_dimensions["B"].width = 65

    # ── SCREENED ─────────────────────────────────────────────────────────────
    ws_screen = wb.create_sheet("Screened")

    screened_cols = [
        "Company", "Website", "Description",
        "Revenue", "Revenue Estimate",
        "City", "State", "Country",
        "Ownership", "Business Model",
        "Score", "Max Score", "Fit",
        "Sector Score (0-3)", "Business Model Score (0-3)",
        "Revenue Score (0-2)", "Geography Score (0-1)", "Ownership Score (0-1)",
        "Reasoning",
    ]
    _write_sheet(ws_screen, screened_cols, df_sorted)
    _set_widths(ws_screen, {
        "A": 28, "B": 22, "C": 50,
        "D": 13, "E": 13,
        "F": 14, "G": 8,  "H": 10,
        "I": 18, "J": 22,
        "K": 8,  "L": 10, "M": 14,
        "N": 12, "O": 15, "P": 13, "Q": 13, "R": 14,
        "S": 60,
    })

    # ── BROKER PACKAGE ────────────────────────────────────────────────────────
    ws_broker = wb.create_sheet("Broker Package")

    broker_cols = [
        "Company", "Website", "Description",
        "Revenue", "Revenue Estimate",
        "City", "State", "Country",
        "Business Model", "Ownership",
        "Contact Name 1", "Contact Title 1", "Contact Email 1", "Contact LinkedIn 1",
        "Fit", "Score", "Reasoning",
    ]
    _write_sheet(ws_broker, broker_cols, df_broker)
    _set_widths(ws_broker, {
        "A": 28, "B": 22, "C": 55,
        "D": 13, "E": 13,
        "F": 14, "G": 8,  "H": 10,
        "I": 22, "J": 18,
        "K": 24, "L": 26, "M": 30, "N": 34,
        "O": 14, "P": 8,  "Q": 60,
    })

    # ── RAW DATA ──────────────────────────────────────────────────────────────
    ws_raw = wb.create_sheet("Raw Data")
    raw_cols = list(df_raw.columns)
    _write_sheet(ws_raw, raw_cols, df_raw, fit_col=None, freeze="A2")
    for ci in range(1, len(raw_cols) + 1):
        ws_raw.column_dimensions[get_column_letter(ci)].width = 22

    wb.save(output_path)
    print(f"\nOutput saved to: {output_path}")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="EIS M&A Scrubbing Tool — score Revi.AI targets against EIS criteria."
    )
    parser.add_argument(
        "input",
        help="Path to the Revi.AI CSV export file",
    )
    parser.add_argument(
        "--output", "-o",
        default=None,
        help="Output Excel file path (default: EIS_Screened_YYYYMMDD.xlsx)",
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Error: File not found — {input_path}")
        sys.exit(1)

    print(f"Loading:  {input_path}")
    df_raw = pd.read_csv(input_path)
    print(f"Targets:  {len(df_raw)} companies loaded")

    print("Scoring against EIS criteria...")
    scores = [score_target(row.to_dict()) for _, row in df_raw.iterrows()]
    df_scores  = pd.DataFrame(scores)
    df_scored  = pd.concat([df_raw.reset_index(drop=True), df_scores], axis=1)

    strong  = (df_scores["Fit"] == "Strong Fit").sum()
    partial = (df_scores["Fit"] == "Partial Fit").sum()
    no_fit  = (df_scores["Fit"] == "No Fit").sum()

    print(f"\nResults:")
    print(f"  Strong Fit   (pass to broker)  : {strong}")
    print(f"  Partial Fit  (needs review)     : {partial}")
    print(f"  No Fit       (decline)          : {no_fit}")

    output_path = Path(args.output) if args.output else \
                  Path(f"EIS_Screened_{datetime.now().strftime('%Y%m%d')}.xlsx")

    generate_excel(df_raw, df_scored, output_path)


if __name__ == "__main__":
    main()
