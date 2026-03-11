#!/usr/bin/env python3
"""
Extract financial data from discovered exchange files + web search.

Usage:
  python3 extract.py --files '[{"path":"...", "is_volume":true}, ...]' \
                     --exchange Kraken --type C

Priority: local CSV > local Excel > local PDF/DOCX > web > type defaults

Output: config.json written to /tmp/[exchange]_config.json
"""

import json
import argparse
import os
import re
import sys
from pathlib import Path
from datetime import datetime

# ── Type default assumptions ──────────────────────────────────────────────────
TYPE_DEFAULTS = {
    "A": {
        "take_rate_bps": 5,
        "spot_vol_2024a": None,  # must come from CSV or web
        "spot_vol_growth_base": [0.15, 0.18, 0.15, 0.12, 0.10],
        "variable_cost_pct": 0.20,
        "fixed_cost_2025a": None,  # set relative to revenue
        "fixed_cost_growth_pct": 0.08,
        "da_m_start": None,
        "sbc_pct_of_rev": 0.06,
        "capex_pct_of_rev": 0.03,
        "dwc_m": 10,
        "tax_rate": 0.21,
        "wacc": {"bear": 0.15, "base": 0.13, "bull": 0.12},
        "exit_mult": {"bear": 10, "base": 15, "bull": 20},
        "bear_vol_mult": [0.60, 0.65, 0.70, 0.78, 0.85],
        "bull_vol_mult": [1.20, 1.30, 1.42, 1.52, 1.62],
        "has_token": False,
        "has_staking": True,
        "has_subscriptions": True,
        "has_derivatives": True,
        "has_trad_fi": False,
        "has_interest": False,
    },
    "B": {
        "take_rate_bps": 3,
        "perp_take_rate_bps": 2,
        "perp_to_spot_ratio": 4.0,
        "spot_vol_growth_base": [0.18, 0.22, 0.18, 0.15, 0.12],
        "variable_cost_pct": 0.15,
        "fixed_cost_growth_pct": 0.08,
        "sbc_pct_of_rev": 0.04,
        "capex_pct_of_rev": 0.02,
        "dwc_m": 5,
        "tax_rate": 0.10,
        "wacc": {"bear": 0.18, "base": 0.15, "bull": 0.13},
        "exit_mult": {"bear": 8, "base": 12, "bull": 18},
        "bear_vol_mult": [0.55, 0.60, 0.65, 0.72, 0.80],
        "bull_vol_mult": [1.30, 1.48, 1.68, 1.88, 2.10],
        "has_token": True,
        "has_staking": True,
        "has_subscriptions": False,
        "has_derivatives": True,
        "has_trad_fi": False,
        "has_interest": False,
    },
    "C": {
        "take_rate_bps": 6,
        "spot_vol_growth_base": [0.20, 0.18, 0.15, 0.12, 0.10],
        "variable_cost_pct": 0.20,
        "fixed_cost_growth_pct": 0.07,
        "sbc_pct_of_rev": 0.07,
        "capex_pct_of_rev": 0.03,
        "dwc_m": 5,
        "tax_rate": 0.21,
        "wacc": {"bear": 0.15, "base": 0.13, "bull": 0.12},
        "exit_mult": {"bear": 10, "base": 15, "bull": 20},
        "bear_vol_mult": [0.60, 0.65, 0.70, 0.78, 0.85],
        "bull_vol_mult": [1.20, 1.30, 1.42, 1.52, 1.62],
        "has_token": False,
        "has_staking": True,
        "has_subscriptions": False,
        "has_derivatives": False,
        "has_trad_fi": True,
        "has_interest": False,
    },
    "D": {
        "take_rate_bps": 8,
        "spot_vol_growth_base": [0.20, 0.15, 0.10, 0.08, 0.08],
        "variable_cost_pct": 0.08,
        "fixed_cost_growth_pct": 0.05,
        "sbc_pct_of_rev": 0.02,
        "capex_pct_of_rev": 0.02,
        "dwc_m": 5,
        "tax_rate": 0.242,
        "wacc": {"bear": 0.14, "base": 0.12, "bull": 0.11},
        "exit_mult": {"bear": 12, "base": 18, "bull": 25},
        "bear_vol_mult": [0.55, 0.62, 0.68, 0.75, 0.82],
        "bull_vol_mult": [1.25, 1.40, 1.58, 1.75, 1.92],
        "has_token": False,
        "has_staking": False,
        "has_subscriptions": False,
        "has_derivatives": False,
        "has_trad_fi": False,
        "has_interest": True,
    },
}

# Web search query templates per type
WEB_QUERIES = {
    "A": [
        "{name} annual transaction revenue 2024 2025",
        "{name} shareholder letter Q4 2025",
        "{name} staking revenue 2025",
        "Coinbase COIN EV revenue multiple 2026",
    ],
    "B": [
        "{name} annual revenue 2024 2025 estimate",
        "{name} trading volume market share 2025 CoinGecko",
        "{name} token buyback burn 2025 annual",
        "{name} platform chain TVL DeFiLlama",
        "BNB market cap 2026",
    ],
    "C": [
        "{name} annual revenue 2024 2025",
        "{name} shareholder letter 2025 2026",
        "{name} staking revenue breakdown",
        "NinjaTrader annual revenue 2025",
        "{name} IPO valuation 2025 2026",
    ],
    "D": [
        "{name} annual revenue 2024 2025",
        "{name} trading volume market share {country} 2025",
        "{name} parent company financial results 2025",
        "{name} valuation estimate 2025 2026",
        "Upbit Dunamu valuation 2025 2026",
    ],
}


def extract_csv_volumes(csv_path: str) -> dict:
    """Read a CoinGecko-style volume CSV, return monthly aggregation."""
    try:
        import pandas as pd
        df = pd.read_csv(csv_path)
        df['date'] = pd.to_datetime(df['snapped_at'])
        df['vol'] = pd.to_numeric(df['volume'], errors='coerce')
        df['vol_b'] = df['vol'] / 1e9
        df['ym'] = df['date'].dt.to_period('M')
        monthly = df.groupby('ym')['vol_b'].sum().reset_index()
        monthly['vol_b'] = monthly['vol_b'].round(1)
        total = round(float(monthly['vol_b'].sum()), 1)
        daily_mean = round(float(df['vol_b'].mean()), 2)
        return {
            "vol_2025a": total,
            "daily_mean": daily_mean,
            "monthly": [(str(r.ym), r.vol_b) for r in monthly.itertuples()],
            "source": "csv",
        }
    except Exception as e:
        return {"error": str(e), "source": "csv"}


def extract_excel_assumptions(excel_path: str) -> dict:
    """Read an existing valuation Excel for key blue-cell inputs."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        extracted = {"source": "excel", "path": excel_path, "sheets": {}}

        for sname in wb.sheetnames:
            ws = wb[sname]
            sheet_data = {}
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    if cell.value is None:
                        continue
                    # Blue font = user input
                    if (cell.font and cell.font.color and
                            str(cell.font.color.rgb).upper() in ("FF0000FF", "0000FF")):
                        sheet_data[cell.coordinate] = cell.value
            if sheet_data:
                extracted["sheets"][sname] = sheet_data
        return extracted
    except Exception as e:
        return {"error": str(e), "source": "excel"}


def extract_pdf_metrics(pdf_path: str) -> dict:
    """Extract key financial metrics from a PDF shareholder letter / report."""
    try:
        import pdfplumber
        text = ""
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages[:20]:  # cap at 20 pages
                t = page.extract_text()
                if t:
                    text += t + "\n"

        metrics = {}

        # Revenue patterns
        rev_patterns = [
            r"(?:net revenue|total revenue|net revenues?)[^\n\d$]{0,20}\$\s*([\d,\.]+)\s*(billion|million|B|M)",
            r"\$\s*([\d,\.]+)\s*(billion|million|B|M)\s+(?:in\s+)?(?:net\s+)?revenue",
            r"revenue[^\n]{0,30}([\d,\.]+)\s*(billion|million|B|M)",
        ]
        for pat in rev_patterns:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                val = float(m.group(1).replace(",", ""))
                unit = m.group(2).upper()
                if unit in ("B", "BILLION"):
                    metrics["revenue_b"] = val
                else:
                    metrics["revenue_b"] = round(val / 1000, 2)
                break

        # Volume patterns
        vol_patterns = [
            r"(?:trading volume|transaction volume|spot volume)[^\n\d$]{0,20}\$?\s*([\d,\.]+)\s*(trillion|billion|T|B)",
            r"\$\s*([\d,\.]+)\s*(trillion|billion|T|B)\s+(?:in\s+)?(?:trading\s+)?volume",
        ]
        for pat in vol_patterns:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                val = float(m.group(1).replace(",", ""))
                unit = m.group(2).upper()
                if unit in ("T", "TRILLION"):
                    metrics["volume_b"] = val * 1000
                else:
                    metrics["volume_b"] = val
                break

        # EBITDA / net income
        ebitda_patterns = [
            r"(?:adjusted ebitda|ebitda)[^\n\d$]{0,20}\$\s*([\d,\.]+)\s*(billion|million|B|M)",
        ]
        for pat in ebitda_patterns:
            m = re.search(pat, text, re.IGNORECASE)
            if m:
                val = float(m.group(1).replace(",", ""))
                unit = m.group(2).upper()
                metrics["ebitda_b"] = val if unit in ("B", "BILLION") else round(val / 1000, 2)
                break

        metrics["source"] = "pdf"
        metrics["path"] = pdf_path
        return metrics
    except Exception as e:
        return {"error": str(e), "source": "pdf"}


def build_config(exchange: str, etype: str, vol_data: dict, excel_data: dict,
                 pdf_metrics: dict, confirmed: dict) -> dict:
    """Merge all sources into a final config JSON."""
    defaults = TYPE_DEFAULTS.get(etype, TYPE_DEFAULTS["A"]).copy()

    # Override with confirmed user inputs
    defaults.update(confirmed)

    # Build spot volume array [2024A, 2025A, 2026E..2030E]
    vol_2025a = vol_data.get("vol_2025a") or pdf_metrics.get("volume_b") or defaults.get("vol_2025a_fallback", 500)
    vol_2024a = round(vol_2025a * 0.72, 0)  # conservative 28% growth 2024→2025

    growth = defaults["spot_vol_growth_base"]
    vols = [vol_2024a, vol_2025a]
    for g in growth:
        vols.append(round(vols[-1] * (1 + g), 0))

    config = {
        "exchange": {
            "name": exchange,
            "type": etype,
            "language": confirmed.get("language", "mixed"),
        },
        "data": {
            "vol_2025a": vol_2025a,
            "vol_2025a_source": vol_data.get("source", "default"),
            "spot_volumes": vols,
            "monthly_volumes": vol_data.get("monthly", []),
            "take_rate_bps": confirmed.get("take_rate_bps", defaults["take_rate_bps"]),
        },
        "assumptions": {k: v for k, v in defaults.items()
                        if k not in ("spot_vol_growth_base",)},
        "revenue_lines": {
            "spot": True,
            "staking": defaults.get("has_staking", False),
            "subscriptions": defaults.get("has_subscriptions", False),
            "derivatives_crypto": defaults.get("has_derivatives", False),
            "trad_fi": defaults.get("has_trad_fi", False),
            "interest": defaults.get("has_interest", False),
        },
        "token": None,
        "sources": {
            "vol": vol_data.get("source"),
            "excel": excel_data.get("path"),
            "pdf_metrics": pdf_metrics,
        },
    }

    if etype == "B":
        config["token"] = {
            "name": confirmed.get("token_name", exchange + " Token"),
            "ticker": confirmed.get("token_ticker", "???"),
        }

    return config


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--files", default="[]", help="JSON array of file dicts from discover.py")
    parser.add_argument("--exchange", default="Unknown")
    parser.add_argument("--type", default="A", dest="etype")
    parser.add_argument("--confirmed", default="{}", help="JSON of user-confirmed overrides")
    parser.add_argument("--output", default=None)
    args = parser.parse_args()

    try:
        files = json.loads(args.files)
    except json.JSONDecodeError:
        files = []
    try:
        confirmed = json.loads(args.confirmed)
    except json.JSONDecodeError:
        confirmed = {}

    # Extract from each file type
    vol_data = {}
    excel_data = {}
    pdf_metrics = {}

    for f in files:
        path = f.get("path", "")
        if not os.path.exists(path):
            continue
        ext = Path(path).suffix.lower()
        if ext == ".csv" and f.get("is_volume"):
            result = extract_csv_volumes(path)
            if "vol_2025a" in result and not vol_data.get("vol_2025a"):
                vol_data = result
        elif ext in (".xlsx", ".xlsm"):
            if not excel_data:
                excel_data = extract_excel_assumptions(path)
        elif ext == ".pdf":
            result = extract_pdf_metrics(path)
            if "revenue_b" in result:
                pdf_metrics = result

    config = build_config(args.exchange, args.etype, vol_data, excel_data, pdf_metrics, confirmed)

    out_path = args.output or f"/tmp/{args.exchange.lower()}_config.json"
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)

    print(f"Config written to: {out_path}")
    print(json.dumps(config, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
