#!/usr/bin/env python3
"""
Exchange data discovery: scan folder, classify files, suggest exchange type.

Usage:
  python3 discover.py --folder /path/to/folder --exchange ExchangeName
  python3 discover.py --folder /path/to/folder            # auto-detect name
  python3 discover.py --exchange Kraken                   # no folder, defaults only

Output: JSON printed to stdout
{
  "name": "Kraken",
  "suggested_type": "C",
  "vol_csvs": [{"path": "...", "exchange": "kraken", "kind": "spot"}],
  "model_excels": [{"path": "...", "sheet_names": [...]}],
  "report_pdfs": [{"path": "...", "pages": 12}],
  "docs": [{"path": "...", "size_kb": 23}],
  "summary": "Found 2 CSVs, 1 Excel, 3 PDFs. Suggested type: C (TradFi Hybrid)"
}
"""

import os
import sys
import json
import argparse
import re
from pathlib import Path

# Exchange type classification rules
TYPE_SIGNALS = {
    "A": {
        "names": ["coinbase", "gemini", "bullish", "bitstamp"],
        "file_patterns": ["coinbase", "gemini", "bullish", "shareholder.*letter", "q[1-4].*25.*letter"],
        "keywords": ["staking", "subscription", "base l2", "prime", "custody"],
    },
    "B": {
        "names": ["okx", "binance", "bybit", "kucoin", "huobi", "htx", "okb", "bnb"],
        "file_patterns": ["okx", "binance", "bybit", "kucoin", "perp", "futures.*volume"],
        "keywords": ["perpetual", "perp", "token burn", "buyback", "launchpad", "token economics"],
    },
    "C": {
        "names": ["kraken", "edx", "ninjatrader"],
        "file_patterns": ["kraken", "ninjatrader", "edx"],
        "keywords": ["ninjatrader", "equities", "tradfi", "futures broker", "multi.*jurisdict"],
    },
    "D": {
        "names": ["upbit", "bithumb", "bitflyer", "bitkub", "korbit", "coinone"],
        "file_patterns": ["upbit", "bithumb", "bitflyer", "bitkub", "korean", "krw"],
        "keywords": ["krw", "won", "korea", "monopoly", "fsc", "kbank", "k-bank"],
    },
}

FILE_EXTENSIONS = {
    "csv":   [".csv"],
    "excel": [".xlsx", ".xlsm", ".xls"],
    "pdf":   [".pdf"],
    "doc":   [".docx", ".doc"],
}

VOLUME_CSV_PATTERNS = [
    r"spot.*volume", r"volume.*spot", r"trading.*volume", r".*spot.*\d{4}",
    r"krakenspot", r"upbit.*spot", r"coinbase.*spot", r"binance.*spot",
]


def classify_exchange_type(name: str, all_text: str) -> str:
    """Return A/B/C/D based on name and file content signals."""
    name_lower = name.lower()
    text_lower = all_text.lower()

    scores = {t: 0 for t in "ABCD"}

    for etype, signals in TYPE_SIGNALS.items():
        for n in signals["names"]:
            if n in name_lower:
                scores[etype] += 10
        for pat in signals["file_patterns"]:
            if re.search(pat, text_lower):
                scores[etype] += 3
        for kw in signals["keywords"]:
            if kw in text_lower:
                scores[etype] += 1

    best = max(scores, key=lambda k: scores[k])
    return best if scores[best] > 0 else "A"  # default to A if no signal


def is_volume_csv(filename: str) -> bool:
    fname = Path(filename).stem.lower()
    return any(re.search(p, fname) for p in VOLUME_CSV_PATTERNS)


def describe_excel(path: str) -> dict:
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        return {"path": path, "sheet_names": wb.sheetnames, "size_kb": round(os.path.getsize(path) / 1024, 1)}
    except Exception as e:
        return {"path": path, "sheet_names": [], "error": str(e)}


def describe_pdf(path: str) -> dict:
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            return {"path": path, "pages": len(pdf.pages), "size_kb": round(os.path.getsize(path) / 1024, 1)}
    except Exception:
        return {"path": path, "pages": -1, "size_kb": round(os.path.getsize(path) / 1024, 1)}


def scan_folder(folder: str) -> dict:
    """Scan folder recursively, categorize all files."""
    result = {"vol_csvs": [], "model_excels": [], "report_pdfs": [], "docs": []}
    all_names = []

    for root, dirs, files in os.walk(folder):
        # Skip hidden dirs
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for f in files:
            if f.startswith("."):
                continue
            fpath = os.path.join(root, f)
            ext = Path(f).suffix.lower()
            all_names.append(f.lower())

            if ext in FILE_EXTENSIONS["csv"]:
                entry = {"path": fpath, "filename": f, "is_volume": is_volume_csv(f)}
                if is_volume_csv(f):
                    result["vol_csvs"].append(entry)
                # (non-volume CSVs are skipped; add to docs if needed)
            elif ext in FILE_EXTENSIONS["excel"]:
                result["model_excels"].append(describe_excel(fpath))
            elif ext in FILE_EXTENSIONS["pdf"]:
                result["report_pdfs"].append(describe_pdf(fpath))
            elif ext in FILE_EXTENSIONS["doc"]:
                result["docs"].append({"path": fpath, "filename": f,
                                        "size_kb": round(os.path.getsize(fpath) / 1024, 1)})

    return result, " ".join(all_names)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", default=None)
    parser.add_argument("--exchange", default="Unknown")
    args = parser.parse_args()

    output = {
        "name": args.exchange,
        "suggested_type": "A",
        "vol_csvs": [],
        "model_excels": [],
        "report_pdfs": [],
        "docs": [],
        "summary": "",
    }

    all_text = args.exchange

    if args.folder and os.path.isdir(args.folder):
        files, file_text = scan_folder(args.folder)
        output.update(files)
        all_text += " " + file_text

        # Try to infer exchange name from folder/files if not provided
        if args.exchange == "Unknown":
            folder_name = Path(args.folder).name.lower()
            output["name"] = folder_name.replace("-", " ").replace("_", " ").title()

    output["suggested_type"] = classify_exchange_type(output["name"], all_text)

    type_names = {"A": "US Regulated", "B": "Global Offshore + Token",
                  "C": "TradFi Hybrid", "D": "Regional Monopoly"}
    t = output["suggested_type"]
    output["summary"] = (
        f"Found {len(output['vol_csvs'])} volume CSVs, "
        f"{len(output['model_excels'])} Excel models, "
        f"{len(output['report_pdfs'])} PDFs, "
        f"{len(output['docs'])} docs. "
        f"Suggested type: {t} ({type_names[t]})"
    )

    print(json.dumps(output, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
