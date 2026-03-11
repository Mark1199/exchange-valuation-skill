#!/usr/bin/env python3
"""
Exchange Valuation Excel Builder
Builds a complete Bear/Base/Bull valuation workbook from a config JSON.

Usage:
  python3 build_model.py --config /tmp/kraken_config.json
  python3 build_model.py --config /tmp/kraken_config.json --output ~/Desktop/kraken_v1.xlsx

Sheets produced:
  All types:  行业观点, 收入预测, 股权估值, 同类对比, 交易数据
  Type B add: 代币估值 (after 股权估值)

Config JSON format (produced by extract.py):
  exchange: {name, type, language}
  data: {vol_2025a, spot_volumes[7], take_rate_bps, monthly_volumes}
  assumptions: {wacc, exit_mult, bear_vol_mult, bull_vol_mult, tax_rate, ...}
  revenue_lines: {spot, staking, subscriptions, derivatives_crypto, trad_fi, interest}
  token: null | {name, ticker}
"""

import json
import argparse
import os
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ── Shared styles ─────────────────────────────────────────────────────────────
BLU  = Font(color='0000FF')
BLK  = Font(color='000000')
BLD  = Font(bold=True)
WHT  = Font(bold=True, color='FFFFFF')
RED  = Font(bold=True, color='8B0000')
GRN  = Font(bold=True, color='1B5E20')
NAVY = PatternFill('solid', fgColor='1A2332')
DNAV = PatternFill('solid', fgColor='2D4263')
BEAR = PatternFill('solid', fgColor='FEF2F2')
BULL = PatternFill('solid', fgColor='F0FDF4')
ALT  = PatternFill('solid', fgColor='F8FAFC')
YHDR = PatternFill('solid', fgColor='344D6E')
HILIT= PatternFill('solid', fgColor='E8F4FD')

P0='#,##0'; P1='0.0'; PP='0.0%'; PX='0.0"x"'
CL = get_column_letter

# ── Label helpers (bilingual) ─────────────────────────────────────────────────
LABELS = {
    "mixed": {
        "industry":   "行业观点",
        "revenue":    "收入预测",
        "equity":     "股权估值",
        "token":      "代币估值",
        "comps":      "同类对比",
        "trading":    "交易数据",
        "spot_vol":   "  Spot Volume ($B)",
        "take_rate":  "  Take Rate (bps)",
        "spot_rev":   "  Spot Revenue ($M)",
        "staking":    "  Staking/Earn ($M)",
        "subscript":  "  Subscriptions ($M)",
        "derivatives":"  Derivatives ($M)",
        "trad_fi":    "  TradFi Revenue ($M)",
        "interest":   "  Interest Income ($M)",
        "other":      "  Other ($M)",
        "non_trade":  "  Total Non-Trading ($M)",
        "base_rev":   "Base 总收入 ($M)",
        "var_cost_pct":"  Variable Cost %",
        "var_cost":   "  Variable Cost ($M)",
        "fixed_cost": "  Fixed Cost ($M)",
        "total_opex": "  Total OpEx ($M)",
        "ebit":       "  EBIT ($M)",
        "da":         "  D&A ($M)",
        "ebitda":     "  EBITDA ($M)",
        "ebitda_mg":  "  EBITDA Margin",
        "tax_rate":   "  Tax Rate",
        "nopat":      "  NOPAT ($M)",
        "sbc":        "  SBC ($M)",
        "capex":      "  CapEx ($M)",
        "dwc":        "  Delta WC ($M)",
        "base_ufcf":  "Base UFCF ($M)",
        "bear_case":  "== BEAR CASE ==",
        "bull_case":  "== BULL CASE ==",
        "bear_rev":   "Bear 总收入 ($M)",
        "bull_rev":   "Bull 总收入 ($M)",
        "bear_ufcf":  "Bear UFCF ($M)",
        "bull_ufcf":  "Bull UFCF ($M)",
        "base_dcf":   "Base DCF",
        "bear_dcf":   "Bear DCF",
        "bull_dcf":   "Bull DCF",
        "wacc":       "WACC",
        "exit_mult":  "Exit Mult (EBITDA)",
        "disc_factor":"Discount Factor",
        "pv_ufcf":    "PV of UFCF",
        "sum_pv":     "Sum PV UFCF ($M)",
        "term_val":   "Terminal Value ($M)",
        "pv_tv":      "PV of TV ($M)",
        "base_ev_m":  "Base EV ($M)",
        "base_ev_b":  ">>> Base EV ($B) <<<",
        "bear_ev_b":  ">>> Bear EV ($B) <<<",
        "bull_ev_b":  ">>> Bull EV ($B) <<<",
        "summary":    "汇总",
        "sensitivity":"Sensitivity ($B) — WACC × Exit Multiple",
        "scenario":   "情景",
        "ev_b":       "EV ($B)",
        "scenario_mult": "Exit Mult",
    },
    "en": {
        "industry":   "Industry View",
        "revenue":    "Revenue Model",
        "equity":     "Equity Valuation",
        "token":      "Token Valuation",
        "comps":      "Comparables",
        "trading":    "Trading Data",
        "spot_vol":   "  Spot Volume ($B)",
        "take_rate":  "  Take Rate (bps)",
        "spot_rev":   "  Spot Revenue ($M)",
        "staking":    "  Staking/Earn ($M)",
        "subscript":  "  Subscriptions ($M)",
        "derivatives":"  Derivatives ($M)",
        "trad_fi":    "  TradFi Revenue ($M)",
        "interest":   "  Interest Income ($M)",
        "other":      "  Other ($M)",
        "non_trade":  "  Total Non-Trading ($M)",
        "base_rev":   "Base Total Revenue ($M)",
        "var_cost_pct":"  Variable Cost %",
        "var_cost":   "  Variable Cost ($M)",
        "fixed_cost": "  Fixed Cost ($M)",
        "total_opex": "  Total OpEx ($M)",
        "ebit":       "  EBIT ($M)",
        "da":         "  D&A ($M)",
        "ebitda":     "  EBITDA ($M)",
        "ebitda_mg":  "  EBITDA Margin",
        "tax_rate":   "  Tax Rate",
        "nopat":      "  NOPAT ($M)",
        "sbc":        "  SBC ($M)",
        "capex":      "  CapEx ($M)",
        "dwc":        "  Delta WC ($M)",
        "base_ufcf":  "Base UFCF ($M)",
        "bear_case":  "== BEAR CASE ==",
        "bull_case":  "== BULL CASE ==",
        "bear_rev":   "Bear Total Revenue ($M)",
        "bull_rev":   "Bull Total Revenue ($M)",
        "bear_ufcf":  "Bear UFCF ($M)",
        "bull_ufcf":  "Bull UFCF ($M)",
        "base_dcf":   "Base DCF",
        "bear_dcf":   "Bear DCF",
        "bull_dcf":   "Bull DCF",
        "wacc":       "WACC",
        "exit_mult":  "Exit Mult (EBITDA)",
        "disc_factor":"Discount Factor",
        "pv_ufcf":    "PV of UFCF",
        "sum_pv":     "Sum PV UFCF ($M)",
        "term_val":   "Terminal Value ($M)",
        "pv_tv":      "PV of TV ($M)",
        "base_ev_m":  "Base EV ($M)",
        "base_ev_b":  ">>> Base EV ($B) <<<",
        "bear_ev_b":  ">>> Bear EV ($B) <<<",
        "bull_ev_b":  ">>> Bull EV ($B) <<<",
        "summary":    "Summary",
        "sensitivity":"Sensitivity ($B) — WACC × Exit Multiple",
        "scenario":   "Scenario",
        "ev_b":       "EV ($B)",
        "scenario_mult": "Exit Mult",
    },
}
LABELS["zh"] = LABELS["mixed"]  # Chinese same as mixed for now


# ── Cell helpers ──────────────────────────────────────────────────────────────
def H(ws, r, c, v, fill=NAVY, font=WHT, ha='center', mc=None):
    """Header cell. Use mc=None for rows where data is also written to adjacent cols."""
    if mc:
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=mc)
    cell = ws.cell(r, c, v)
    cell.fill = fill; cell.font = font
    cell.alignment = Alignment(horizontal=ha, vertical='center', wrap_text=False)
    ws.row_dimensions[r].height = 18
    return cell


def I(ws, r, c, v, fmt=None):
    """Input cell (blue)."""
    cell = ws.cell(r, c, v); cell.font = BLU
    if fmt: cell.number_format = fmt
    return cell


def F(ws, r, c, f, fmt=None):
    """Formula cell (black)."""
    cell = ws.cell(r, c, f); cell.font = BLK
    if fmt: cell.number_format = fmt
    return cell


def L(ws, r, c, v, bold=False):
    """Label cell."""
    cell = ws.cell(r, c, v); cell.font = BLD if bold else BLK
    return cell


def sec(ws, r, label, mc=9, fill=DNAV):
    """Full-row section header."""
    H(ws, r, 1, label, fill=fill, ha='left', mc=mc)


# ── Sheet builders ────────────────────────────────────────────────────────────

def build_industry_view(ws, cfg, lbl):
    """Sheet 1: 行业观点 — industry context and company overview."""
    name = cfg["exchange"]["name"]
    etype = cfg["exchange"]["type"]
    vol = cfg["data"]["vol_2025a"]

    type_desc = {"A": "US Regulated", "B": "Global Offshore + Token",
                 "C": "TradFi Hybrid", "D": "Regional Monopoly"}

    for c, w in enumerate([20, 55, 12, 12, 12], 1):
        ws.column_dimensions[CL(c)].width = w

    H(ws, 1, 1, f'{name} — {lbl["industry"]}', ha='left', mc=5)
    ws.row_dimensions[1].height = 28

    rows = [
        ("Exchange",     f'{name} | Type {etype}: {type_desc[etype]}'),
        ("2025A Vol",    f'${vol}B spot (source: {cfg["data"]["vol_2025a_source"]})'),
        ("Take Rate",    f'{cfg["data"]["take_rate_bps"]} bps'),
        ("Tax Rate",     f'{cfg["assumptions"].get("tax_rate", 0.21):.1%}'),
        ("Revenue Lines",", ".join(k for k, v in cfg["revenue_lines"].items() if v)),
        ("WACC",         f'Bear {cfg["assumptions"]["wacc"]["bear"]:.0%} | Base {cfg["assumptions"]["wacc"]["base"]:.0%} | Bull {cfg["assumptions"]["wacc"]["bull"]:.0%}'),
        ("Exit Mult",    f'Bear {cfg["assumptions"]["exit_mult"]["bear"]}x | Base {cfg["assumptions"]["exit_mult"]["base"]}x | Bull {cfg["assumptions"]["exit_mult"]["bull"]}x'),
        ("Token",        cfg["token"]["name"] if cfg.get("token") else "None"),
        ("Data Source",  cfg["data"]["vol_2025a_source"]),
        ("Notes",        "Blue cells = editable inputs. Formulas recalculate automatically."),
    ]

    for i, (k, v) in enumerate(rows):
        r = 3 + i
        ws.cell(r, 1).value = k; ws.cell(r, 1).font = BLD
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        ws.cell(r, 2).value = v; ws.cell(r, 2).font = BLK
        ws.cell(r, 2).alignment = Alignment(wrap_text=True)
        ws.row_dimensions[r].height = 20
        if i % 2 == 0:
            for c in range(1, 6): ws.cell(r, c).fill = ALT


def build_revenue_model(ws, cfg, lbl):
    """Sheet 2: 收入预测 — Base/Bear/Bull revenue and UFCF model."""
    for c, w in enumerate([30, 12, 12, 12, 12, 12, 12, 12, 10], 1):
        ws.column_dimensions[CL(c)].width = w

    YEARS = ['2024A', '2025A', '2026E', '2027E', '2028E', '2029E', '2030E']
    YR_COL = {y: i + 2 for i, y in enumerate(YEARS)}

    H(ws, 1, 1, f'{cfg["exchange"]["name"]} — {lbl["revenue"]}', ha='left', mc=9)
    ws.row_dimensions[1].height = 26

    assume = cfg["assumptions"]
    vols = cfg["data"]["spot_volumes"]
    bps  = cfg["data"]["take_rate_bps"]

    # ── Scenario multipliers (rows 3-10) ──────────────────────────────────────
    sec(ws, 3, 'Scenario Multipliers (2026E–2030E only)', mc=9, fill=NAVY)
    for i, y in enumerate(['2026E', '2027E', '2028E', '2029E', '2030E']):
        H(ws, 4, 4 + i, y, fill=DNAV)

    mults = [
        ('Bear Spot Vol mult', assume.get("bear_vol_mult", [0.6]*5)),
        ('Bull Spot Vol mult', assume.get("bull_vol_mult", [1.2]*5)),
        ('Bear NonTrade mult', assume.get("bear_nontrade_mult", [0.80, 0.83, 0.86, 0.89, 0.92])),
        ('Bull NonTrade mult', assume.get("bull_nontrade_mult", [1.10, 1.22, 1.35, 1.48, 1.60])),
        ('Bear Fixed mult',    assume.get("bear_fixed_mult",    [0.95]*5)),
        ('Bull Fixed mult',    assume.get("bull_fixed_mult",    [1.05, 1.08, 1.10, 1.12, 1.15])),
    ]
    for i, (lbl_txt, vals) in enumerate(mults):
        r = 5 + i
        L(ws, r, 1, lbl_txt)
        for j, v in enumerate(vals): I(ws, r, 4 + j, v, PP)

    # Year header row 12
    H(ws, 12, 1, 'Line Item', fill=YHDR, ha='left')
    for y, c in YR_COL.items(): H(ws, 12, c, y, fill=YHDR)

    # ── Trading Revenue (rows 13-17) ──────────────────────────────────────────
    sec(ws, 13, 'Trading Revenue', mc=9, fill=DNAV)

    L(ws, 14, 1, lbl["spot_vol"])
    for i, v in enumerate(vols): I(ws, 14, 2 + i, v, P0)

    L(ws, 15, 1, lbl["take_rate"])
    for c in range(2, 9): I(ws, 15, c, bps, P1)

    L(ws, 17, 1, lbl["spot_rev"], True)
    for c in range(2, 9): F(ws, 17, c, f'={CL(c)}14*{CL(c)}15/10', P0)

    # ── Non-Trading Revenue (rows 19-23) ──────────────────────────────────────
    rl = cfg["revenue_lines"]
    sec(ws, 19, 'Non-Trading Revenue', mc=9, fill=DNAV)

    nrow = 20
    nontrading_rows = []

    def nt_row(label, defaults):
        nonlocal nrow
        L(ws, nrow, 1, label)
        for i, v in enumerate(defaults): I(ws, nrow, 2 + i, v, P0)
        nontrading_rows.append(nrow)
        nrow += 1

    if rl.get("staking"):
        nt_row(lbl["staking"], [50, 80, 95, 115, 140, 170, 210])
    if rl.get("subscriptions"):
        nt_row(lbl["subscript"], [30, 50, 65, 85, 110, 140, 175])
    if rl.get("derivatives_crypto"):
        nt_row(lbl["derivatives"], [0, 20, 40, 70, 110, 160, 220])
    if rl.get("trad_fi"):
        nt_row(lbl["trad_fi"], [0, 60, 120, 170, 230, 300, 400])
    if rl.get("interest"):
        nt_row(lbl["interest"], [60, 100, 120, 130, 145, 160, 175])
    nt_row(lbl["other"], [15, 25, 30, 35, 40, 48, 58])

    # Total non-trading
    R_NT = nrow
    L(ws, R_NT, 1, lbl["non_trade"], True)
    sum_formula = '+'.join(f'{CL(2)}{r}' for r in nontrading_rows)
    for c in range(2, 9):
        F(ws, R_NT, c, '=' + sum_formula.replace(f'{CL(2)}', f'{CL(c)}'), P0)
    nrow += 1

    # ── Base Total Revenue ────────────────────────────────────────────────────
    R_BASE_REV = nrow + 1
    H(ws, R_BASE_REV, 1, lbl["base_rev"], ha='left', fill=DNAV)  # no mc
    for c in range(2, 9): F(ws, R_BASE_REV, c, f'={CL(c)}17+{CL(c)}{R_NT}', P0)
    nrow = R_BASE_REV + 1

    # ── Cost Structure ────────────────────────────────────────────────────────
    R_CS = nrow + 1
    sec(ws, R_CS, 'Cost Structure', mc=9, fill=DNAV)
    nrow = R_CS + 1

    R_VARPCT = nrow
    varpct = assume.get("variable_cost_pct", 0.15)
    L(ws, R_VARPCT, 1, lbl["var_cost_pct"])
    for c in range(2, 9): I(ws, R_VARPCT, c, varpct, PP)
    nrow += 1

    R_VARAMT = nrow
    L(ws, R_VARAMT, 1, lbl["var_cost"])
    for c in range(2, 9): F(ws, R_VARAMT, c, f'={CL(c)}{R_BASE_REV}*{CL(c)}{R_VARPCT}', P0)
    nrow += 1

    R_FIXED = nrow
    fixed_base = round(cfg["data"]["vol_2025a"] * bps / 10 * 0.25)  # ~25% of rev
    fixed_vals = [round(fixed_base * (0.85 ** (2 - i)), 0) if i < 2 else
                  round(fixed_base * (1 + assume.get("fixed_cost_growth_pct", 0.07)) ** (i - 1), 0)
                  for i in range(7)]
    L(ws, R_FIXED, 1, lbl["fixed_cost"])
    for i, v in enumerate(fixed_vals): I(ws, R_FIXED, 2 + i, v, P0)
    nrow += 1

    R_OPEX = nrow
    L(ws, R_OPEX, 1, lbl["total_opex"])
    for c in range(2, 9): F(ws, R_OPEX, c, f'={CL(c)}{R_VARAMT}+{CL(c)}{R_FIXED}', P0)
    nrow += 1

    R_EBIT = nrow
    L(ws, R_EBIT, 1, lbl["ebit"], True)
    for c in range(2, 9): F(ws, R_EBIT, c, f'={CL(c)}{R_BASE_REV}-{CL(c)}{R_OPEX}', P0)
    nrow += 1

    R_DA = nrow
    da_start = max(15, round(cfg["data"]["vol_2025a"] * 0.025))
    da_vals = [round(da_start * 0.75), da_start] + [round(da_start * (1.08 ** i)) for i in range(1, 6)]
    L(ws, R_DA, 1, lbl["da"])
    for i, v in enumerate(da_vals[:7]): I(ws, R_DA, 2 + i, v, P0)
    nrow += 1

    R_EBITDA = nrow
    L(ws, R_EBITDA, 1, lbl["ebitda"], True)
    for c in range(2, 9): F(ws, R_EBITDA, c, f'={CL(c)}{R_EBIT}+{CL(c)}{R_DA}', P0)
    nrow += 1

    R_EBITDA_MG = nrow
    L(ws, R_EBITDA_MG, 1, lbl["ebitda_mg"])
    for c in range(2, 9): F(ws, R_EBITDA_MG, c, f'={CL(c)}{R_EBITDA}/{CL(c)}{R_BASE_REV}', PP)
    nrow += 2  # blank row

    R_TAX = nrow
    L(ws, R_TAX, 1, lbl["tax_rate"])
    for c in range(2, 9): I(ws, R_TAX, c, assume.get("tax_rate", 0.21), PP)
    nrow += 1

    R_NOPAT = nrow
    L(ws, R_NOPAT, 1, lbl["nopat"])
    for c in range(2, 9): F(ws, R_NOPAT, c, f'={CL(c)}{R_EBIT}*(1-{CL(c)}{R_TAX})', P0)
    nrow += 1

    R_SBC = nrow
    sbc_start = max(10, round(cfg["data"]["vol_2025a"] * bps / 10 * 0.04))
    sbc_vals = [round(sbc_start * 0.7), sbc_start] + [round(sbc_start * 1.06 ** i) for i in range(1, 6)]
    L(ws, R_SBC, 1, lbl["sbc"])
    for i, v in enumerate(sbc_vals[:7]): I(ws, R_SBC, 2 + i, v, P0)
    nrow += 1

    R_CAPEX = nrow
    capex_vals = sbc_vals  # same order of magnitude
    L(ws, R_CAPEX, 1, lbl["capex"])
    for i, v in enumerate(capex_vals[:7]): I(ws, R_CAPEX, 2 + i, v, P0)
    nrow += 1

    R_DWC = nrow
    L(ws, R_DWC, 1, lbl["dwc"])
    for c in range(2, 9): I(ws, R_DWC, c, assume.get("dwc_m", 5), P0)
    nrow += 2  # blank

    R_BASE_UFCF = nrow
    H(ws, R_BASE_UFCF, 1, lbl["base_ufcf"], ha='left', fill=DNAV)  # no mc
    for c in range(2, 9):
        F(ws, R_BASE_UFCF, c,
          f'={CL(c)}{R_NOPAT}+{CL(c)}{R_DA}+{CL(c)}{R_SBC}-{CL(c)}{R_CAPEX}-{CL(c)}{R_DWC}', P0)
    ws.row_dimensions[R_BASE_UFCF + 1].height = 8
    nrow = R_BASE_UFCF + 2

    # ── BEAR CASE ─────────────────────────────────────────────────────────────
    R_BEAR = nrow
    H(ws, R_BEAR, 1, lbl["bear_case"] + '  (Base × Bear mult)', ha='left', fill=BEAR, font=RED, mc=9)
    for y, c in YR_COL.items(): H(ws, R_BEAR + 1, c, y, fill=BEAR, font=RED)
    ws.cell(R_BEAR + 1, 1).fill = BEAR; ws.cell(R_BEAR + 1, 1).font = RED
    nrow = R_BEAR + 2

    R_BEAR_VOL = nrow
    L(ws, R_BEAR_VOL, 1, f'  Bear Spot Vol ($B)')
    for c in range(2, 9):
        if c < 4: F(ws, R_BEAR_VOL, c, f'={CL(c)}14', P0)
        else:     F(ws, R_BEAR_VOL, c, f'={CL(c)}14*{CL(c)}$5', P0)
    nrow += 1

    R_BEAR_SREV = nrow
    L(ws, R_BEAR_SREV, 1, f'  Bear Spot Rev ($M)', True)
    for c in range(2, 9): F(ws, R_BEAR_SREV, c, f'={CL(c)}{R_BEAR_VOL}*{CL(c)}${R_BASE_REV+R_BEAR-R_BASE_REV}', P0)
    # Fix: use take rate row
    for c in range(2, 9): F(ws, R_BEAR_SREV, c, f'={CL(c)}{R_BEAR_VOL}*{CL(c)}$15/10', P0)
    nrow += 1

    R_BEAR_NT = nrow
    L(ws, R_BEAR_NT, 1, f'  Bear NonTrading ($M)')
    for c in range(2, 9):
        if c < 4: F(ws, R_BEAR_NT, c, f'={CL(c)}{R_NT}', P0)
        else:     F(ws, R_BEAR_NT, c, f'={CL(c)}{R_NT}*{CL(c)}$7', P0)
    nrow += 1

    R_BEAR_REV = nrow
    H(ws, R_BEAR_REV, 1, lbl["bear_rev"], ha='left', fill=BEAR, font=RED)  # no mc
    for c in range(2, 9):
        F(ws, R_BEAR_REV, c, f'={CL(c)}{R_BEAR_SREV}+{CL(c)}{R_BEAR_NT}', P0)
        ws.cell(R_BEAR_REV, c).fill = BEAR
    nrow += 1

    R_BEAR_VC = nrow
    L(ws, R_BEAR_VC, 1, f'  Bear VarCost ($M)')
    for c in range(2, 9): F(ws, R_BEAR_VC, c, f'={CL(c)}{R_BEAR_REV}*{CL(c)}${R_VARPCT}', P0)
    nrow += 1

    R_BEAR_FC = nrow
    L(ws, R_BEAR_FC, 1, f'  Bear Fixed Cost ($M)')
    for c in range(2, 9):
        if c < 4: F(ws, R_BEAR_FC, c, f'={CL(c)}{R_FIXED}', P0)
        else:     F(ws, R_BEAR_FC, c, f'={CL(c)}{R_FIXED}*{CL(c)}$9', P0)
    nrow += 1

    R_BEAR_EBIT = nrow
    L(ws, R_BEAR_EBIT, 1, f'  Bear EBIT ($M)', True)
    for c in range(2, 9): F(ws, R_BEAR_EBIT, c, f'={CL(c)}{R_BEAR_REV}-{CL(c)}{R_BEAR_VC}-{CL(c)}{R_BEAR_FC}', P0)
    nrow += 1

    R_BEAR_EBITDA = nrow
    L(ws, R_BEAR_EBITDA, 1, f'  Bear EBITDA ($M)', True)
    for c in range(2, 9): F(ws, R_BEAR_EBITDA, c, f'={CL(c)}{R_BEAR_EBIT}+{CL(c)}${R_DA}', P0)
    nrow += 1

    R_BEAR_NOPAT = nrow
    L(ws, R_BEAR_NOPAT, 1, f'  Bear NOPAT ($M)')
    for c in range(2, 9): F(ws, R_BEAR_NOPAT, c, f'={CL(c)}{R_BEAR_EBIT}*(1-{CL(c)}${R_TAX})', P0)
    nrow += 1

    R_BEAR_UFCF = nrow
    H(ws, R_BEAR_UFCF, 1, lbl["bear_ufcf"], ha='left', fill=BEAR, font=RED)  # no mc
    for c in range(2, 9):
        F(ws, R_BEAR_UFCF, c,
          f'={CL(c)}{R_BEAR_NOPAT}+{CL(c)}${R_DA}+{CL(c)}${R_SBC}-{CL(c)}${R_CAPEX}-{CL(c)}${R_DWC}', P0)
        ws.cell(R_BEAR_UFCF, c).fill = BEAR
    ws.row_dimensions[nrow + 1].height = 8
    nrow += 2

    # ── BULL CASE ─────────────────────────────────────────────────────────────
    R_BULL = nrow
    H(ws, R_BULL, 1, lbl["bull_case"] + '  (Base × Bull mult)', ha='left', fill=BULL, font=GRN, mc=9)
    for y, c in YR_COL.items(): H(ws, R_BULL + 1, c, y, fill=BULL, font=GRN)
    ws.cell(R_BULL + 1, 1).fill = BULL; ws.cell(R_BULL + 1, 1).font = GRN
    nrow = R_BULL + 2

    R_BULL_VOL = nrow
    L(ws, R_BULL_VOL, 1, f'  Bull Spot Vol ($B)')
    for c in range(2, 9):
        if c < 4: F(ws, R_BULL_VOL, c, f'={CL(c)}14', P0)
        else:     F(ws, R_BULL_VOL, c, f'={CL(c)}14*{CL(c)}$6', P0)
    nrow += 1

    R_BULL_SREV = nrow
    L(ws, R_BULL_SREV, 1, f'  Bull Spot Rev ($M)', True)
    for c in range(2, 9): F(ws, R_BULL_SREV, c, f'={CL(c)}{R_BULL_VOL}*{CL(c)}$15/10', P0)
    nrow += 1

    R_BULL_NT = nrow
    L(ws, R_BULL_NT, 1, f'  Bull NonTrading ($M)')
    for c in range(2, 9):
        if c < 4: F(ws, R_BULL_NT, c, f'={CL(c)}{R_NT}', P0)
        else:     F(ws, R_BULL_NT, c, f'={CL(c)}{R_NT}*{CL(c)}$8', P0)
    nrow += 1

    R_BULL_REV = nrow
    H(ws, R_BULL_REV, 1, lbl["bull_rev"], ha='left', fill=BULL, font=GRN)  # no mc
    for c in range(2, 9):
        F(ws, R_BULL_REV, c, f'={CL(c)}{R_BULL_SREV}+{CL(c)}{R_BULL_NT}', P0)
        ws.cell(R_BULL_REV, c).fill = BULL
    nrow += 1

    R_BULL_VC = nrow
    L(ws, R_BULL_VC, 1, f'  Bull VarCost ($M)')
    for c in range(2, 9): F(ws, R_BULL_VC, c, f'={CL(c)}{R_BULL_REV}*{CL(c)}${R_VARPCT}', P0)
    nrow += 1

    R_BULL_FC = nrow
    L(ws, R_BULL_FC, 1, f'  Bull Fixed Cost ($M)')
    for c in range(2, 9):
        if c < 4: F(ws, R_BULL_FC, c, f'={CL(c)}{R_FIXED}', P0)
        else:     F(ws, R_BULL_FC, c, f'={CL(c)}{R_FIXED}*{CL(c)}$10', P0)
    nrow += 1

    R_BULL_EBIT = nrow
    L(ws, R_BULL_EBIT, 1, f'  Bull EBIT ($M)', True)
    for c in range(2, 9): F(ws, R_BULL_EBIT, c, f'={CL(c)}{R_BULL_REV}-{CL(c)}{R_BULL_VC}-{CL(c)}{R_BULL_FC}', P0)
    nrow += 1

    R_BULL_EBITDA = nrow
    L(ws, R_BULL_EBITDA, 1, f'  Bull EBITDA ($M)', True)
    for c in range(2, 9): F(ws, R_BULL_EBITDA, c, f'={CL(c)}{R_BULL_EBIT}+{CL(c)}${R_DA}', P0)
    nrow += 1

    R_BULL_NOPAT = nrow
    L(ws, R_BULL_NOPAT, 1, f'  Bull NOPAT ($M)')
    for c in range(2, 9): F(ws, R_BULL_NOPAT, c, f'={CL(c)}{R_BULL_EBIT}*(1-{CL(c)}${R_TAX})', P0)
    nrow += 1

    R_BULL_UFCF = nrow
    H(ws, R_BULL_UFCF, 1, lbl["bull_ufcf"], ha='left', fill=BULL, font=GRN)  # no mc
    for c in range(2, 9):
        F(ws, R_BULL_UFCF, c,
          f'={CL(c)}{R_BULL_NOPAT}+{CL(c)}${R_DA}+{CL(c)}${R_SBC}-{CL(c)}${R_CAPEX}-{CL(c)}${R_DWC}', P0)
        ws.cell(R_BULL_UFCF, c).fill = BULL

    # Return row references needed by equity sheet
    return {
        "base_rev": R_BASE_REV, "base_ebitda": R_EBITDA, "base_ufcf": R_BASE_UFCF,
        "bear_ufcf": R_BEAR_UFCF, "bear_ebitda": R_BEAR_EBITDA,
        "bull_ufcf": R_BULL_UFCF, "bull_ebitda": R_BULL_EBITDA,
    }


def build_equity_valuation(ws, cfg, lbl, rev_rows: dict):
    """Sheet 3: 股权估值 — three-scenario DCF + sensitivity."""
    for c, w in enumerate([26, 12, 12, 12, 12, 12, 12, 12, 12], 1):
        ws.column_dimensions[CL(c)].width = w

    name = cfg["exchange"]["name"]
    assume = cfg["assumptions"]
    wacc = assume["wacc"]
    emult = assume["exit_mult"]
    rev_sheet = lbl["revenue"]  # localized sheet name for cross-sheet refs

    H(ws, 1, 1, f'{name} — {lbl["equity"]} (DCF)', ha='left', mc=9)
    ws.row_dimensions[1].height = 26

    EQ_YEARS = ['2025A', '2026E', '2027E', '2028E', '2029E', '2030E']
    REV_COLS   = {y: CL(2 + i) for i, y in enumerate(EQ_YEARS)}
    YEAR_REV   = {y: f'{CL(2+i)}{rev_rows["base_rev"]}' for i, y in enumerate(EQ_YEARS)}
    YEAR_EBITDA= {y: f'{CL(2+i)}{rev_rows["base_ebitda"]}' for i, y in enumerate(EQ_YEARS)}
    YEAR_UFCF  = {y: f'{CL(2+i)}{rev_rows["base_ufcf"]}' for i, y in enumerate(EQ_YEARS)}
    BEAR_UFCF  = {y: f'{CL(2+i)}{rev_rows["bear_ufcf"]}' for i, y in enumerate(EQ_YEARS)}
    BULL_UFCF  = {y: f'{CL(2+i)}{rev_rows["bull_ufcf"]}' for i, y in enumerate(EQ_YEARS)}

    def _dcf_block(start_row, scenario, w, m, ufcf_map, ebitda_2030_ref, fill, font, color):
        r = start_row
        sec(ws, r, f'{lbl[scenario+"_dcf"]}  (WACC {w:.0%}, Exit {m}x EBITDA)', mc=8, fill=fill)
        r += 1
        for i, y in enumerate(EQ_YEARS): H(ws, r, 2 + i, y, fill=fill)
        r += 1

        L(ws, r, 1, 'Rev ($M)')
        for i, y in enumerate(EQ_YEARS): F(ws, r, 2 + i, f"='{rev_sheet}'!{YEAR_REV[y]}", P0)
        r += 1

        L(ws, r, 1, 'EBITDA ($M)')
        for i, y in enumerate(EQ_YEARS): F(ws, r, 2 + i, f"='{rev_sheet}'!{YEAR_EBITDA[y]}", P0)
        R_EBITDA_ROW = r
        r += 1

        L(ws, r, 1, 'UFCF ($M)')
        for i, y in enumerate(EQ_YEARS): F(ws, r, 2 + i, f"='{rev_sheet}'!{ufcf_map[y]}", P0)
        R_UFCF_ROW = r
        r += 1

        L(ws, r, 1, lbl["wacc"]); I(ws, r, 2, w, PP)
        R_WACC = r; r += 1
        L(ws, r, 1, lbl["exit_mult"]); I(ws, r, 2, m, PX)
        R_EXIT = r; r += 1

        L(ws, r, 1, lbl["disc_factor"])
        for i in range(5): F(ws, r, 3 + i, f'=1/(1+$B${R_WACC})^{i+1}', '0.000')
        R_DF = r; r += 1

        L(ws, r, 1, lbl["pv_ufcf"])
        for i in range(5): F(ws, r, 3 + i, f'={CL(3+i)}{R_UFCF_ROW}*{CL(3+i)}{R_DF}', P0)
        R_PV_UFCF = r; r += 1

        ws.row_dimensions[r].height = 4; r += 1

        L(ws, r, 1, lbl["sum_pv"], True); F(ws, r, 2, f'=SUM(C{R_PV_UFCF}:G{R_PV_UFCF})', P0)
        R_SUM = r; r += 1
        L(ws, r, 1, lbl["term_val"]); F(ws, r, 2, f'=G{R_EBITDA_ROW}*B{R_EXIT}', P0)
        R_TV = r; r += 1
        L(ws, r, 1, lbl["pv_tv"]); F(ws, r, 2, f'=B{R_TV}*G{R_DF}', P0)
        R_PTV = r; r += 1

        ws.row_dimensions[r].height = 4; r += 1
        L(ws, r, 1, f'{scenario.title()} EV ($M)', True); F(ws, r, 2, f'=B{R_SUM}+B{R_PTV}', P0)
        R_EVM = r; r += 1

        ev_label = lbl[f"{scenario}_ev_b"]
        L(ws, r, 1, ev_label, True)
        F(ws, r, 2, f'=B{R_EVM}/1000', P1)
        if scenario == "base":
            ws.cell(r, 2).fill = HILIT
            ws.cell(r, 2).font = Font(bold=True, color='003366', size=12)
        elif scenario == "bear":
            ws.cell(r, 2).fill = PatternFill('solid', fgColor='FFE0E0')
            ws.cell(r, 2).font = Font(bold=True, color='8B0000', size=12)
        else:
            ws.cell(r, 2).fill = PatternFill('solid', fgColor='DCFCE7')
            ws.cell(r, 2).font = Font(bold=True, color='1B5E20', size=12)
        R_EVB = r; r += 2

        return r, R_EVB, R_EBITDA_ROW, R_UFCF_ROW, R_WACC

    from openpyxl.styles import PatternFill as PF2

    r = 3
    r, R_BASE_EVB, R_BASE_EBITDA, R_BASE_UFCF_WS, R_BASE_WACC = _dcf_block(
        r, "base", wacc["base"], emult["base"],
        YEAR_UFCF, f'H{rev_rows["base_ebitda"]}',
        DNAV, WHT, '003366')
    ws.row_dimensions[r - 1].height = 8

    r, R_BEAR_EVB, _, _, _ = _dcf_block(
        r, "bear", wacc["bear"], emult["bear"],
        BEAR_UFCF, f'H{rev_rows["bear_ebitda"]}',
        BEAR, RED, '8B0000')
    ws.row_dimensions[r - 1].height = 8

    r, R_BULL_EVB, _, _, _ = _dcf_block(
        r, "bull", wacc["bull"], emult["bull"],
        BULL_UFCF, f'H{rev_rows["bull_ebitda"]}',
        BULL, GRN, '1B5E20')
    ws.row_dimensions[r - 1].height = 8

    # ── Summary table ─────────────────────────────────────────────────────────
    sec(ws, r, lbl["summary"], mc=6)
    r += 1
    for c, v in enumerate([lbl["scenario"], lbl["ev_b"], lbl["scenario_mult"], lbl["wacc"],
                            'EV/2025A Rev', 'EV/2030E Rev'], 2):
        ws.cell(r, c).value = v; ws.cell(r, c).font = BLD
    r += 1

    base_rev_2025a = f"'{rev_sheet}'!C{rev_rows['base_rev']}"
    base_rev_2030e = f"'{rev_sheet}'!H{rev_rows['base_rev']}"

    for row, lbl_sc, ev_ref, mult_ref, wacc_ref in [
        (r,     'Bear', f'=B{R_BEAR_EVB}', f'=B{R_BEAR_EVB + R_BASE_EVB - R_BASE_EVB}', ''),
        (r + 1, 'Base', f'=B{R_BASE_EVB}', '', ''),
        (r + 2, 'Bull', f'=B{R_BULL_EVB}', '', ''),
    ]:
        L(ws, row, 1, lbl_sc)
        F(ws, row, 2, ev_ref if ev_ref else '0', P1)

    # Simplified: just put the EV references
    for i, (sc, evb) in enumerate([('Bear', R_BEAR_EVB), ('Base', R_BASE_EVB), ('Bull', R_BULL_EVB)]):
        row = r + i
        L(ws, row, 1, sc)
        F(ws, row, 2, f'=B{evb}', P1)
        F(ws, row, 5, f'=B{row}*1000/{base_rev_2025a}', PX)
        F(ws, row, 6, f'=B{row}*1000/{base_rev_2030e}', PX)
    r += 3

    # ── Sensitivity table ──────────────────────────────────────────────────────
    ws.row_dimensions[r].height = 8; r += 1
    sec(ws, r, lbl["sensitivity"], mc=8)
    r += 1
    mults_s = [8, 10, 12, 15, 18, 20, 25]
    waccs_s = [0.10, 0.11, 0.12, 0.13, 0.14, 0.16]
    ws.cell(r, 1).value = 'WACC↓  Mult→'; ws.cell(r, 1).font = BLD
    for j, m in enumerate(mults_s):
        ws.cell(r, 2 + j).value = f'{m}x'; ws.cell(r, 2 + j).font = BLD
    r += 1
    for w in waccs_s:
        ws.cell(r, 1).value = f'{w:.0%}'; ws.cell(r, 1).font = BLU
        for j, m in enumerate(mults_s):
            F(ws, r, 2 + j,
              f'=ROUND((C{R_BASE_UFCF_WS}/(1+{w})^1+D{R_BASE_UFCF_WS}/(1+{w})^2+'
              f'E{R_BASE_UFCF_WS}/(1+{w})^3+F{R_BASE_UFCF_WS}/(1+{w})^4+'
              f'G{R_BASE_UFCF_WS}/(1+{w})^5+G{R_BASE_EBITDA}*{m}/(1+{w})^5)/1000,1)', P1)
        r += 1

    return {"base_ev_row": R_BASE_EVB, "bear_ev_row": R_BEAR_EVB, "bull_ev_row": R_BULL_EVB}


def build_trading_data(ws, cfg, lbl):
    """Sheet: 交易数据 — monthly volume from CSV."""
    for c, w in enumerate([14, 16, 14, 40], 1):
        ws.column_dimensions[CL(c)].width = w

    name = cfg["exchange"]["name"]
    vol = cfg["data"]["vol_2025a"]
    monthly = cfg["data"].get("monthly_volumes", [])

    H(ws, 1, 1, f'{name} Spot Vol — Monthly (${vol}B/yr)', ha='left', mc=4)
    ws.row_dimensions[1].height = 24

    for c, v in enumerate(['Month', 'Volume ($B)', 'MoM %', 'Notes'], 1):
        H(ws, 3, c, v, fill=YHDR)

    for i, (ym, vol_b) in enumerate(monthly):
        r = 4 + i
        ws.cell(r, 1).value = str(ym)
        ws.cell(r, 2).value = vol_b; ws.cell(r, 2).number_format = P1
        if i > 0:
            prev = monthly[i - 1][1]
            if prev > 0:
                ws.cell(r, 3).value = (vol_b / prev - 1)
                ws.cell(r, 3).number_format = PP
        if i % 2 == 0:
            for c in range(1, 5): ws.cell(r, c).fill = ALT

    sr = 4 + len(monthly) + 1
    ws.cell(sr, 1).value = 'Total'; ws.cell(sr, 1).font = BLD
    ws.cell(sr, 2).value = vol; ws.cell(sr, 2).font = BLD
    ws.cell(sr, 2).number_format = P1
    ws.cell(sr, 4).value = f'Source: {cfg["data"]["vol_2025a_source"]}'
    ws.cell(sr, 4).font = Font(italic=True, color='888888', size=9)


def build_comps(ws, cfg, lbl, eq_rows: dict = None):
    """Sheet: 同类对比 — peer EV/Rev/Vol comparison."""
    for c, w in enumerate([22, 12, 12, 12, 12, 12], 1):
        ws.column_dimensions[CL(c)].width = w

    name = cfg["exchange"]["name"]
    eq_sheet = lbl["equity"]
    H(ws, 1, 1, f'{name} — {lbl["comps"]}', ha='left', mc=6)
    ws.row_dimensions[1].height = 26

    sec(ws, 3, 'Exchange EV / Revenue / Volume Comps', mc=6)
    for c, v in enumerate(['Exchange', 'Est. EV ($B)', 'Rev ($B)', 'Spot Vol ($T)',
                            'EV/Rev', 'EV/Vol'], 1):
        H(ws, 4, c, v, fill=YHDR)

    # Hardcoded reference comps (update blue cells with latest data)
    comps = [
        ('Coinbase (COIN)', 55.2, 7.3, 1.5),
        ('Upbit (est)',     10.7, 0.8, 0.83),
        ('Kraken (est)',    8.0,  0.7, 0.45),
        ('OKX (est)',       25.0, 3.5, 12.9),
        ('Binance (est)',   80.0, 12.0, 80.0),
    ]

    for i, (comp_name, ev, rev, vol) in enumerate(comps):
        r = 5 + i
        ws.cell(r, 1).value = comp_name; ws.cell(r, 1).font = BLD
        I(ws, r, 2, ev,  P1)
        I(ws, r, 3, rev, P1)
        I(ws, r, 4, vol, P1)
        F(ws, r, 5, f'=B{r}/C{r}', PX)
        F(ws, r, 6, f'=B{r}/(D{r}*1000)', PX)
        if i % 2 == 0:
            for c in range(1, 7): ws.cell(r, c).fill = ALT

    # Add current exchange base EV row if eq_rows provided
    if eq_rows:
        r = 5 + len(comps)
        ws.cell(r, 1).value = f'{name} (Base)'; ws.cell(r, 1).font = BLD
        F(ws, r, 2, f"='{eq_sheet}'!B{eq_rows['base_ev_row']}", P1)
        ws.cell(r, 2).fill = HILIT
        ws.cell(r, 2).font = Font(bold=True, color='003366')
        # EV/Rev and EV/Vol from model
        rev_sheet = lbl["revenue"]
        from openpyxl.styles import PatternFill as PF2
        F(ws, r, 5, f"=B{r}/'{rev_sheet}'!C{cfg.get('_rev_row_base_rev', 0)}", PX) if cfg.get('_rev_row_base_rev') else None

    note_r = 5 + len(comps) + (2 if eq_rows else 1)
    ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=6)
    ws.cell(note_r, 1).value = 'Note: EV estimates from public sources / model outputs. Update blue cells with latest data.'
    ws.cell(note_r, 1).font = Font(italic=True, color='888888', size=9)


# ── Main builder ──────────────────────────────────────────────────────────────
def build_workbook(cfg: dict, output_path: str):
    lang = cfg["exchange"].get("language", "mixed")
    lbl = LABELS.get(lang, LABELS["mixed"])

    wb = Workbook()
    ws1 = wb.active; ws1.title = lbl["industry"]
    ws2 = wb.create_sheet(lbl["revenue"])
    ws3 = wb.create_sheet(lbl["equity"])

    has_token = cfg["exchange"]["type"] == "B" and cfg.get("token")
    if has_token:
        ws_tok = wb.create_sheet(lbl["token"])

    ws_comps = wb.create_sheet(lbl["comps"])
    ws_data  = wb.create_sheet(lbl["trading"])

    build_industry_view(ws1, cfg, lbl)
    rev_rows = build_revenue_model(ws2, cfg, lbl)
    eq_rows  = build_equity_valuation(ws3, cfg, lbl, rev_rows)
    build_comps(ws_comps, cfg, lbl, eq_rows)
    build_trading_data(ws_data, cfg, lbl)

    wb.save(output_path)
    print(f"Saved: {output_path}")
    return eq_rows


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", required=True)
    parser.add_argument("--output", default=None)
    args = parser.parse_args()

    with open(args.config, encoding="utf-8") as f:
        cfg = json.load(f)

    name = cfg["exchange"]["name"].lower().replace(" ", "_")
    output = args.output or os.path.expanduser(f"~/Desktop/{name}_valuation_v1.xlsx")

    eq_rows = build_workbook(cfg, output)
    print(f"\nBase EV row: {eq_rows['base_ev_row']}")
    print(f"Bear EV row: {eq_rows['bear_ev_row']}")
    print(f"Bull EV row: {eq_rows['bull_ev_row']}")


if __name__ == "__main__":
    main()
