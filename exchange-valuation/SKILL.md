---
name: exchange-valuation
description: >
  Build professional crypto/TradFi exchange valuation models (DCF + EV multiples + optional
  token valuation). Use when the user wants to: value a crypto exchange (Coinbase, OKX,
  Kraken, Upbit, Binance, Gemini, Bullish, or any new exchange); analyze a folder of
  exchange research files (CSV volumes, Excel models, PDF shareholder letters, DOCX notes);
  or generate a valuation Excel workbook with Bear/Base/Bull scenarios. Triggers:
  "/exchange-valuation", "build a valuation for [exchange]", "帮我做[exchange]的估值",
  "分析这个交易所文件夹", "做一个交易所估值模型", "value this exchange".
  Supports four archetypes: Type A US Regulated, Type B Global Offshore + Token,
  Type C TradFi Hybrid, Type D Regional Monopoly.
---

# Exchange Valuation Skill

## Command Syntax

```
/exchange-valuation [ExchangeName] [FolderPath]? [--lang mixed|zh|en]? [--token]?
```

Examples:
```
/exchange-valuation kraken /Users/.../kraken_data/
/exchange-valuation binance                           # name only → type defaults
/exchange-valuation okx /path/ --token                # force token valuation sheet
/exchange-valuation /Users/mark/Documents/工作记录/美股交易所分析   # folder scan
```

**Default language: mixed** (Chinese section labels + English formulas/numbers).

---

## Step 1 — File Discovery

```bash
python3 scripts/discover.py --folder [FolderPath] --exchange [Name]
```

Returns JSON: `{name, suggested_type, vol_csvs, model_excels, report_pdfs, docs}`

If no folder provided, skip to Step 2 and use type defaults only.

---

## Step 2 — Classify Exchange Type

| Type | Examples | Key Signals |
|------|----------|------------|
| **A** US Regulated | Coinbase, Gemini, Bullish | SEC/FINRA, public listing, multi-product |
| **B** Global Offshore + Token | OKX, Binance, Bybit | Native token, perp vol >50% |
| **C** TradFi Hybrid | Kraken+NinjaTrader, EDX | Equities / TradFi futures integration |
| **D** Regional Monopoly | Upbit, Bithumb | >50% share in single country |

Load the matching reference for type-specific defaults and sheet recipes:
- Type A → `references/type-a.md`
- Type B → `references/type-b.md`
- Type C → `references/type-c.md`
- Type D → `references/type-d.md`

---

## Step 3 — Interactive Confirmation (max 4 questions)

Use `AskUserQuestion`. Skip questions answerable from discovered files.

1. **Take Rate** — show type default bps, ask to confirm or override
2. **Token** — does this exchange have a native token? (Type B only)
3. **Language** — mixed / zh / en
4. **Comps** — suggest 5 peer exchanges for 同类对比 sheet, ask user to confirm/edit

---

## Step 4 — Extract Data

```bash
python3 scripts/extract.py --files '[json_list]' --exchange [Name] --type [A|B|C|D]
```

**Priority**: local CSV > local Excel > local PDF/DOCX > WebSearch > type defaults

- **CSV** → monthly volume aggregation → `vol_2025a` anchor
- **Excel** → inherit existing blue-cell assumptions via openpyxl
- **PDF** → pdfplumber: Revenue, EBITDA, Net Income, Transaction Volume, Guidance (see script)
- **Web** → `WebSearch` (see script for query templates per type)

Outputs `config.json` consumed by Step 5.

---

## Step 5 — Build Excel

```bash
python3 scripts/build_model.py --config config.json --output ~/Desktop/[name]_valuation_v1.xlsx
```

### Sheet structure

| Sheet | A | B | C | D |
|-------|:-:|:-:|:-:|:-:|
| 行业观点 / Industry View | ✓ | ✓ | ✓ | ✓ |
| 收入预测 / Revenue Model | ✓ | ✓ | ✓ | ✓ |
| 股权估值 / Equity DCF | ✓ | ✓ | ✓ | ✓ |
| 代币估值 / Token Valuation | — | ✓ | — | — |
| 同类对比 / Comps | ✓ | ✓ | ✓ | ✓ |
| 交易数据 / Trading Data | ✓ | ✓ | ✓ | ✓ |

### Excel conventions (enforced always)
- **Blue** `Font(color='0000FF')` = user-editable inputs
- **Black** `Font(color='000000')` = computed formulas
- **Section headers**: `PatternFill fgColor='2D4263'`, white bold font, height=18
- Bear tint: `FEF2F2` / Bull tint: `F0FDF4`
- **Never use `mc=N` merge on a row where data is also written to the merged columns** (causes MergedCell AttributeError). Use `H(..., mc=None)` for data rows.

---

## Step 6 — Present Summary

```
═══════════════════════════════════════════════════
Exchange: [Name]  |  Type: [A/B/C/D]  |  Lang: [mixed/zh/en]
Output: ~/Desktop/[name]_valuation_v1.xlsx
═══════════════════════════════════════════════════
               EV ($B)   WACC    Exit
  Bear          X.X       Y%      Zx
  Base          X.X       Y%      Zx   ← primary
  Bull          X.X       Y%      Zx
═══════════════════════════════════════════════════
  2025A Spot Vol : $XXXB  [source: csv/web/default]
  Take Rate      : X bps
  2030E EBITDA % : XX%
  Token          : included ($X.XB avg) / excluded
═══════════════════════════════════════════════════
Adjust blue cells in Excel to change any assumption.
```
