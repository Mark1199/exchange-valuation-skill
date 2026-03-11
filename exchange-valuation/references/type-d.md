# Type D — Regional Monopoly Exchange

**Examples**: Upbit (Korea), Bithumb (Korea #2), Bitflyer (Japan), Bitkub (Thailand)

## Classification Signals
- Dominant share (>50%) in a single national market
- Local currency (KRW, JPY, THB) as primary trading pair
- Highly restrictive national licensing (FSC/FSS, FSA, SEC-TH)
- Captive fiat deposit base → meaningful interest income
- No native token (typically)

## Revenue Lines

| Line | 2024A est | 2030E Base | Notes |
|------|-----------|------------|-------|
| Spot Trading | 85-90% | 80-85% | Vol × 8bps (retail monopoly, price inelastic) |
| Interest / KRW Deposits | 8% | 10% | Captive fiat × local interest rate |
| Other (Listing, NFT, API) | 3% | 5% | |

**Take Rate default: 8 bps** (official rate often 10bps; model conservatively at 8bps)
- Japan (Bitflyer): 10-15bps (even higher retail captive)
- Thailand (Bitkub): 12-15bps

## Default Assumptions

```json
{
  "spot_take_rate_bps": 8,
  "variable_cost_pct": 0.08,
  "fixed_cost_growth_pct": 0.05,
  "da_pct_of_rev": 0.02,
  "sbc_pct_of_rev": 0.02,
  "capex_pct_of_rev": 0.02,
  "dwc_m": 5,
  "tax_rate": 0.242,
  "wacc": {"bear": 0.14, "base": 0.12, "bull": 0.11},
  "exit_mult": {"bear": 12, "base": 18, "bull": 25},
  "bear_vol_mult": [0.55, 0.62, 0.68, 0.75, 0.82],
  "bull_vol_mult": [1.25, 1.40, 1.58, 1.75, 1.92]
}
```

**Note**: Korean bear vol multipliers are wider (0.55) because Korean retail vol is highly
cyclical — bear market can drop 40-50% vs global avg 25-30%.

## Monopoly Premium Logic

The premium (lower WACC + higher exit mult vs Type A/C) is justified by:
1. FSC VASP licensing: new entrants effectively blocked
2. K-bank / real-name verification: single bottleneck only Upbit controls
3. Price inelastic retail: 0.05% fee unchanged for 7 years
4. Zero competitive threat from offshore: Korean law requires KRW-only via licensed bank

Discount factors vs Coinbase:
- Single-market concentration: -20-30% vs US/global peers
- KRW/USD currency risk: -5-8%
- No public market liquidity: -10-15% (if pre-IPO)

## Coinbase Comparison (required in 同类对比)
| Metric | Coinbase | Upbit (est) |
|--------|----------|-------------|
| EV | ~$55B | ~$7-12B |
| Revenue | ~$7.3B | ~$0.8B |
| EV/Rev | ~7.6x | ~8-15x |
| EV/Spot Vol | ~36.7x | ~8-15x |
| Moat type | US regulatory | Korean regulatory |

Upbit commands higher EV/Rev than Coinbase on a per-$ basis due to higher EBITDA margins.

## Tax Rates by Country
- Korea: 24.2% (법인세 + 지방세)
- Japan: 23.2% (実効税率)
- Thailand: 20%
- Singapore: 17%

## Web Search Queries
```
"[Exchange] annual revenue 2024 2025 [country]"
"[Company] 법인세 실적 [year]"  (Korea)
"[Exchange] trading volume [country] market share 2025"
"Upbit Dunamu valuation 2025 2026"  # as comp if building non-Upbit D
"[Exchange] parent company financial results"
```

## Sheet-Specific Notes
- Add a **Coinbase对比** sheet (or name it 同类对比 with Coinbase as anchor row)
- In 行业观点: explain 전자금융거래법 / local VASP regime → moat narrative
- Interest income row: model as `deposit_est_usd × local_rate` not as % of spot rev
