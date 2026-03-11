# Type A — US Regulated Exchange

**Examples**: Coinbase (COIN), Gemini, Bullish

## Classification Signals
- SEC / FINRA / state BitLicense regulated
- Public listing or IPO-stage (S-1 available)
- Staking and/or institutional custody as meaningful revenue lines
- Retail + Institutional customer segmentation

## Revenue Lines

| Line | 2024A est | 2030E Base | Notes |
|------|-----------|------------|-------|
| Spot Trading | primary | primary | Vol × 5bps (mixed retail/institutional) |
| Staking / Earn | 10-15% of rev | 12-18% | ETH, SOL, etc. |
| Subscriptions / Prime | 5% | 8% | Coinbase One, custody fees |
| Derivatives (Futures) | 5% | 8% | US-regulated perp/futures |
| Other (Base L2, API) | 3% | 5% | Coinbase-specific; omit for Gemini/Bullish |

**Take Rate default: 5 bps** (blended retail ~12bps + institutional ~1-2bps)

## Default Assumptions

```json
{
  "take_rate_bps": 5,
  "spot_vol_growth": [0.15, 0.18, 0.15, 0.12, 0.10],
  "variable_cost_pct": 0.20,
  "fixed_cost_growth_pct": 0.08,
  "da_pct_of_rev": 0.03,
  "sbc_pct_of_rev": 0.06,
  "capex_pct_of_rev": 0.03,
  "dwc_m": 10,
  "tax_rate": 0.21,
  "wacc": {"bear": 0.15, "base": 0.13, "bull": 0.12},
  "exit_mult": {"bear": 10, "base": 15, "bull": 20},
  "bear_vol_mult": [0.60, 0.65, 0.70, 0.78, 0.85],
  "bull_vol_mult": [1.20, 1.30, 1.42, 1.52, 1.62]
}
```

## Web Search Queries
```
"[Exchange] annual transaction revenue 2024 2025"
"[Exchange] shareholder letter Q4 2025"
"[Exchange] staking revenue breakdown 2025"
"Coinbase COIN EV revenue multiple 2026"   # always pull Coinbase as comp
```

## Comparable Companies (for 同类对比)
Coinbase (COIN) · Gemini · Bullish · Kraken · Interactive Brokers (for EV/Rev cross-check)

## Key Valuation Rationale
- Premium vs global peers: regulatory moat in largest crypto market
- Discount vs pure TradFi (Nasdaq, ICE): crypto vol cyclicality
- Coinbase reference: EV ~$55B / Rev ~$7.3B = ~7.6x (2025E); use as ceiling for comps
- Sensitivity: revenue leverage to crypto bull/bear cycle is primary risk driver

## Sheet-Specific Notes
- **分部估值** sheet: add if Staking > 15% of total revenue (apply 12-15x EV/rev to staking, 6-8x to trading)
- **行业观点**: include US regulatory timeline (SAB 121 reversal, FIT21, stablecoin bill)
