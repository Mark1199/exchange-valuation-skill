# Type C — TradFi Hybrid Exchange

**Examples**: Kraken (+ NinjaTrader), EDX Markets, Bitstamp (SBI acquired)

## Classification Signals
- Crypto exchange with an acquired or integrated TradFi broker/venue
- Multi-jurisdictional regulated (FCA, BaFin, MAS, FINRA)
- Retail + Institutional + TradFi customer base
- No native token

## Revenue Lines

| Line | 2024A est | 2030E Base | Notes |
|------|-----------|------------|-------|
| Spot Crypto | primary | primary | Vol × 6bps (mid retail/institutional) |
| Staking / Earn | 15% of rev | 15% | Significant for Kraken (ETH, DOT) |
| TradFi Derivatives | 0-5% | 15-25% | NinjaTrader futures; growing fast |
| Equities / Options | 0% | 5-10% | Kraken equities planned |
| Other (API, custody) | 3% | 5% | |

**Take Rate default: 6 bps spot** (higher than offshore, lower than pure retail US)

## Default Assumptions

```json
{
  "spot_take_rate_bps": 6,
  "variable_cost_pct": 0.20,
  "fixed_cost_growth_pct": 0.07,
  "da_pct_of_rev": 0.03,
  "sbc_pct_of_rev": 0.07,
  "capex_pct_of_rev": 0.03,
  "dwc_m": 5,
  "tax_rate": 0.21,
  "wacc": {"bear": 0.15, "base": 0.13, "bull": 0.12},
  "exit_mult": {"bear": 10, "base": 15, "bull": 20},
  "bear_vol_mult": [0.60, 0.65, 0.70, 0.78, 0.85],
  "bull_vol_mult": [1.20, 1.30, 1.42, 1.52, 1.62]
}
```

## Revenue Model Notes
- **NinjaTrader**: $0 in 2024A (acquired March 2025), ramp 2025A→2030E
  - 2025A: $60M, 2026E: $120M, 2027E: $170M, 2028E: $230M, 2029E: $300M, 2030E: $400M
- **Staking** anchored to ETH/SOL AUM × yield; model as fixed growth, not vol-linked

## Web Search Queries
```
"Kraken annual revenue 2024 2025"
"NinjaTrader revenue 2025 annual"
"[Exchange] shareholder letter 2025"
"Kraken IPO valuation 2025 2026"
"[Exchange] staking revenue breakdown"
```

## Comparable Companies (for 同类对比)
Kraken · Coinbase (COIN) · Interactive Brokers (IBKR) · Tastytrade · Bitstamp
Interactive Brokers: useful TradFi benchmark (EV/Rev ~4-6x, lower growth premium)

## Key Valuation Rationale
- **TradFi optionality**: NinjaTrader-type acquisitions can 2-3x revenue potential vs pure crypto
- **Multi-jurisdictional moat**: harder to replicate than single-license exchanges
- **WACC similar to Type A**: comparable regulatory standing in key markets
- **IPO premium**: if pre-IPO, add 10-15% liquidity discount to Base EV
- **Sensitivity**: TradFi revenue ramp is binary (success/fail of cross-sell)

## Sheet-Specific Notes
- Add NinjaTrader as a separate row in 收入预测 with independent Bear/Bull multipliers
- In 行业观点, highlight TradFi → Crypto convergence thesis (regulatory tailwind)
