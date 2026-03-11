# Type B — Global Offshore Exchange + Native Token

**Examples**: OKX (OKB), Binance (BNB), Bybit (no token), KuCoin (KCS)

## Classification Signals
- Offshore domicile (Seychelles, BVI, Cayman, Malta)
- Native platform token with burn/buyback mechanism
- Perpetual futures volume typically 3-5x spot volume
- No single dominant home market (global retail + institutional)

## Revenue Lines

| Line | 2024A est | 2030E Base | Notes |
|------|-----------|------------|-------|
| Spot Trading | 20% of rev | 15% | Vol × 3-4bps |
| Perpetual Futures | 55% of rev | 55% | Perp Vol × 2-3bps |
| Margin / Lending | 8% | 8% | Interest spread |
| Token Economics (launchpad, burn) | 7% | 10% | Token buyback = EPS accretion analog |
| Staking / Earn | 5% | 7% | OKX Earn, etc. |
| Other (cloud, API, NFT) | 5% | 5% | |

**Take Rate default: 3 bps spot / 2 bps perp** (highly competitive institutional market)

## Default Assumptions (Equity model)

```json
{
  "spot_take_rate_bps": 3,
  "perp_to_spot_ratio": 4.0,
  "perp_take_rate_bps": 2,
  "variable_cost_pct": 0.15,
  "fixed_cost_growth_pct": 0.08,
  "da_pct_of_rev": 0.02,
  "sbc_pct_of_rev": 0.04,
  "capex_pct_of_rev": 0.02,
  "dwc_m": 5,
  "tax_rate": 0.10,
  "wacc": {"bear": 0.18, "base": 0.15, "bull": 0.13},
  "exit_mult": {"bear": 8, "base": 12, "bull": 18},
  "bear_vol_mult": [0.55, 0.60, 0.65, 0.72, 0.80],
  "bull_vol_mult": [1.30, 1.48, 1.68, 1.88, 2.10]
}
```

## Token Valuation — 3 Methods (代币估值 sheet)

Always compute all 3 methods and take an average.

### Method 1: BNB Comparison (BNB类比)
```
Token Value = BNB_MCap × (Token_Revenue / BNB_Revenue) × Discount_Factor
Discount: Bear 1/50, Base 1/30, Bull 1/15
```
Reference: BNB MCap ~$85B (2026 est)

### Method 2: MCap / Platform TVL
```
Token Value = Platform_TVL × Multiple
Bear: TVL × 12  |  Base: TVL × 15  |  Bull: TVL × 18
```
Collect TVL from DeFiLlama web search.

### Method 3: Revenue DCF (折现法)
```
PV = Σ(token_rev_t × factor / (1+WACC)^t) for t=1..5
   + (token_rev_2030E × factor × exit_mult) / (1+WACC)^5
factor: token revenue share of total (e.g. 0.12)
```

### Web Search Queries for Token Data
```
"[Token] circulating supply market cap 2026 CoinGecko"
"[Exchange] token buyback burn 2025 annual"
"[Platform chain] TVL DeFiLlama [Exchange]"
"BNB market cap current"
```

## Web Search Queries (Equity)
```
"[Exchange] annual revenue 2024 2025 estimate"
"[Exchange] trading volume market share 2025"
"OKX revenue estimate 2025"   # as comp
```

## Comparable Companies (for 同类对比)
OKX · Binance · Bybit · KuCoin · Upbit · Coinbase (for premium benchmark)

## Key Valuation Rationale
- **Higher WACC** vs Type A: regulatory/enforcement risk (CFTC, DOJ precedent)
- **Lower exit mult** vs Type A/D: competition risk from other offshore exchanges
- **Token adds meaningful value**: separate DCF + avg of 3 methods; typically 20-40% of total EV
- **Perp leverage**: in bull markets, perp revenue can 3x while spot doubles → convex upside
