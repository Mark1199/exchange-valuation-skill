# exchange-valuation — Claude Code Skill

> **A reusable Claude Code skill for building professional crypto & TradFi exchange valuation models.**
> Supports Coinbase, OKX, Kraken, Upbit, Binance, Gemini, Bullish — or any new exchange you point it at.

[中文说明](#中文说明) | [English](#english)

---

## English

### What It Does

Given an exchange name and (optionally) a folder of research files, this skill:

1. **Scans** your folder — finds CSVs, Excel models, PDF shareholder letters, DOCX notes
2. **Classifies** the exchange into one of four archetypes (see below)
3. **Asks 4 confirmation questions** — take rate, token, language, peer comps
4. **Extracts data** from local files AND searches the web for supplementary financials
5. **Generates a valuation Excel workbook** on your Desktop with Bear / Base / Bull scenarios

### Install

```bash
claude skill install https://github.com/Mark1199/exchange-valuation-skill/releases/latest/download/exchange-valuation.skill
```

Or clone and install locally:
```bash
git clone https://github.com/Mark1199/exchange-valuation-skill
claude skill install exchange-valuation-skill/exchange-valuation.skill
```

**Requirements:** Python 3.10+, `openpyxl`, `pandas`, `pdfplumber`
```bash
pip install openpyxl pandas pdfplumber
```

### Usage

```
/exchange-valuation [ExchangeName] [FolderPath]? [--lang mixed|zh|en]? [--token]?
```

#### Examples

```bash
# Build a Kraken model from a local research folder
/exchange-valuation kraken /Users/you/research/kraken/

# Build Binance model with token valuation sheet, English output
/exchange-valuation binance /Users/you/research/binance/ --token --lang en

# Auto-detect exchange from folder contents
/exchange-valuation /Users/you/Documents/exchange-research/

# Name only — uses type defaults + web search
/exchange-valuation gemini

# OKX with Chinese output (default)
/exchange-valuation okx /Users/you/okx-data/
```

### Output: Excel Workbook

`~/Desktop/[exchange]_valuation_v1.xlsx`

| Sheet | All Types | Type B only |
|-------|:---------:|:-----------:|
| 行业观点 / Industry View | ✓ | ✓ |
| 收入预测 / Revenue Model | ✓ | ✓ |
| 股权估值 / Equity DCF | ✓ | ✓ |
| 代币估值 / Token Valuation | — | ✓ |
| 同类对比 / Comps | ✓ | ✓ |
| 交易数据 / Trading Data | ✓ | ✓ |

**Blue cells** = editable inputs. All formulas auto-recalculate.
Bear scenario = red tint · Bull scenario = green tint

### Exchange Archetypes

| Type | Examples | WACC (Bear/Base/Bull) | Exit Mult | Key Feature |
|------|----------|----------------------|-----------|-------------|
| **A** US Regulated | Coinbase, Gemini, Bullish | 15/13/12% | 10/15/20x | Staking + Subscriptions |
| **B** Global + Token | OKX, Binance, Bybit | 18/15/13% | 8/12/18x | Token valuation (3 methods) |
| **C** TradFi Hybrid | Kraken+NinjaTrader | 15/13/12% | 10/15/20x | TradFi revenue line |
| **D** Regional Monopoly | Upbit, Bithumb | 14/12/11% | 12/18/25x | Monopoly premium, high take rate |

### What Files It Can Read

| File Type | How Used |
|-----------|---------|
| `*spot-volume*.csv` (CoinGecko format) | Monthly volume aggregation → 2025A anchor |
| `*valuation*.xlsx` | Inherits existing blue-cell assumptions |
| `*shareholder-letter*.pdf` | pdfplumber extracts Revenue, EBITDA, Volume |
| `*.docx` analysis notes | Background context for 行业观点 sheet |

If no files are found, the skill falls back to web search + type defaults.

### Valuation Methodology

**Equity DCF (all types)**
```
EV = Σ PV(UFCF_t) for t=1..5  +  PV(Terminal Value)
Terminal Value = EBITDA_2030E × Exit Multiple
UFCF = NOPAT + D&A + SBC − CapEx − ΔWC
```

**Token Valuation (Type B only) — average of 3 methods**
1. **BNB Comparison**: Token Value = BNB_MCap × (Token_Rev / BNB_Rev) × Discount
2. **MCap / TVL**: Token Value = Platform_TVL × Multiple (12/15/18x)
3. **Revenue DCF**: PV of token revenue share (2026–2030E) + terminal value

---

## 中文说明

### 功能介绍

这是一个专为加密货币 & 传统金融交易所估值设计的 Claude Code Skill。

给定交易所名称（可选：本地研究文件夹），自动：

1. **扫描文件夹** — 识别 CSV 成交量数据、Excel 模型、PDF 季报、DOCX 分析笔记
2. **分类交易所** — 自动判断 Type A/B/C/D（详见下表）
3. **确认关键假设** — 最多 4 个问题：取手续费率、是否有代币、语言、对比标的
4. **提取数据** — 读取本地文件 + 联网搜索补充财务数据
5. **生成估值 Excel** — 自动保存到桌面，含 Bear / Base / Bull 三情景

### 安装

```bash
claude skill install https://github.com/Mark1199/exchange-valuation-skill/releases/latest/download/exchange-valuation.skill
```

**依赖：** Python 3.10+
```bash
pip install openpyxl pandas pdfplumber
```

### 使用方法

```
/exchange-valuation [交易所名称] [文件夹路径]? [--lang mixed|zh|en]? [--token]?
```

#### 使用示例

```bash
# 基于本地文件夹构建 Upbit 估值模型
/exchange-valuation upbit /Users/你的名字/研究/upbit/

# OKX + 代币估值 + 中英文混排（默认）
/exchange-valuation okx /Users/你的名字/Documents/okx-data/ --token

# 只给名字，自动网络搜索 + 行业默认值
/exchange-valuation gemini

# 自动识别文件夹内的交易所
/exchange-valuation /Users/你的名字/Documents/工作记录/美股交易所分析/

# 英文输出
/exchange-valuation coinbase --lang en
```

### 输出 Excel 工作簿

`~/Desktop/[交易所名]_valuation_v1.xlsx`

| 工作表 | 所有类型 | 仅 Type B |
|--------|:-------:|:--------:|
| 行业观点 | ✓ | ✓ |
| 收入预测 | ✓ | ✓ |
| 股权估值（DCF） | ✓ | ✓ |
| 代币估值 | — | ✓ |
| 同类对比 | ✓ | ✓ |
| 交易数据 | ✓ | ✓ |

蓝色单元格 = 可修改输入，公式自动重算。

### 四类交易所分类

| 类型 | 典型案例 | WACC (悲/中/乐) | 退出倍数 | 特点 |
|------|---------|----------------|---------|------|
| **A** 美国合规型 | Coinbase, Gemini, Bullish | 15/13/12% | 10/15/20x | Staking + 订阅收入 |
| **B** 全球离岸 + 代币 | OKX, Binance, Bybit | 18/15/13% | 8/12/18x | 三方法代币估值 |
| **C** TradFi 混合型 | Kraken+NinjaTrader | 15/13/12% | 10/15/20x | 传统金融收入线 |
| **D** 区域垄断型 | Upbit, Bithumb | 14/12/11% | 12/18/25x | 垄断溢价，高手续费率 |

### 估值方法论

**股权 DCF（所有类型）**
```
EV = Σ PV(UFCF_t) for t=1..5  +  PV(终值)
终值 = 2030E EBITDA × 退出倍数
UFCF = NOPAT + D&A + SBC − CapEx − ΔWC
```

**代币估值（Type B 专用，三法均值）**
1. **BNB 类比法**：代币价值 = BNB市值 × (本币收入 / BNB收入) × 折扣
2. **MCap/TVL 法**：代币价值 = 平台 TVL × 倍数（12/15/18x）
3. **收入 DCF 法**：代币收入份额的现值（2026–2030E）+ 终值现值

---

## Contributing

Issues and PRs welcome. To add a new exchange type or update default assumptions, edit the reference files in `exchange-valuation/references/`.

## License

MIT
