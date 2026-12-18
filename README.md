# Crypto Trend-Following Strategy Engine (Excel)

A macro-free, formula-driven quantitative backtesting and live execution workbook built in Microsoft Excel. The model evaluates a **3-Pair Moving Average (MA) Ensemble** with volatility-adjusted position sizing, a **10% rebalance buffer**, and a **25% hard drawdown circuit breaker** across a 5-year rolling window of daily crypto data (`BTC-USD` and `SHIB-USD`).

[Explore live workbook here.](https://1drv.ms/x/c/0af3c8225952b7ae/IQBdL9Dt8l_kS5tEb9U9xlimAU-nfBW1mcH1fhE9p1hhwdI?e=bgQCFP)

## Key Features & Architecture

**Zero VBA / Macro-Free Design:** Built entirely with dynamic Excel formulas and structured tabs (`Dashboard`, `Backtest_Engine`, `Raw_BTC`, `Raw_SHIB`) for portability, auditability, and security.
**3-Pair MA Ensemble (`10/300`, `20/300`, `10/350`):** Blends three trend-following pairs selected from stable positive-Sharpe zones on the parameter heatmap (`38 / 45` positive Sharpe pairs on `BTC-USD`) to reduce single-parameter curve-fitting.
**Volatility-Adjusted Sizing (`40%` Target Volatility):** Scales exposure dynamically based on realized volatility, capped at `100%` for spot-only trading.
**25% Hard Drawdown Circuit Breaker:** Forces target exposure to `0%` if ensemble equity falls 25% below its all-time peak, overriding active trend signals to protect capital.
**10% Rebalance Buffer & Fee Modeling (`0.90%` One-Way):** Filters out minor daily weight drift to prevent overtrading and realistic fee drag.
**Live Execution Calculator:** Converts current crypto holdings, available cash, and new deposits into exact `BUY` / `SELL` / `HOLD` dollar instructions with post-trade allocation checks.

## Backtest Performance (`BTC-USD` | 5-Year Rolling Window)

*Assumptions: `$1,000` Initial Capital | `0.90%` One-Way Fee | `4.0%` Annual Risk-Free Rate | `40%` Target Volatility | `25%` Circuit Breaker*

| Performance Metric | 3-Pair Ensemble | Single-Pair (`10/300`) | Buy & Hold |
| :--- | :---: | :---: | :---: |
| **Final Equity** | $2,746.86 | $3,275.64 | $959.66 |
| **Total Return** | +174.7% | +227.6% | -4.0% |
| **Annualized Volatility** | 29.1% | 36.0% | 51.3% |
| **Sharpe Ratio** | 0.70 | 0.73 | 0.16 |
| **Max Drawdown** | -26.0% | -34.7% | -69.0% |
| **Calmar Ratio** | 0.86 | 0.77 | -0.01 |
| **Total Trades / Rebalances** | 74 | 6 | 1 |

**Key Takeaway:** The 3-Pair Ensemble outperformed Buy & Hold by **+0.54 Sharpe** while cutting maximum drawdown by **43.0 percentage points** (`-26.0%` vs. `-69.0%`) and delivering the highest Calmar Ratio (`0.86`) of all three approaches.

## Workbook Structure

1. **`Dashboard`** — Asset selector (`BTC-USD` / `SHIB-USD`), global strategy parameters, KPI comparison table, parameter sensitivity heatmap, and the Live Execution Calculator.
2. **`Backtest_Engine`** — 1,826 rows of daily calculations covering rolling MAs, ensemble signal blending, volatility sizing, fee-adjusted net returns, equity curves, peak equity tracking, and circuit breaker triggers.
3. **`Raw_BTC` & `Raw_SHIB`** — Historical OHLCV daily price datasets powering the engine.

## Disclaimer
This workbook is an analytical and educational modeling project designed to demonstrate systematic backtesting, risk management, and Excel financial engineering. It is not financial advice.
