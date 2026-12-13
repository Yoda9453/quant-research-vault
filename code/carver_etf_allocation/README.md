# Carver ETF Allocation Pipeline (v2.4, long-only)

Instrument- and forecast-weighting framework adapted from Robert Carver's
[Fitting blunt instrument weights](https://qoppac.blogspot.com/2026/11/fitting-blunt-instrument-weights.html),
applied to ETFs using total return data.

Baby step: 2 strategies (fast trend EWMAC 8/32, slow trend EWMAC 32/128), long-only
(negative signal = cash), no leverage by default.

## Files

| File | Purpose |
|---|---|
| `carver_etf_pipeline.json` | Process spec (7 stages) **and** the config the code reads |
| `carver_etf_pipeline.py` | The pipeline |
| `make_bbg_template.py` / `etf_input_TEMPLATE_bloomberg.xlsx` | Bloomberg input template: BDH per ticker, no fill, checks sheet, meta with roles |
| `PROCESS.md` | How we built this, design decisions, tests, open items |
| `make_sample_input.py` | Builds a synthetic test workbook (not market data) |
| `etf_input_SAMPLE_synthetic.xlsx` | Synthetic input showing the expected layout |

## Input workbook (from Bloomberg)

| Sheet | Columns | Content |
|---|---|---|
| `tr_return` | `Date`, ETF1, ETF2, ... | Daily total return **in %** (e.g. 0.53 = 0.53%) |
| `close` | `Date`, ETF1, ETF2, ... | Unadjusted close (only used for share counts) |
| `meta` (optional) | `instrument`, `asset_class`, `cost_bps_one_way` | Grouping and one-way cost (half spread + commission) |

Leave non-trading days blank (not 0). ETF names must match across sheets.

## Run

```bash
pip install -r requirements.txt
python carver_etf_pipeline.py carver_etf_pipeline.json --input etf_input.xlsx
# test with synthetic data:
python make_sample_input.py
python carver_etf_pipeline.py carver_etf_pipeline.json --input etf_input_SAMPLE_synthetic.xlsx
```

Outputs `carver_etf_output.xlsx` (backtest stats, latest positions/shares,
instrument weights by year for both methods, IDM, forecast weights, FDM,
diagnostics, daily returns) and an equity-curve PNG.

## Stages

1. Data checks (duplicates, stale, spikes) and blended vol (70% EWMA35 + 30% 10y avg)
2. Forecasts scaled to avg |10|, capped ±20, floored at 0; rule P&L and SR costs
3. Forecast weights per ETF: drop SR cost > 0.13; own / asset-class / universe pooled fits, shrink SR 0.5 / corr 0.75, average; FDM
4. Fitting P&L with this year's forecast weights over the whole window
5. Instrument weights: group by asset class (or cluster); `equal` vs `shrunk_sr`; IDM on weekly corr
6. Positions: forecast/10 × vol scalar × weight × IDM, gross cap, 10% buffer
7. Out-of-sample backtest (weights fitted at year end Y used only in Y+1) vs equal-weight and inverse-vol buy & hold

## Adding strategies

Append to `config.strategies` in the JSON. Supported types: `ewmac` (`fast_span`, `slow_span`) and
`breakout` (`lookback`, optional `smooth`). A new type is one function added to the `SIGNALS`
registry in the code.

## Known simplifications

- Sharpe ratios are on total returns without subtracting a risk-free rate.
- The backtest holds target notional weights; it ignores drift within the buffer band.
- All ETFs are assumed to be in the base currency (no FX sheet yet).
- With long-only, no leverage and floored forecasts, realised vol runs well below `target_vol_annual`.
