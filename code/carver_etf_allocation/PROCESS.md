# Carver ETF Allocation: Build Process & Decision Log

Started 9 Dec 2026. This file records **how** the pipeline was built and **why** each
choice was made, so the process can be repeated or extended later.

- Source method: Robert Carver, [Fitting blunt instrument weights](https://qoppac.blogspot.com/2026/11/fitting-blunt-instrument-weights.html) (Nov 2026)
- Code: `code/carver_etf_allocation/` in this repo (PR #1)
- Alignment checklist (Claude Sheet): https://claude.ai/artifact/4pQvcu4yNtNPLBaEtwR5xt
- First-draft plan: `carver_allocation_pipeline.json` (v1.0, futures/Bloomberg version) in Google Drive

---

## 1. How we got here (process we followed)

| Step | What we did | Output |
|---|---|---|
| 1 | Read Carver's post and the v1 JSON plan in Google Drive; listed the steps and the gaps between them (duplicates, stale instruments, roll costs, start-simple advice) | Gap list |
| 2 | Mapped the method onto a Bloomberg Excel layout (Date + one column per instrument) | Data requirements |
| 3 | Adapted the method to **ETFs with total return data** and **multiple strategies** | Design decisions (section 2) |
| 4 | Fixed the baby-step scope: 2 strategies, long-only, ETF TR % + unadjusted close in separate sheets | Scope (section 3) |
| 5 | Wrote `carver_etf_pipeline.json` v2.0: the 7-stage spec **and** the config the code reads | JSON |
| 6 | Wrote `carver_etf_pipeline.py`; tested on synthetic data with known traps | Code + test results (section 5) |
| 7 | Pushed to GitHub (`quant-research-vault`, branch `carver-etf-allocation`, PR #1) | PR |
| 8 | Built a 36-item checklist comparing the code with the blog, item by item | Checklist Sheet |
| 9 | Wrote this file | PROCESS.md |

**Repeat this loop for every extension:** read the source → write down the decision →
update the JSON first → change the code → test on synthetic data → update the checklist → commit.

---

## 2. Key design decisions (and why)

| # | Decision | Why |
|---|---|---|
| D1 | Allocate across **vol-targeted ETF subsystems**, not raw ETF returns | Carver weights instruments on the P&L of each instrument's trading system, not on buy-and-hold returns |
| D2 | **Across then down**: blend strategies inside each ETF first (forecast weights + FDM), then weight ETFs (instrument weights + IDM) | Carver's hierarchy; FDM/IDM work cleanly. If strategies ever become separate books, put strategy at the top of the hierarchy instead |
| D3 | Use ETF **total return** series for signals, P&L and % vol; **unadjusted close** only for share counts | TR has no roll jumps, so one series replaces Carver's back-adjusted + unadjusted pair. TR level drifts from the traded price as dividends accumulate |
| D4 | **Long-only**: forecasts floored at 0; negative signal = cash | Shorting not allowed in the baby step. Cost: roughly halves the trend benefit and leaves capital in cash |
| D5 | **No leverage** (gross exposure ≤ 100%) | Leverage not set up. Consequence: realised vol (~6% in tests) stays well below the 12% target |
| D6 | Group by **asset class labels** by default (clustering available as an option) | Fewer than ~30 ETFs; Carver says handcrafted labels give similar results unless correlations differ a lot |
| D7 | Instrument weights method **`equal`** first, **`shrunk_sr`** as comparison | In Carver's test, equal weights inside clusters (ignoring SR) beat the full fitting machinery net of costs (1.02 vs 0.93 SR) |
| D8 | Forecast weights: pool estimates (own / asset class / universe) and average | ETF histories are short (2000s onward); pooling stabilises the 2-rule fit. *Source to verify (checklist #13)* |
| D9 | Expanding window capped at 30 years, refit every year end; weights used only in the next year | Carver's pure out-of-sample rule; ETF histories are shorter than 30 years anyway |
| D10 | Costs = half spread + commission (no rolls); expense ratio already inside TR | ETF cost structure differs from futures |

---

## 3. Baby-step scope (v2.0)

- Strategies: `trend_fast` EWMAC 8/32, `trend_slow` EWMAC 32/128
- Long-only, no leverage, 10% buffer, 12% vol target (not reachable under D4 + D5)
- All ETFs assumed in the base currency (no FX sheet yet)
- Sharpe ratios on total returns with no risk-free deduction

---

## 4. How to run with real data

1. **Bloomberg export** → one workbook, `etf_input.xlsx` (git-ignored, keep it local):
   - `tr_return`: `Date`, then one column per ETF, daily total return **in %**
   - `close`: same layout, unadjusted close
   - `meta`: `instrument`, `asset_class`, `cost_bps_one_way`
   - Leave holidays blank (not 0). ETF names must match across sheets.
2. **Choose the universe:** one ETF per exposure (no SPY + IVV), no leveraged/inverse ETFs.
   Give each asset class a similar number of ETFs: with `equal`, a class with one ETF gets
   the same share as a class with five.
3. Run:
   ```bash
   pip install -r requirements.txt
   python carver_etf_pipeline.py carver_etf_pipeline.json --input etf_input.xlsx
   ```
4. Read the output workbook in this order:
   `diagnostics` → `instrument_weights` (status column) → `backtest_stats` → `latest_positions`.
5. Change settings **only in the JSON**, never hard-code them in the Python.

---

## 5. Tests done (9 Dec 2026, synthetic data)

| Test | Result |
|---|---|
| Duplicate ETF (corr 0.999) | Dropped, longer history kept, listed in diagnostics |
| Stale ETF (data stops Mar 2025) | Weight 0 from the 2025 fit; position closed |
| ETF with no price data at all | Never enters; weight 0 every year |
| Look-ahead: cut data at mid-2020 | 2015 weights and returns to 2019 identical → no future data used |
| Gross exposure cap | Max 100% (bug found and fixed: the buffer had allowed 108%) |
| Stale position frozen | Bug found and fixed: excluded ETFs are now closed out |

Rerun these after any code change: `python make_sample_input.py`, then run the pipeline on
`etf_input_SAMPLE_synthetic.xlsx`.

---

## 6. Open items

From the alignment checklist:

- [ ] **Gap:** multi-level cluster tree (only needed above ~36 ETFs)
- [ ] **Gap:** add pysystemtrade-default preset (equal SR, corr shrinkage 0.5) as a third method
- [ ] **Gap:** add a "broken rule" case to the synthetic tests (Carver's corrupted-data test)
- [ ] **Verify:** vol settings (span 35 vs Carver's book 32)
- [ ] **Verify:** FDM on shrunk vs raw forecast correlations
- [ ] **Verify:** 3-level pooled forecast-weight averaging against Carver's forecast-weight post

Next steps:

- [ ] Send the ETF list with asset classes → fill the `meta` sheet
- [ ] First run on real Bloomberg data; review diagnostics
- [ ] Decide on leverage / gross cap vs a lower vol target
- [ ] Add strategies (carry, breakout): one JSON entry + one signal function each
- [ ] Add an FX sheet if non-base-currency ETFs are used

---

## 7. Change log

| Date | Version | Change |
|---|---|---|
| 2026-12-09 | v1.0 | Futures/Bloomberg plan JSON (Google Drive) |
| 2026-12-09 | v2.0 | ETF long-only adaptation: JSON spec + Python pipeline + synthetic tests; buffer/exposure and stale-position fixes; alignment checklist; this file |
