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
| D11 | **Never fill missing data** (no previous-close fill). Bloomberg `Days=T`, `Fill=B`, one BDH block per ticker; Python aligns on dates | Filling creates fake 0% days: understates vol (oversized positions), distorts correlations, hides dead ETFs, and double-counts returns in the TR field |
| D12 | **BIL = cash** (`role = cash`): not traded; idle capital earns its return; Sharpe also reported in excess of it | T-bill vol is ~0, so vol targeting would give it a huge position and crowd out everything else |
| D13 | **Leverage pays for borrowing**: gross > 100% pays the cash return + `borrow_spread_annual` (default 1%) | Without it leverage was free in the backtest. On the 12 Dec 2026 data a 150% cap gives ~7.5% realised vol, not 12%; reaching 12% needs ~1.8x average and up to ~4.8x gross, mostly in bond ETFs |
| D14 | **Shorts tested, kept off by default** (`forecast.floor = null` turns them on; gross counts longs + shorts; shorts pay `short_borrow_fee_annual`, proceeds earn the cash rate) | On the 12 Dec 2026 data (2008+), the short side lost 0.8-2.3% a year: Sharpe vs cash fell from 0.56 to 0.33 unlevered. Shorts paid off only in crisis years (2008 +13%, 2022 +9% vs +4.5%, -1.4% long-only). Most of these ETFs carry a positive risk premium, so shorting them has a running cost |
| D15 | **Long-only floor moved to the combined forecast** (`floor_level = combined`) | Signals can now offset each other before the floor. On 12 Dec 2026 data (2008+, unlevered) Sharpe vs cash rose from 0.56 to 0.60 with the same two EWMAC rules |
| D16 | **Breakout fast (40d) and slow (160d) added** via a signal registry (`SIGNALS` in the code) | Breakout is ~0.94 correlated with the EWMAC rule of the same speed, so it adds robustness more than diversification: 4 rules gave Sharpe 0.56 vs 0.60 for 2 EWMAC rules. The max-SR fit put ~76% on breakout_slow. Next: cluster rules by speed in the forecast weights, or add a genuinely different signal (carry, relative momentum) |
| D17 | **Forecast weights grouped by style** (50% EWMAC / 50% breakout, fast vs slow fitted inside each with pooling + shrinkage). Speed grouping (50% fast / 50% slow) tested and rejected | 2008+, unlevered, Sharpe vs cash: 2 EWMAC fitted 0.60; 4 rules one fit 0.56 (76% on one rule); speed groups 0.53 (forces 50% into weaker, costlier fast signals, turnover 5.3 to 8.0); **style groups 0.58, no rule above 50%**. Differences of 0.02-0.05 are within noise; style grouping chosen for robustness |

---

## 3. Baby-step scope (v2.0)

- Strategies: `trend_fast` EWMAC 8/32, `trend_slow` EWMAC 32/128, `breakout_fast` 40d, `breakout_slow` 160d (from v2.4)
- Long-only, no leverage, 10% buffer, 12% vol target (not reachable under D4 + D5)
- All ETFs assumed in the base currency (no FX sheet yet)
- Sharpe ratios on total returns, and in excess of the cash ETF (BIL) when one is set

---

## 4. How to run with real data

1. **Bloomberg export**: open `etf_input_TEMPLATE_bloomberg.xlsx` on the terminal, let it load,
   check the `checks` sheet, save as `etf_input.xlsx` (git-ignored, keep it local).
   - `bbg_tr_raw`: one block per ticker, `=BDH(ticker,"DAY_TO_DAY_TOT_RETURN_GROSS_DVDS",start,end,"Days=T","Fill=B","Dts=S")`
   - `bbg_close_raw`: same with `PX_LAST` plus `"CshAdjNormal=N","CshAdjAbnormal=N","CapChg=N"`
   - `meta`: `instrument`, `role` (trade / cash / exclude), `asset_class`, `cost_bps_one_way`
   - Never fill blanks. The older single-table layout (`tr_return` / `close`) still works.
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

- [x] ETF list (17 ETFs + BIL as cash) and draft `meta` sheet in the Bloomberg template
- [ ] Replace placeholder costs with Bloomberg average bid-ask
- [ ] First run on real Bloomberg data; review diagnostics
- [ ] Decide on leverage / gross cap vs a lower vol target
- [x] Breakout added (v2.4)
- [x] Group rules in forecast weights (v2.5: by style; speed grouping tested, worse)
- [ ] Add a different signal (carry needs extra Bloomberg yield data; relative momentum needs prices only): one function in `SIGNALS` + one JSON entry
- [ ] Add an FX sheet if non-base-currency ETFs are used

---

## 7. Change log

| Date | Version | Change |
|---|---|---|
| 2026-12-09 | v1.0 | Futures/Bloomberg plan JSON (Google Drive) |
| 2026-12-09 | v2.0 | ETF long-only adaptation: JSON spec + Python pipeline + synthetic tests; buffer/exposure and stale-position fixes; alignment checklist; this file |
| 2026-12-13 | v2.5 | Grouped forecast weights (style default, speed option); see D17 |
| 2026-12-13 | v2.4 | Signal registry; breakout fast/slow; floor on combined forecast (D15, D16) |
| 2026-12-12 | v2.3 | Optional shorts, long/short P&L split, short borrow fee (see D14) |
| 2026-12-12 | v2.2 | Borrowing cost on leverage; leverage / vol-target sweep on real data (see D13) |
| 2026-12-12 | v2.1 | Bloomberg template (BDH per ticker, no fill, checks sheet); reader for it; meta `role` column; BIL as cash with excess-of-cash Sharpe |
