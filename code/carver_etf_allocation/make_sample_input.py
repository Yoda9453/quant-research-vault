#!/usr/bin/env python3
"""Build a SYNTHETIC test workbook in the expected input layout.
Not market data - only for checking the pipeline runs and behaves sensibly."""
import numpy as np
import pandas as pd

rng = np.random.default_rng(7)
dates = pd.bdate_range("2004-01-02", "2026-12-08")
n = len(dates)

spec = {  # name: (asset_class, ann_vol, ann_drift, start, factor loadings eq/bond/cmdty, cost_bps)
    "EQ_US":   ("equity",      0.17, 0.08, "2004-01-02", (1.0, 0.0, 0.0), 1),
    "EQ_DEV":  ("equity",      0.18, 0.06, "2004-01-02", (0.85, 0.0, 0.1), 2),
    "EQ_EM":   ("equity",      0.23, 0.07, "2005-06-01", (0.75, 0.0, 0.25), 4),
    "BD_LONG": ("bond",        0.14, 0.04, "2004-01-02", (-0.2, 1.0, 0.0), 2),
    "BD_MID":  ("bond",        0.07, 0.03, "2004-01-02", (-0.1, 0.9, 0.0), 2),
    "BD_CORP": ("bond",        0.08, 0.04, "2006-03-01", (0.2, 0.8, 0.0), 4),
    "GOLD":    ("commodity",   0.16, 0.05, "2005-01-03", (0.0, 0.2, 0.5), 3),
    "CMDTY":   ("commodity",   0.20, 0.02, "2007-01-02", (0.3, 0.0, 1.0), 6),
    "REIT":    ("real_estate", 0.22, 0.06, "2004-01-02", (0.7, 0.3, 0.0), 4),
    "STALE_X": ("equity",      0.20, 0.05, "2008-01-02", (0.6, 0.0, 0.0), 8),
}

# persistent factor drifts -> gives trend something to find
def factor(vol):
    regime = np.zeros(n)
    for t in range(1, n):
        regime[t] = 0.998 * regime[t - 1] + rng.normal(0, 0.06)
    return regime * vol / 16 * 0.15 + rng.normal(0, vol / 16, n)

F = np.vstack([factor(0.16), factor(0.07), factor(0.18)])

ret = pd.DataFrame(index=dates)
for name, (ac, vol, mu, start, load, _) in spec.items():
    sys_part = np.array(load) @ F
    sys_vol = sys_part.std() * 16
    idio = rng.normal(0, max(vol ** 2 - sys_vol ** 2, (0.3 * vol) ** 2) ** 0.5 / 16, n)
    r = mu / 256 + sys_part + idio
    s = pd.Series(r, index=dates)
    s[s.index < start] = np.nan
    ret[name] = s

# duplicate of EQ_US (tracks the same index), shorter history
ret["EQ_US_DUP"] = ret["EQ_US"] + rng.normal(0, 0.0004, n)
ret.loc[ret.index < "2010-01-04", "EQ_US_DUP"] = np.nan
# stale ETF: stops trading in March 2025
ret.loc[ret.index > "2025-03-31", "STALE_X"] = np.nan
# a few random holidays per instrument
for c in ret.columns:
    ret.loc[ret.sample(frac=0.01, random_state=hash(c) % 1000).index, c] = np.nan

tr_pct = ret * 100
close = pd.DataFrame(index=dates)
for c in ret.columns:
    idx = (1 + ret[c].fillna(0)).cumprod().where(ret[c].notna())
    div_y = 0.02 if spec.get(c, ("equity",))[0] != "commodity" else 0.0
    close[c] = (50 * idx * np.exp(-div_y * np.arange(n) / 256)).round(2)
    close.loc[ret[c].isna(), c] = np.nan

meta = pd.DataFrame([{"instrument": k, "asset_class": v[0], "cost_bps_one_way": v[5]} for k, v in spec.items()]
                    + [{"instrument": "EQ_US_DUP", "asset_class": "equity", "cost_bps_one_way": 1}])

with pd.ExcelWriter("etf_input_SAMPLE_synthetic.xlsx") as xw:
    tr_pct.round(4).rename_axis("Date").to_excel(xw, sheet_name="tr_return")
    close.rename_axis("Date").to_excel(xw, sheet_name="close")
    meta.to_excel(xw, sheet_name="meta", index=False)
print("written", tr_pct.shape)
