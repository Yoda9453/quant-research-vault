#!/usr/bin/env python3
"""
Carver-style allocation pipeline for a long-only ETF multi-strategy portfolio.

Reads:  carver_etf_pipeline.json (process spec + config)
        an Excel workbook with sheets:
          tr_return : Date, ETF1, ETF2, ...  daily total return (in % by default)
          close     : Date, ETF1, ETF2, ...  unadjusted close price
          meta      : instrument, asset_class, cost_bps_one_way   (optional)
Writes: an output workbook (weights by year, FDM/IDM, backtest stats, latest
        positions) and an equity-curve chart.

Usage:  python carver_etf_pipeline.py carver_etf_pipeline.json [--input file.xlsx] [--output out.xlsx]

Stages follow the JSON:
  1 data & vol  2 signals  3 forecast weights  4 fitting P&L
  5 instrument weights  6 positions  7 out-of-sample evaluation
"""
from __future__ import annotations

import argparse
import json
import math
import warnings
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.cluster.hierarchy import fcluster, linkage
from scipy.optimize import minimize
from scipy.spatial.distance import squareform

warnings.filterwarnings("ignore", category=RuntimeWarning)


# =============================================================================
# Helpers
# =============================================================================
class Ctx:
    """Holds config-derived constants."""

    def __init__(self, cfg: dict):
        self.cfg = cfg
        self.D = cfg["fitting"]["days_per_year"]
        self.sqrtD = math.sqrt(self.D)


def ann_sr(x: pd.Series, D: int) -> float:
    x = x.dropna()
    if len(x) < 20 or x.std() == 0:
        return np.nan
    return x.mean() / x.std() * math.sqrt(D)


def sr_cost(gross: pd.Series, net: pd.Series, D: int) -> float:
    g = gross.dropna()
    n = net.reindex(g.index)
    if len(g) < 20 or g.std() == 0:
        return np.nan
    return (g.mean() - n.mean()) / g.std() * math.sqrt(D)


def nearest_psd(c: np.ndarray) -> np.ndarray:
    c = (c + c.T) / 2
    vals, vecs = np.linalg.eigh(c)
    if vals.min() >= 1e-8:
        return c
    vals = np.clip(vals, 1e-8, None)
    c = vecs @ np.diag(vals) @ vecs.T
    d = np.sqrt(np.diag(c))
    c = c / np.outer(d, d)
    np.fill_diagonal(c, 1.0)
    return c


def avg_offdiag(c: np.ndarray) -> float:
    n = c.shape[0]
    if n < 2:
        return 0.0
    off = c[~np.eye(n, dtype=bool)]
    off = off[np.isfinite(off)]
    return float(off.mean()) if len(off) else 0.0


def shrink_inputs(sr: np.ndarray, corr: np.ndarray, years: float,
                  s_sr: float, s_corr: float, full_years: float):
    """Shrink SR toward their mean and correlations toward their average.
    With less than full_years of data, shrinkage rises linearly toward 1."""
    scale = min(1.0, years / full_years) if full_years > 0 else 1.0
    e_sr = 1 - (1 - s_sr) * scale
    e_c = 1 - (1 - s_corr) * scale
    sr = np.asarray(sr, float)
    sr_mean = np.nanmean(sr) if np.isfinite(sr).any() else 0.0
    sr = np.where(np.isfinite(sr), sr, sr_mean)
    sr_sh = (1 - e_sr) * sr + e_sr * sr_mean
    c = np.asarray(corr, float).copy()
    avg = avg_offdiag(c)
    c = np.where(np.isfinite(c), c, avg)
    c = (1 - e_c) * c + e_c * avg
    np.fill_diagonal(c, 1.0)
    return sr_sh, nearest_psd(c)


def max_sr_weights(mu: np.ndarray, C: np.ndarray) -> np.ndarray:
    """Long-only, fully invested max-SR weights for vol-normalised assets."""
    n = len(mu)
    if n == 1:
        return np.ones(1)
    if not np.any(mu > 0):
        return np.ones(n) / n  # nothing has positive expected SR -> equal

    def neg_sr(w):
        v = w @ C @ w
        return -(w @ mu) / math.sqrt(max(v, 1e-12))

    res = minimize(neg_sr, np.ones(n) / n, method="SLSQP",
                   bounds=[(0.0, 1.0)] * n,
                   constraints=[{"type": "eq", "fun": lambda w: w.sum() - 1}],
                   options={"maxiter": 500, "ftol": 1e-10})
    w = np.clip(res.x if res.success else np.ones(n) / n, 0, None)
    return w / w.sum()


def div_multiplier(w: np.ndarray, corr: np.ndarray, cap: float) -> float:
    c = np.asarray(corr, float).copy()
    c = np.where(np.isfinite(c), c, 0.0)
    c = np.clip(c, 0.0, None)  # floor negative correlations at 0
    np.fill_diagonal(c, 1.0)
    v = w @ c @ w
    return float(min(cap, 1 / math.sqrt(v))) if v > 0 else 1.0


def weekly(df: pd.DataFrame, rule: str) -> pd.DataFrame:
    return df.resample(rule).sum(min_count=1)


# =============================================================================
# Stage 1: data, checks, volatility
# =============================================================================
def _read_sheet(xl: pd.ExcelFile, sheet: str, date_col: str) -> pd.DataFrame:
    df = pd.read_excel(xl, sheet_name=sheet)
    cols = {c: str(c).strip() for c in df.columns}
    df = df.rename(columns=cols)
    if date_col not in df.columns:
        date_col = df.columns[0]
    df[date_col] = pd.to_datetime(df[date_col])
    df = df.set_index(date_col).sort_index()
    df = df[~df.index.duplicated(keep="last")]
    return df.apply(pd.to_numeric, errors="coerce")


def short_name(ticker: str) -> str:
    """'SPY US Equity' -> 'SPY'; anything else is kept as typed."""
    t = str(ticker).strip()
    parts = t.split()
    return parts[0] if len(parts) >= 2 and parts[-1].lower() in ("equity", "index", "comdty", "curncy") else t


def _read_paired_raw(xl: pd.ExcelFile, sheet: str) -> pd.DataFrame:
    """Bloomberg layout: row 1 = ticker above each 2-column block (Date, value);
    BDH output from row 2. Each ETF keeps its own trading days, so no misalignment."""
    raw = pd.read_excel(xl, sheet_name=sheet, header=None)
    series = {}
    for j in range(0, raw.shape[1] - 1, 2):
        tick = raw.iat[0, j]
        if pd.isna(tick) or str(tick).strip() == "":
            continue
        name = short_name(tick)
        if name in series:
            raise ValueError(f"{sheet}: ticker {tick} appears twice")
        dates = pd.to_datetime(raw.iloc[1:, j], errors="coerce")
        vals = pd.to_numeric(raw.iloc[1:, j + 1], errors="coerce")  # '#N/A N/A' -> NaN
        s = pd.Series(vals.values, index=dates.values)
        s = s[s.index.notna()]
        s = s[~s.index.duplicated(keep="last")].sort_index()
        series[name] = s
    if not series:
        raise ValueError(f"{sheet}: no data found - has Bloomberg finished loading and was the file saved?")
    df = pd.DataFrame(series)
    df.index = pd.DatetimeIndex(df.index)
    return df.sort_index()


def load_data(cfg: dict, xlsx: Path):
    inp = cfg["input"]
    xl = pd.ExcelFile(xlsx)
    if inp.get("sheet_tr_raw") in xl.sheet_names and inp.get("sheet_close_raw") in xl.sheet_names:
        ret = _read_paired_raw(xl, inp["sheet_tr_raw"])
        close = _read_paired_raw(xl, inp["sheet_close_raw"])
    else:
        ret = _read_sheet(xl, inp["sheet_tr_return"], inp["date_column"])
        close = _read_sheet(xl, inp["sheet_close"], inp["date_column"])
    if inp.get("tr_return_in_percent", True):
        ret = ret / 100.0

    only_ret = sorted(set(ret.columns) - set(close.columns))
    only_close = sorted(set(close.columns) - set(ret.columns))
    cols = [c for c in ret.columns if c in close.columns]
    idx = ret.index.union(close.index)
    ret = ret.reindex(idx)[cols]
    close = close.reindex(idx)[cols]
    ret = ret.dropna(how="all")
    close = close.reindex(ret.index)

    d = cfg["defaults"]
    meta = pd.DataFrame(index=pd.Index(cols, name="instrument"))
    meta["asset_class"] = d["asset_class"]
    meta["cost_bps_one_way"] = d["cost_bps_one_way"]
    meta["role"] = "trade"
    if inp.get("sheet_meta") in xl.sheet_names:
        m = pd.read_excel(xl, sheet_name=inp["sheet_meta"])
        m.columns = [str(c).strip().lower() for c in m.columns]
        key = "instrument" if "instrument" in m.columns else m.columns[0]
        m = m[m[key].notna()]
        m[key] = m[key].astype(str).map(short_name)
        m = m.set_index(key)
        for col in ["asset_class", "cost_bps_one_way", "role"]:
            if col in m.columns:
                s = m[col].reindex(meta.index)
                meta[col] = s.where(s.notna(), meta[col])
    meta["cost_bps_one_way"] = pd.to_numeric(meta["cost_bps_one_way"]).fillna(d["cost_bps_one_way"])
    meta["asset_class"] = meta["asset_class"].astype(str)
    meta["role"] = meta["role"].astype(str).str.strip().str.lower()

    issues = []
    # cash instrument (e.g. BIL): not traded; its return is earned on uninvested capital
    cash_names = list(meta.index[meta["role"] == "cash"])
    if len(cash_names) > 1:
        raise ValueError(f"Only one instrument may have role 'cash', found {cash_names}")
    cash_ret = ret[cash_names[0]].copy() if cash_names else None
    if cash_names:
        issues.append((cash_names[0], "cash", "Role 'cash': not traded; return earned on idle capital and used as risk-free rate"))
    excl = list(meta.index[meta["role"] == "exclude"])
    for c in excl:
        issues.append((c, "excluded", "Role 'exclude' in meta sheet; not used"))
    keep = [c for c in cols if c not in cash_names and c not in excl]
    ret, close, meta = ret[keep].dropna(how="all"), close[keep], meta.loc[keep]
    close = close.reindex(ret.index)
    if cash_ret is not None:
        cash_ret = cash_ret.reindex(ret.index)
    for c in only_ret:
        issues.append((c, "missing_in_close", "In tr_return but not in close; dropped"))
    for c in only_close:
        issues.append((c, "missing_in_tr_return", "In close but not in tr_return; dropped"))
    return ret, close, meta, issues, cash_ret


def live_mask(ret: pd.DataFrame) -> pd.DataFrame:
    """True between each instrument's first and last valid return."""
    first = ret.apply(lambda s: s.first_valid_index())
    last = ret.apply(lambda s: s.last_valid_index())
    m = pd.DataFrame(False, index=ret.index, columns=ret.columns)
    for c in ret.columns:
        if first[c] is not None:
            m.loc[first[c]:last[c], c] = True
    return m


def check_duplicates(ret: pd.DataFrame, thr: float, min_overlap: int):
    hist = ret.notna().sum().sort_values(ascending=False)
    corr = ret.corr(min_periods=min_overlap)
    keep, dropped = [], []
    for c in hist.index:
        dup = None
        for k in keep:
            v = corr.loc[c, k]
            if np.isfinite(v) and v > thr:
                dup = (k, v)
                break
        if dup:
            dropped.append((c, "duplicate",
                            f"Daily-return corr {dup[1]:.3f} with {dup[0]} "
                            f"(longer history kept); dropped"))
        else:
            keep.append(c)
    return [c for c in ret.columns if c in keep], dropped


def daily_vol(ret: pd.DataFrame, vc: dict, live: pd.DataFrame, D: int) -> pd.DataFrame:
    ew = np.sqrt((ret ** 2).ewm(span=vc["ewma_span_days"],
                                min_periods=vc["min_periods_days"],
                                ignore_na=True).mean())
    ew = ew.ffill().where(live)
    lr = ew.rolling(int(vc["long_run_years"] * D), min_periods=1).mean()
    vol = vc["ewma_weight"] * ew + vc["long_run_weight"] * lr
    return vol.clip(lower=1e-4)


# =============================================================================
# Stage 2: signals and rule P&L
# =============================================================================
def ewmac_raw(price: pd.DataFrame, vol: pd.DataFrame, fast: int, slow: int) -> pd.DataFrame:
    f = price.ewm(span=fast, min_periods=slow).mean()
    s = price.ewm(span=slow, min_periods=slow).mean()
    return (f - s) / (price * vol)


def breakout_raw(price: pd.DataFrame, lookback: int, smooth: int | None = None) -> pd.DataFrame:
    """Carver's breakout: where the price sits in its rolling high-low range,
    -20 at the low, +20 at the high, then smoothed (span = lookback / 4)."""
    smooth = smooth or max(int(lookback / 4), 1)
    mp = int(math.ceil(lookback / 2))
    hi = price.rolling(lookback, min_periods=mp).max()
    lo = price.rolling(lookback, min_periods=mp).min()
    rng = (hi - lo).where(hi > lo)
    raw = 40.0 * (price - (hi + lo) / 2) / rng
    return raw.ewm(span=smooth, min_periods=int(math.ceil(smooth / 2))).mean()


# Signal registry: type -> function(price, vol, params). Add new signals here,
# then list them in config.strategies with their parameters.
SIGNALS = {
    "ewmac": lambda price, vol, p: ewmac_raw(price, vol, p["fast_span"], p["slow_span"]),
    "breakout": lambda price, vol, p: breakout_raw(price, p["lookback"], p.get("smooth")),
}


def scale_forecast(raw: pd.DataFrame, fc_cfg: dict) -> pd.DataFrame:
    a = raw.abs()
    mp = fc_cfg["scalar_min_periods_days"]
    if fc_cfg.get("scalar_pooled", True):
        s_sum = a.sum(axis=1).cumsum()
        s_cnt = a.notna().sum(axis=1).cumsum()
        days = (a.notna().sum(axis=1) > 0).cumsum()
        avg = (s_sum / s_cnt).where(days >= mp)
        scaled = raw.mul(fc_cfg["target_abs_forecast"] / avg, axis=0)
    else:
        avg = a.expanding(min_periods=mp).mean()
        scaled = raw * (fc_cfg["target_abs_forecast"] / avg)
    out = scaled.clip(-fc_cfg["cap"], fc_cfg["cap"])
    # floor_level "rule": floor each signal (v2.0-2.3 behaviour). "combined" (default):
    # signals keep their negative values so they can offset each other; only the
    # combined forecast is floored, in combine().
    if fc_cfg.get("floor") is not None and fc_cfg.get("floor_level", "combined") == "rule":
        out = out.clip(lower=fc_cfg["floor"])
    return out


def position_returns(fc: pd.DataFrame, vol: pd.DataFrame, r0: pd.DataFrame,
                     cost: pd.Series, vol_target_daily: float):
    """Vol-targeted positions from forecasts; returns gross, net (decimal)."""
    pos = (fc / 10.0) * (vol_target_daily / vol)
    valid = pos.notna()
    pos = pos.fillna(0.0)
    gross = (pos.shift(1) * r0).where(valid.shift(1, fill_value=False))
    tc = pos.diff().abs().mul(cost, axis=1)
    net = gross - tc.where(gross.notna())
    return gross, net


# =============================================================================
# Stage 3-5: annual fitting
# =============================================================================
def combine(fcs: dict, w: pd.Series, fdm: float, inst: str, cap: float, floor) -> pd.Series:
    s = None
    for rule, wt in w.items():
        if wt <= 0:
            continue
        x = fcs[rule][inst] * wt
        s = x if s is None else s + x
    if s is None:
        return pd.Series(np.nan, index=next(iter(fcs.values())).index)
    out = (s * fdm).clip(-cap, cap)
    if floor is not None:
        out = out.clip(lower=floor)
    return out


def fit_forecast_weights(ctx, win, fcs, rule_gross, rule_net, meta, insts):
    """Stage 3 for one fit date. Returns {inst: (weights Series, fdm, cost Series)}."""
    fwc = ctx.cfg["forecast_weights"]
    rules = list(fcs.keys())
    group_key = fwc.get("grouping", "none")
    rule_group = {s["name"]: s.get(group_key, s["name"]) for s in ctx.cfg["strategies"]}
    D = ctx.D
    stats = {}
    for i in insts:
        g = pd.DataFrame({r: rule_gross[r][i].loc[win] for r in rules})
        n = pd.DataFrame({r: rule_net[r][i].loc[win] for r in rules})
        g = g.dropna(how="all")
        if len(g) < 20:
            continue
        stats[i] = {
            "sr": pd.Series({r: ann_sr(g[r], D) for r in rules}),
            "cost": pd.Series({r: sr_cost(g[r], n[r], D) for r in rules}),
            "corr": g.corr(min_periods=20).reindex(index=rules, columns=rules),
            "years": g.notna().all(axis=1).sum() / D,
        }

    def pooled(members):
        members = [m for m in members if m in stats]
        if not members:
            return None
        sr = pd.concat([stats[m]["sr"] for m in members], axis=1).mean(axis=1)
        corr = sum(stats[m]["corr"].fillna(0).values for m in members) / len(members)
        years = sum(stats[m]["years"] for m in members)
        return sr, pd.DataFrame(corr, index=rules, columns=rules), years

    by_class = meta.loc[list(stats.keys()), "asset_class"]
    out = {}
    for i, st in stats.items():
        cost = st["cost"].fillna(0.0)
        kept = [r for r in rules if np.isfinite(st["sr"][r]) and cost[r] <= fwc["max_rule_sr_cost"]]
        if not kept:
            out[i] = (pd.Series(0.0, index=rules), 1.0, cost)
            continue
        def fit_subset(sub):
            """Pooled, shrunk max-SR fit over the rules in sub (averaged across pooling levels)."""
            if len(sub) == 1:
                return np.ones(1)
            ws = []
            for level in fwc["pooling_levels"]:
                if level == "instrument":
                    src = (st["sr"], st["corr"], st["years"])
                elif level == "asset_class":
                    src = pooled(by_class[by_class == by_class[i]].index)
                else:
                    src = pooled(list(stats.keys()))
                if src is None:
                    continue
                sr, corr, yrs = src
                sr_sh, c_sh = shrink_inputs(sr[sub].values, corr.loc[sub, sub].values, yrs,
                                            fwc["sr_shrinkage"], fwc["corr_shrinkage"],
                                            fwc["full_shrinkage_years"])
                ws.append(max_sr_weights(sr_sh - cost[sub].values, c_sh))
            w = np.mean(ws, axis=0)
            return w / w.sum()

        weights = pd.Series(0.0, index=rules)
        if fwc.get("grouping", "none") == "none":
            weights[kept] = fit_subset(kept)
        else:
            # Handcrafted hierarchy: equal weight across groups (e.g. fast vs slow),
            # then equal or shrunk-SR weights inside each group.
            groups = {}
            for r in kept:
                groups.setdefault(rule_group.get(r, r), []).append(r)
            for members in groups.values():
                if fwc.get("group_method", "equal") == "equal":
                    inner = np.ones(len(members)) / len(members)
                else:
                    inner = fit_subset(members)
                weights[members] = inner / len(groups)
        w = weights[kept].values
        fcor = pd.DataFrame({r: fcs[r][i].loc[win] for r in kept}).corr(min_periods=20).values
        fdm = div_multiplier(w, fcor, fwc["fdm_cap"]) if len(kept) > 1 else 1.0
        out[i] = (weights, fdm, cost)
    return out


def cluster_groups(corr: pd.DataFrame, target: int) -> pd.Series:
    names = list(corr.index)
    n = len(names)
    if n <= target:
        return pd.Series("cluster_1", index=names)
    c = corr.fillna(avg_offdiag(corr.values)).values.copy()
    np.fill_diagonal(c, 1.0)
    d = np.sqrt(np.clip(0.5 * (1 - c), 0, None))
    np.fill_diagonal(d, 0.0)
    Z = linkage(squareform(d, checks=False), method="average")
    lab = fcluster(Z, math.ceil(n / target), criterion="maxclust")
    return pd.Series([f"cluster_{k}" for k in lab], index=names)


def fit_instrument_weights(ctx, sub_g, sub_n, meta, method):
    """Stage 5 for one fit date. sub_g/sub_n: daily subsystem returns (eligible only)."""
    ic = ctx.cfg["instrument_weights"]
    D = ctx.D
    insts = list(sub_g.columns)
    wk = weekly(sub_g, ic["corr_resample"])
    corr = wk.corr(min_periods=26)

    if ic["grouping"] == "cluster":
        groups = cluster_groups(corr, ic["cluster_target_size"])
    else:
        groups = meta.loc[insts, "asset_class"]

    def opt(g, n, c):
        sr = np.array([ann_sr(g[x], D) for x in g.columns])
        cs = np.array([sr_cost(g[x], n[x], D) for x in g.columns])
        cs = np.where(np.isfinite(cs), cs, 0.0)
        yrs = np.median(g.notna().sum().values) / D
        sr_sh, c_sh = shrink_inputs(sr, c.values, yrs, ic["sr_shrinkage"],
                                    ic["corr_shrinkage"], ic["full_shrinkage_years"])
        return max_sr_weights(sr_sh - cs, c_sh)

    w = pd.Series(0.0, index=insts)
    glist = sorted(groups.unique())
    within = {}
    g_ret_g, g_ret_n = {}, {}
    for gname in glist:
        mem = list(groups[groups == gname].index)
        if method == "equal" or len(mem) == 1:
            wi = np.ones(len(mem)) / len(mem)
        else:
            wi = opt(sub_g[mem], sub_n[mem], corr.loc[mem, mem])
        within[gname] = pd.Series(wi, index=mem)
        g_ret_g[gname] = (sub_g[mem].fillna(0) * wi).sum(axis=1).where(sub_g[mem].notna().any(axis=1))
        g_ret_n[gname] = (sub_n[mem].fillna(0) * wi).sum(axis=1).where(sub_n[mem].notna().any(axis=1))

    if method == "equal" or len(glist) == 1:
        across = pd.Series(1.0 / len(glist), index=glist)
    else:
        gg, gn = pd.DataFrame(g_ret_g), pd.DataFrame(g_ret_n)
        across = pd.Series(opt(gg, gn, weekly(gg, ic["corr_resample"]).corr(min_periods=26)), index=glist)

    for gname in glist:
        for m, x in within[gname].items():
            w[m] = across[gname] * x
    idm = div_multiplier(w.values, corr.values, ic["idm_cap"])
    return w, idm, groups


# =============================================================================
# Stage 6-7: positions and out-of-sample backtest
# =============================================================================
def run_backtest(ctx, periods, fcs, vol, r0, ret, cost, method, cash_ret=None):
    """periods: list of (start, end, fit) ; returns daily DataFrame of positions + returns."""
    pc = ctx.cfg["portfolio"]
    fc_cfg = ctx.cfg["forecast"]
    insts = list(r0.columns)
    tv_d = pc["target_vol_annual"] / ctx.sqrtD

    comb_parts, w_parts, idm_parts = [], [], []
    for start, end, fit in periods:
        idx = r0.loc[start:end].index
        if len(idx) == 0:
            continue
        comb = pd.DataFrame(0.0, index=idx, columns=insts)
        for i, (fw, fdm, _) in fit["fw"].items():
            comb[i] = combine({k: v.loc[idx] for k, v in fcs.items()}, fw, fdm, i,
                              fc_cfg["cap"], fc_cfg["floor"]).fillna(0.0)
        iw, idm = fit["iw"][method]
        comb_parts.append(comb)
        w_parts.append(pd.DataFrame([iw.reindex(insts).fillna(0.0).values] * len(idx),
                                    index=idx, columns=insts))
        idm_parts.append(pd.Series(idm, index=idx))
    comb = pd.concat(comb_parts)
    W = pd.concat(w_parts)
    IDM = pd.concat(idm_parts)
    v = vol.loc[comb.index]

    avg_pos = (tv_d / v).mul(IDM, axis=0) * W
    avg_pos = avg_pos.fillna(0.0)
    target = comb / 10.0 * avg_pos
    gross = target.abs().sum(axis=1)  # longs and shorts both count
    scale = (pc["max_gross_exposure"] / gross).clip(upper=1.0).fillna(1.0)
    target = target.mul(scale, axis=0)
    band = pc["buffer_fraction"] * avg_pos.mul(scale, axis=0)

    tradable = ret.loc[comb.index].notna().values
    excluded = (W.values == 0)  # weight 0 this year (stale, short history, ...) -> close out
    T, B = target.values, band.values
    cap_g = pc["max_gross_exposure"]
    H = np.zeros_like(T)
    prev = np.zeros(T.shape[1])
    for t in range(T.shape[0]):
        lo, hi = T[t] - B[t], T[t] + B[t]
        new = np.where(prev < lo, lo, np.where(prev > hi, hi, prev))
        new = np.where(tradable[t], new, prev)
        new = np.where(excluded[t], 0.0, new)
        g = np.abs(new).sum()
        if g > cap_g:  # buffer must never breach the gross exposure cap
            new = new * cap_g / g
        H[t] = new
        prev = new
    H = pd.DataFrame(H, index=comb.index, columns=insts)

    rr = r0.loc[comb.index]
    trades = H.diff().abs()
    trades.iloc[0] = H.iloc[0].abs()
    Hl = H.shift(1).fillna(0)
    pnl_long = (Hl.clip(lower=0) * rr).sum(axis=1)
    pnl_short = (Hl.clip(upper=0) * rr).sum(axis=1)
    pnl_g = pnl_long + pnl_short
    # cash = 1 - net position (longs use cash, short-sale proceeds add to it).
    # Positive cash earns the cash ETF's return; negative cash (leverage) pays it
    # plus borrow_spread_annual. Shorts also pay short_borrow_fee_annual.
    cash_d = cash_ret.reindex(comb.index).fillna(0.0) if cash_ret is not None else 0.0
    net_cash = 1 - H.shift(1).fillna(0).sum(axis=1)
    spread_d = pc.get("borrow_spread_annual", 0.01) / ctx.D
    financing = net_cash.clip(lower=0) * cash_d - (-net_cash).clip(lower=0) * (cash_d + spread_d)
    short_fee = Hl.clip(upper=0).abs().sum(axis=1) * pc.get("short_borrow_fee_annual", 0.005) / ctx.D
    financing = financing - short_fee
    pnl_g = pnl_g + financing
    tcost = trades.mul(cost / 1e4, axis=1).sum(axis=1)
    return {"pos": H, "target": target, "comb": comb, "ret_gross": pnl_g, "financing": financing,
            "ret_net": pnl_g - tcost, "turnover": trades.sum(axis=1), "W": W, "IDM": IDM,
            "pnl_long": pnl_long, "pnl_short": pnl_short}


def perf_stats(r: pd.Series, D: int, turnover: pd.Series | None = None,
               rf: pd.Series | None = None) -> dict:
    r = r.dropna()
    eq = (1 + r).cumprod()
    yrs = len(r) / D
    dd = eq / eq.cummax() - 1
    out = {
        "start": r.index[0].date(), "end": r.index[-1].date(), "years": round(yrs, 1),
        "CAGR": eq.iloc[-1] ** (1 / yrs) - 1 if yrs > 0 else np.nan,
        "ann_vol": r.std() * math.sqrt(D),
        "sharpe (no rf)": ann_sr(r, D),
        "max_drawdown": dd.min(),
        "sharpe (excess of cash)": ann_sr(r - rf.reindex(r.index).fillna(0.0), D) if rf is not None else np.nan,
    }
    if turnover is not None:
        out["turnover_x_capital_per_year"] = turnover.sum() / yrs
        out["avg_gross_exposure"] = np.nan
    return out


# =============================================================================
# Main
# =============================================================================
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("config")
    ap.add_argument("--input")
    ap.add_argument("--output")
    ap.add_argument("--chart")
    a = ap.parse_args()

    cfg_path = Path(a.config).resolve()
    spec = json.loads(cfg_path.read_text(encoding="utf-8"))
    cfg = spec["config"]
    ctx = Ctx(cfg)
    D = ctx.D
    base = cfg_path.parent
    xlsx = Path(a.input) if a.input else base / cfg["input"]["excel_path"]
    out_xlsx = Path(a.output) if a.output else base / cfg["output"]["excel_path"]
    chart = Path(a.chart) if a.chart else base / cfg["output"]["chart_path"]

    # ---- Stage 1
    print(f"[1] Loading {xlsx.name}")
    ret, close, meta, issues, cash_ret = load_data(cfg, xlsx)
    dc = cfg["data_checks"]
    keep, dups = check_duplicates(ret, dc["duplicate_corr_threshold"], dc["duplicate_min_overlap_days"])
    issues += dups
    ret, close, meta = ret[keep], close[keep], meta.loc[keep]
    insts = list(ret.columns)
    live = live_mask(ret)
    r0 = ret.fillna(0.0).where(live)
    tr_index = (1 + r0.fillna(0.0)).cumprod().where(live)
    vol = daily_vol(ret, cfg["volatility"], live, D)
    z = (ret / vol.shift(1)).abs()
    for c in insts:
        n_sp = int((z[c] > dc["spike_sigma"]).sum())
        if n_sp:
            dates = ", ".join(str(d.date()) for d in z.index[z[c] > dc["spike_sigma"]][:5])
            issues.append((c, "spike", f"{n_sp} day(s) > {dc['spike_sigma']} sigma: {dates}"))
    cost = meta["cost_bps_one_way"].astype(float)
    print(f"    {len(insts)} ETFs, {ret.index[0].date()} to {ret.index[-1].date()}")

    # ---- Stage 2
    print("[2] Signals")
    fc_cfg = cfg["forecast"]
    fcs, rule_g, rule_n = {}, {}, {}
    fit_tv = cfg["fitting"]["fitting_vol_target_annual"] / ctx.sqrtD
    for s in cfg["strategies"]:
        if s["type"] not in SIGNALS:
            raise ValueError(f"Unknown strategy type {s['type']}; available: {sorted(SIGNALS)}")
        raw = SIGNALS[s["type"]](tr_index, vol, s)
        fcs[s["name"]] = scale_forecast(raw, fc_cfg).where(live)
        rule_g[s["name"]], rule_n[s["name"]] = position_returns(
            fcs[s["name"]], vol, r0, cost / 1e4, fit_tv)
    rules = list(fcs)

    # ---- Fit dates
    fit = cfg["fitting"]
    first_date = ret.index[0]
    last_date = ret.index[-1]
    first_year = (first_date + pd.DateOffset(years=fit["first_fit_min_years"])).year
    year_ends = []
    for y in range(first_year, last_date.year):
        d = ret.index[ret.index.year == y]
        if len(d):
            year_ends.append(d[-1])
    fit_dates = year_ends + ([last_date] if not year_ends or year_ends[-1] != last_date else [])
    if len(year_ends) < 1:
        raise SystemExit("Not enough history: need at least first_fit_min_years + 1 calendar year.")

    # ---- Stages 3-5 per fit date
    print(f"[3-5] Annual fits: {len(fit_dates)} ({fit_dates[0].date()} ... {fit_dates[-1].date()})")
    ic = cfg["instrument_weights"]
    methods = list(dict.fromkeys([ic["method"]] + ic.get("compare_methods", [])))
    fits = {}
    for fd in fit_dates:
        start = fd - pd.DateOffset(years=fit["max_window_years"])
        win = ret.index[(ret.index > start) & (ret.index <= fd)]
        hist_years = ret.loc[win].notna().sum() / D
        cand = [i for i in insts if hist_years[i] * D >= 20]
        fw = fit_forecast_weights(ctx, win, fcs, rule_g, rule_n, meta, cand)

        # Stage 4: fitting P&L with THIS fit's forecast weights over the window
        sub_g, sub_n, status = {}, {}, {}
        for i in insts:
            lv = ret[i].loc[:fd].last_valid_index()
            if lv is None:
                status[i] = "no data yet"
                continue
            stale = np.busday_count(lv.date(), fd.date()) > dc["stale_days"]
            if stale:
                status[i] = f"stale (last data {lv.date()})"
                continue
            if hist_years[i] < fit["min_years_instrument"]:
                status[i] = f"short history ({hist_years[i]:.1f}y)"
                continue
            if i not in fw or fw[i][0].sum() == 0:
                status[i] = "no strategy passes cost filter"
                continue
            comb = combine({k: v.loc[win] for k, v in fcs.items()}, fw[i][0], fw[i][1], i,
                           fc_cfg["cap"], fc_cfg["floor"])
            g, n = position_returns(comb.to_frame(i), vol.loc[win, [i]], r0.loc[win, [i]],
                                    cost[[i]] / 1e4, fit_tv)
            sub_g[i], sub_n[i] = g[i], n[i]
            status[i] = "eligible"
        fw = {i: v for i, v in fw.items() if status.get(i) == "eligible"}
        iw = {}
        groups = pd.Series(dtype=str)
        if sub_g:
            SG, SN = pd.DataFrame(sub_g), pd.DataFrame(sub_n)
            for m in methods:
                w, idm, groups = fit_instrument_weights(ctx, SG, SN, meta, m)
                iw[m] = (w, idm)
        else:
            for m in methods:
                iw[m] = (pd.Series(dtype=float), 1.0)
        fits[fd] = {"fw": fw, "iw": iw, "status": status, "groups": groups}

    # ---- Stages 6-7: out-of-sample backtest
    print("[6-7] Out-of-sample backtest")
    periods = []
    for k, fd in enumerate(year_ends):
        start = fd + pd.Timedelta(days=1)
        end = year_ends[k + 1] if k + 1 < len(year_ends) else last_date
        periods.append((start, end, fits[fd]))
    bt = {m: run_backtest(ctx, periods, fcs, vol, r0, ret, cost, m, cash_ret) for m in methods}

    oos_idx = bt[methods[0]]["ret_net"].index
    r_oos = ret.loc[oos_idx]
    ew = r_oos.mean(axis=1)
    iv_w = (1 / vol.shift(1)).loc[oos_idx].where(r_oos.notna())
    iv_w = iv_w.div(iv_w.sum(axis=1), axis=0)
    inv_vol = (iv_w * r_oos).sum(axis=1)

    stats = {}
    for m in methods:
        s = perf_stats(bt[m]["ret_net"], D, bt[m]["turnover"], cash_ret)
        s["avg_gross_exposure"] = bt[m]["pos"].abs().sum(axis=1).mean()
        s["avg_net_exposure"] = bt[m]["pos"].sum(axis=1).mean()
        stats[f"Carver ({m}) net"] = s
        stats[f"Carver ({m}) gross"] = perf_stats(bt[m]["ret_gross"], D, rf=cash_ret)
    stats["Benchmark: equal-weight buy & hold"] = perf_stats(ew, D, rf=cash_ret)
    stats["Benchmark: inverse-vol buy & hold"] = perf_stats(inv_vol, D, rf=cash_ret)
    stats_df = pd.DataFrame(stats).T

    # ---- Output tables
    rows_fw, rows_fdm, rows_iw, rows_status = [], [], [], []
    for fd, f in fits.items():
        label = "LIVE (next year)" if fd == fit_dates[-1] and fd not in year_ends else f"applies {fd.year + 1}"
        for i, (w, fdm, c) in f["fw"].items():
            for r in rules:
                rows_fw.append({"fit_date": fd.date(), "use": label, "instrument": i, "strategy": r,
                                "weight": w[r], "rule_sr_cost": c[r]})
            rows_fdm.append({"fit_date": fd.date(), "use": label, "instrument": i, "FDM": fdm})
        for i in insts:
            row = {"fit_date": fd.date(), "use": label, "instrument": i,
                   "asset_class": meta.loc[i, "asset_class"],
                   "group": f["groups"].get(i, "") if len(f["groups"]) else "",
                   "status": f["status"].get(i, "")}
            for m in methods:
                row[f"weight_{m}"] = f["iw"][m][0].get(i, 0.0)
            rows_iw.append(row)
    fw_df = pd.DataFrame(rows_fw)
    fw_wide = fw_df.pivot_table(index=["fit_date", "use", "instrument"], columns="strategy",
                                values="weight").reset_index() if len(fw_df) else fw_df
    iw_df = pd.DataFrame(rows_iw)
    idm_df = pd.DataFrame([{"fit_date": fd.date(), **{f"IDM_{m}": f["iw"][m][1] for m in methods}}
                           for fd, f in fits.items()])

    main_m = methods[0]
    H = bt[main_m]["pos"].iloc[-1]
    last_close = close.ffill().iloc[-1]
    cap = cfg["portfolio"]["capital"]
    latest = pd.DataFrame({
        "asset_class": meta["asset_class"],
        "combined_forecast": bt[main_m]["comb"].iloc[-1],
        "instrument_weight": bt[main_m]["W"].iloc[-1],
        "ann_vol": vol.iloc[-1] * ctx.sqrtD,
        "target_weight_of_capital": bt[main_m]["target"].iloc[-1],
        "buffered_weight_of_capital": H,
        "notional": H * cap,
        "close": last_close,
        "shares": np.trunc(H * cap / last_close),
    })
    latest.index.name = "instrument"
    latest.loc["CASH", "buffered_weight_of_capital"] = 1 - H.sum()
    latest.loc["CASH", "notional"] = (1 - H.sum()) * cap

    diag = pd.DataFrame(issues, columns=["instrument", "check", "detail"])
    if diag.empty:
        diag = pd.DataFrame([{"instrument": "-", "check": "all", "detail": "No issues found"}])

    daily = pd.DataFrame({f"Carver_{m}_net": bt[m]["ret_net"] for m in methods})
    daily["EqualWeight_BH"] = ew
    daily["InverseVol_BH"] = inv_vol
    daily["long_pnl_" + main_m] = bt[main_m]["pnl_long"]
    daily["short_pnl_" + main_m] = bt[main_m]["pnl_short"]
    daily["net_exposure_" + main_m] = bt[main_m]["pos"].sum(axis=1)
    daily["gross_exposure_" + main_m] = bt[main_m]["pos"].abs().sum(axis=1)
    daily.index.name = "Date"

    readme = pd.DataFrame({"item": [
        "Config", "Input", "Run date range", "Main method", "Long-only",
        "Weights timing", "Sharpe", "Position drift",
    ], "detail": [
        cfg_path.name, xlsx.name, f"{ret.index[0].date()} to {ret.index[-1].date()}", main_m,
        "Forecasts floored at 0; negative signal = cash" if fc_cfg.get("floor") is not None else "No: shorts allowed (forecast floor = null)",
        "Weights fitted at each year end are used only for the following year (out-of-sample)",
        "'no rf' = on total returns; 'excess of cash' = net of the cash ETF's return (blank if no cash ETF)",
        "Backtest holds target notional weights (no intra-band drift from price moves)",
    ]})

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as xw:
        readme.to_excel(xw, sheet_name="README", index=False)
        stats_df.to_excel(xw, sheet_name="backtest_stats")
        latest.to_excel(xw, sheet_name="latest_positions")
        iw_df.to_excel(xw, sheet_name="instrument_weights", index=False)
        idm_df.to_excel(xw, sheet_name="IDM", index=False)
        fw_wide.to_excel(xw, sheet_name="forecast_weights", index=False)
        pd.DataFrame(rows_fdm).to_excel(xw, sheet_name="FDM", index=False)
        fw_df.to_excel(xw, sheet_name="rule_costs_long", index=False)
        diag.to_excel(xw, sheet_name="diagnostics", index=False)
        daily.to_excel(xw, sheet_name="daily_returns")
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 60)
            ws.freeze_panes = "B2"

    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        fig, ax = plt.subplots(figsize=(10, 5.5))
        for col in daily.columns[:-1]:
            ax.plot((1 + daily[col].fillna(0)).cumprod(), label=col, lw=1.4)
        ax.set_yscale("log")
        ax.set_title("Out-of-sample growth of 1 (net of costs, log scale)")
        ax.grid(alpha=0.3)
        ax.legend(frameon=False)
        fig.tight_layout()
        fig.savefig(chart, dpi=140)
    except Exception as e:  # chart is optional
        print(f"    chart skipped: {e}")

    print(f"    Output: {out_xlsx.name}")
    pd.set_option("display.width", 160)
    print(stats_df[["CAGR", "ann_vol", "sharpe (no rf)", "max_drawdown"]].astype(float).round(3))


if __name__ == "__main__":
    main()
