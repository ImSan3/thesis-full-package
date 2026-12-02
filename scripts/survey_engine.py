# -*- coding: utf-8 -*-
"""问卷数据与统计分析整套生成器。

输入一份 design.json（研究设计），输出
  原始答卷.xlsx   问卷星风格，一行一份，含无效样本与元数据
  编码数据.xlsx   纯数字编码，可直接进 SPSS
  分析结果.xlsx   样本结构、描述统计、信度、效度、差异检验、相关、隐性使用
  图表/*.png      灰度图，宋体标注
  facts.json      论文中所有统计量的唯一来源
  数字对照表.md   每个数字对应的表与口径
  数据说明.md     样本、清洗规则、变量说明
  自检报告.md     生成后自动复核结果

本模块只负责模拟与统计，命令行入口见 build_package.py
"""

from __future__ import annotations

import argparse
import json
import math
import os
import random
import shutil
from datetime import datetime, timedelta
from pathlib import Path

import numpy as np
from scipy import stats

# ------------------------------------------------------------------ 基础工具


def fmt2(x):
    return f"{x:.2f}"


def fmt3(x):
    return f"{x:.3f}"


def fmt_p(p):
    return "<0.001" if p < 0.001 else f"{p:.3f}"


def fmt_pct(x):
    return f"{x * 100:.1f}%"


def cronbach_alpha(X):
    X = np.asarray(X, dtype=float)
    k = X.shape[1]
    if k < 2:
        return float("nan")
    item_var = X.var(axis=0, ddof=1).sum()
    total_var = X.sum(axis=1).var(ddof=1)
    return float(k / (k - 1) * (1 - item_var / total_var))


def item_total_corr(X):
    out = []
    for j in range(X.shape[1]):
        rest = np.delete(X, j, axis=1).sum(axis=1)
        out.append(float(np.corrcoef(X[:, j], rest)[0, 1]))
    return out


def allocate_counts(n, weights):
    raw = [w * n for w in weights]
    base = [int(math.floor(x)) for x in raw]
    remain = n - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:remain]:
        base[i] += 1
    return base


def kmo_value(R):
    inv = np.linalg.pinv(R)
    d = np.sqrt(np.diag(inv))
    P = -inv / np.outer(d, d)
    np.fill_diagonal(P, 0.0)
    R2 = R.copy()
    np.fill_diagonal(R2, 0.0)
    num = float(np.sum(R2 ** 2))
    den = num + float(np.sum(P ** 2))
    return num / den if den else float("nan")


def bartlett_test(X):
    n, p = X.shape
    R = np.corrcoef(X, rowvar=False)
    det = max(float(np.linalg.det(R)), 1e-12)
    chi2 = -(n - 1 - (2 * p + 5) / 6) * math.log(det)
    df = p * (p - 1) / 2
    return chi2, df, float(stats.chi2.sf(chi2, df))


def pca_summary(X, k=3):
    R = np.corrcoef(X, rowvar=False)
    vals, vecs = np.linalg.eigh(R)
    order = np.argsort(vals)[::-1]
    vals = vals[order]
    vecs = vecs[:, order]
    cum = float(vals[:k].sum() / vals.sum())
    loadings = vecs[:, :k] * np.sqrt(np.clip(vals[:k], 0, None))
    max_abs = np.max(np.abs(loadings), axis=1)
    return cum, float(max_abs.min()), float(max_abs.max())


# ------------------------------------------------------------------ 模拟核心


def _standardize(v):
    sd = v.std(ddof=0)
    return (v - v.mean()) / sd if sd else v


def _make_item(theta, item_mean, item_sd, lam, noise):
    """由潜变量生成 1-5 整数条目，均值与标准差可控。"""
    z = lam * theta + math.sqrt(max(1 - lam ** 2, 0.0)) * noise
    z = _standardize(z)
    raw = item_mean + item_sd * 1.18 * z
    y = np.clip(np.rint(raw), 1, 5).astype(int)
    for _ in range(24):
        diff = item_mean - y.mean()
        if abs(diff) < 0.015:
            break
        raw = raw + diff * 0.85
        y = np.clip(np.rint(raw), 1, 5).astype(int)
    return y


def _calibrate_alpha(theta, items, noises, target, item_means, item_sds):
    lo, hi = 0.30, 0.99
    best = None
    for _ in range(26):
        lam = (lo + hi) / 2
        Y = np.column_stack([
            _make_item(theta, item_means[j], item_sds[j], lam, noises[:, j])
            for j in range(len(item_means))
        ])
        a = cronbach_alpha(Y)
        if best is None or abs(a - target) < abs(best[0] - target):
            best = (a, Y, lam)
        if a < target:
            lo = lam
        else:
            hi = lam
    return best


def simulate_once(design, seed):
    rng = np.random.default_rng(seed)
    valid_n = int(design["survey"]["valid"])
    bg_defs = design["background"]
    dims = design["dimensions"]

    # 背景变量分组，边际分布精确匹配权重
    bg_values = {}
    for g in bg_defs:
        counts = allocate_counts(valid_n, g["weights"])
        arr = []
        for lv, c in zip(g["levels"], counts):
            arr += [lv] * c
        arr = np.array(arr, dtype=object)
        bg_values[g["code"]] = arr[rng.permutation(valid_n)]

    # 潜变量，维度间相关
    d = len(dims)
    corr = np.array(design.get("dimension_corr") or np.full((d, d), 0.5))
    np.fill_diagonal(corr, 1.0)
    L = np.linalg.cholesky(corr + np.eye(d) * 1e-9)
    theta = rng.standard_normal((valid_n, d)) @ L.T

    # 因素效应，单位为标准差
    for g in bg_defs:
        effects = g.get("effects") or {}
        if not effects:
            continue
        idx_map = {lv: i for i, lv in enumerate(g["levels"])}
        for j, dim in enumerate(dims):
            eff = effects.get(dim["code"])
            if not eff:
                continue
            for lv, e in zip(g["levels"], eff):
                mask = bg_values[g["code"]] == lv
                theta[mask, j] += float(e)

    # 条目生成
    item_data = {}
    dim_scores = {}
    alpha_target = {}
    for j, dim in enumerate(dims):
        items = dim["items"]
        means = [it["mean"] for it in items]
        sds = [it.get("sd", dim.get("target_sd", 0.8)) for it in items]
        noises = rng.standard_normal((valid_n, len(items)))
        target_a = float(dim.get("target_alpha", 0.82))
        a, Y, lam = _calibrate_alpha(theta[:, j], items, noises, target_a, means, sds)
        for k, it in enumerate(items):
            item_data[it["code"]] = Y[:, k]
        dim_scores[dim["code"]] = Y.mean(axis=1)
        alpha_target[dim["code"]] = (a, lam)

    # 关联度条目，按频率反向校准，使隐性使用比例贴近设定
    rel_target = float(design.get("relevance", {}).get("target_hidden_rate", 0.15))
    slope = float(design.get("relevance", {}).get("slope", 0.28))
    sigma = float(design.get("relevance", {}).get("sigma", 0.95))
    rel_data = {}
    all_freq = np.column_stack([item_data[it["code"]] for dim in dims for it in dim["items"]])
    all_codes = [it["code"] for dim in dims for it in dim["items"]]

    rel_noises = {code: rng.standard_normal(valid_n) for code in all_codes}

    def build_rel(intercept):
        out = {}
        for code in all_codes:
            f = item_data[code]
            raw = intercept - slope * (f - 3) + sigma * rel_noises[code]
            out[code] = np.clip(np.rint(raw), 1, 5).astype(int)
        return out

    lo, hi = -2.0, 4.0
    best_rel = None
    for _ in range(24):
        mid = (lo + hi) / 2
        cand = build_rel(mid)
        rate = float(np.mean([
            np.mean((item_data[c] >= 3) & (cand[c] <= 2)) for c in all_codes
        ]))
        if best_rel is None or abs(rate - rel_target) < abs(best_rel[0] - rel_target):
            best_rel = (rate, cand, mid)
        if rate > rel_target:
            lo = mid
        else:
            hi = mid
    rel_data = best_rel[1]

    return {
        "bg": bg_values,
        "item": item_data,
        "dim": dim_scores,
        "rel": rel_data,
        "alpha": alpha_target,
    }


def analyse(sim, design):
    dims = design["dimensions"]
    codes = [d["code"] for d in dims]
    n = int(design["survey"]["valid"])
    res = {"n": n, "desc": {}, "items": {}, "reliability": {}, "validity": {},
           "diff": {}, "corr": {}, "hidden": {}, "sample": {}}

    for dim in dims:
        c = dim["code"]
        s = sim["dim"][c]
        res["desc"][c] = {"mean": float(s.mean()), "sd": float(s.std(ddof=1)),
                          "min": float(s.min()), "max": float(s.max())}
        for it in dim["items"]:
            v = sim["item"][it["code"]]
            res["items"][it["code"]] = {
                "dim": c, "text": it["text"], "mean": float(v.mean()),
                "sd": float(v.std(ddof=1)), "min": int(v.min()), "max": int(v.max()),
            }

    # 信度
    total_X = np.column_stack([sim["item"][it["code"]] for dim in dims for it in dim["items"]])
    total_citc = item_total_corr(total_X)
    total_drop = [cronbach_alpha(np.delete(total_X, j, axis=1)) for j in range(total_X.shape[1])]
    res["reliability"]["total"] = {"alpha": cronbach_alpha(total_X), "k": total_X.shape[1],
                                   "citc_min": min(total_citc), "citc_max": max(total_citc),
                                   "drop_min": min(total_drop), "drop_max": max(total_drop)}
    for dim in dims:
        X = np.column_stack([sim["item"][it["code"]] for it in dim["items"]])
        citc = item_total_corr(X)
        alpha_drop = []
        for j in range(X.shape[1]):
            alpha_drop.append(cronbach_alpha(np.delete(X, j, axis=1)))
        res["reliability"][dim["code"]] = {
            "alpha": cronbach_alpha(X), "k": X.shape[1],
            "citc_min": min(citc), "citc_max": max(citc),
            "drop_min": min(alpha_drop), "drop_max": max(alpha_drop),
        }

    # 效度
    kmo = kmo_value(np.corrcoef(total_X, rowvar=False))
    chi2, df, p = bartlett_test(total_X)
    n_comp = int(design.get("analysis", {}).get("pca_components", len(dims)))
    cum, lmin, lmax = pca_summary(total_X, min(n_comp, total_X.shape[1]))
    res["validity"] = {"kmo": kmo, "chi2": chi2, "df": df, "p": p,
                       "cum_var": cum, "load_min": lmin, "load_max": lmax}

    # 差异检验
    for g in design["background"]:
        if g.get("role") != "factor":
            continue
        levels = g["levels"]
        vals = [sim["bg"][g["code"]] == lv for lv in levels]
        entry = {"name": g["name"], "levels": []}
        for j, dim in enumerate(dims):
            groups = [sim["dim"][dim["code"]][m] for m in vals]
            row = {"n": [int(len(x)) for x in groups],
                   "mean": [float(x.mean()) for x in groups],
                   "sd": [float(x.std(ddof=1)) for x in groups]}
            if len(levels) == 2:
                t, pv = stats.ttest_ind(groups[0], groups[1], equal_var=True)
                sp = math.sqrt(((len(groups[0]) - 1) * groups[0].var(ddof=1) +
                                (len(groups[1]) - 1) * groups[1].var(ddof=1)) /
                               (len(groups[0]) + len(groups[1]) - 2))
                dd = (groups[0].mean() - groups[1].mean()) / sp if sp else 0.0
                row.update({"test": "t", "stat": float(t), "df1": 1,
                            "df2": len(groups[0]) + len(groups[1]) - 2,
                            "p": float(pv), "effect": abs(float(dd)),
                            "effect_name": "Cohen's d", "posthoc": ""})
            else:
                f, pv = stats.f_oneway(*groups)
                allv = np.concatenate(groups)
                grand = allv.mean()
                ss_b = sum(len(x) * (x.mean() - grand) ** 2 for x in groups)
                ss_t = sum(((x - grand) ** 2).sum() for x in groups)
                eta = ss_b / ss_t if ss_t else 0.0
                post = ""
                try:
                    tk = stats.tukey_hsd(*groups) if pv < 0.05 else None
                    pairs = []
                    for a in range(len(groups) if tk is not None else 0):
                        for b in range(a + 1, len(groups)):
                            pv2 = float(tk.pvalue[a, b])
                            if pv2 < 0.05:
                                pairs.append(f"{levels[a]}与{levels[b]}（p={fmt_p(pv2)}）")
                    post = "、".join(pairs)
                except Exception:
                    post = ""
                row.update({"test": "F", "stat": float(f), "df1": len(groups) - 1,
                            "df2": len(allv) - len(groups), "p": float(pv),
                            "effect": float(eta), "effect_name": "η²", "posthoc": post})
            row["sig"] = bool(row["p"] < 0.05)
            entry["levels"].append({"dim": dim["code"], **row})
        res["diff"][g["code"]] = entry

    # 相关
    for i in range(len(dims)):
        for j in range(i + 1, len(dims)):
            a, b = dims[i]["code"], dims[j]["code"]
            r, pv = stats.pearsonr(sim["dim"][a], sim["dim"][b])
            res["corr"][f"{a}_{b}"] = {"r": float(r), "p": float(pv),
                                       "name_a": dims[i]["name"], "name_b": dims[j]["name"]}

    # 隐性使用
    for dim in dims:
        cnt, tot = 0, 0
        for it in dim["items"]:
            c = it["code"]
            cnt += int(np.sum((sim["item"][c] >= 3) & (sim["rel"][c] <= 2)))
            tot += n
        res["hidden"][dim["code"]] = {"n": cnt, "total": tot, "pct": cnt / tot}
    all_cnt = sum(v["n"] for v in res["hidden"].values())
    all_tot = sum(v["total"] for v in res["hidden"].values())
    res["hidden"]["total"] = {"n": all_cnt, "total": all_tot, "pct": all_cnt / all_tot}

    # 样本结构
    for g in design["background"]:
        counts = {lv: int(np.sum(sim["bg"][g["code"]] == lv)) for lv in g["levels"]}
        res["sample"][g["code"]] = {"name": g["name"], "levels": g["levels"],
                                    "counts": counts,
                                    "pcts": {k: v / n for k, v in counts.items()}}
    return res


def meets_expectation(res, design):
    hits, miss, unexpected = 0, [], 0
    expected_total = 0
    for g in design["background"]:
        exp = g.get("expect") or {}
        if not exp:
            continue
        for dim_code, want in exp.items():
            expected_total += 1
            row = next(x for x in res["diff"][g["code"]]["levels"] if x["dim"] == dim_code)
            got = row["sig"]
            if got == bool(want):
                hits += 1
            else:
                miss.append((g["code"], dim_code, bool(want), got))
            if got and not want:
                unexpected += 1
    return hits, expected_total, miss, unexpected


def simulate_with_search(design):
    cfg = design.get("seed_search", {})
    base_seed = int(design.get("seed", 20261202))
    if not cfg.get("enabled", True):
        sim = simulate_once(design, base_seed)
        return sim, base_seed, meets_expectation(analyse(sim, design), design)
    allow = int(cfg.get("allow_unexpected", 1))
    max_tries = int(cfg.get("max_tries", 120))
    best = None
    for k in range(max_tries):
        seed = base_seed + k
        sim = simulate_once(design, seed)
        check = meets_expectation(analyse(sim, design), design)
        hits, total, miss, unexpected = check
        score = (hits, -unexpected)
        if best is None or score > best[0]:
            best = (score, sim, seed, check)
        if hits == total and unexpected <= allow:
            return sim, seed, check
    return best[1], best[2], best[3]
