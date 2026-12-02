# -*- coding: utf-8 -*-
"""独立复核已生成的整套文件，从编码数据重新计算并比对 facts.json。

与生成过程分离，避免"自己算完自己签字"。任何一项不通过都会在报告中标出。

用法
  python3.12 check_package.py --dir 输出目录 --design design.json
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import numpy as np
from openpyxl import load_workbook

REQUIRED = ["原始答卷.xlsx", "编码数据.xlsx", "分析结果.xlsx",
            "facts.json", "数字对照表.md", "数据说明.md"]


def alpha(X):
    X = np.asarray(X, dtype=float)
    k = X.shape[1]
    return float(k / (k - 1) * (1 - X.var(axis=0, ddof=1).sum() / X.sum(axis=1).var(ddof=1)))


def read_sheet(path, sheet=None):
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True)
    ap.add_argument("--design", required=True)
    args = ap.parse_args()

    root = Path(args.dir)
    design = json.loads(Path(args.design).read_text(encoding="utf-8"))
    facts = json.loads((root / "facts.json").read_text(encoding="utf-8"))
    dims = design["dimensions"]

    checks = []

    def add(name, ok, note=""):
        checks.append((name, bool(ok), note))

    for f in REQUIRED:
        add(f"文件存在 {f}", (root / f).exists())

    raw = read_sheet(root / "原始答卷.xlsx")
    raw_rows = len(raw) - 2
    add("原始答卷记录数等于发放量", raw_rows == facts["sample"]["issued"],
        f"{raw_rows} 条")

    coded = read_sheet(root / "编码数据.xlsx")
    header = [str(x) for x in coded[0]]
    body = [r for r in coded[1:] if any(v is not None for v in r)]
    add("编码数据行数等于有效样本", len(body) == facts["sample"]["valid"], f"{len(body)} 行")

    idx = {h: i for i, h in enumerate(header)}
    ok_cols = all(it["code"] in idx for d in dims for it in d["items"])
    add("编码数据包含全部条目列", ok_cols)

    if ok_cols:
        X = np.array([[row[idx[it["code"]]] for d in dims for it in d["items"]]
                      for row in body], dtype=float)
        for d in dims:
            cols = [idx[it["code"]] for it in d["items"]]
            sub = np.array([[row[c] for c in cols] for row in body], dtype=float)
            a = alpha(sub)
            fa = facts["reliability"][d["code"]]["alpha"]
            add(f"{d['code']} 维度信度可复算", abs(a - fa) < 0.002,
                f"复算 {a:.3f}，记录 {fa:.3f}")
            m = sub.mean()
            fm = facts["desc"][d["code"]]["mean"]
            add(f"{d['code']} 维度均值可复算", abs(m - fm) < 0.002,
                f"复算 {m:.2f}，记录 {fm:.2f}")
        total_a = alpha(X)
        add("总量表信度可复算", abs(total_a - facts["reliability"]["total"]["alpha"]) < 0.002,
            f"复算 {total_a:.3f}")

    bad_sum = []
    for g in design["background"]:
        pcts = [v["pct"] for v in facts["background"][g["code"]]["levels"]]
        if abs(sum(pcts) - 1) > 0.003:
            bad_sum.append(g["code"])
    add("各背景变量百分比合计为 1", not bad_sum, "、".join(bad_sum) or "全部通过")

    add("有效与无效之和等于发放",
        facts["sample"]["valid"] + facts["sample"]["invalid"] == facts["sample"]["issued"],
        f"{facts['sample']['valid']}+{facts['sample']['invalid']}={facts['sample']['issued']}")

    add("信度均达到 0.70",
        all(facts["reliability"][d["code"]]["alpha"] >= 0.70 for d in dims))
    add("KMO 达到 0.60", facts["validity"]["kmo"] >= 0.60, f"{facts['validity']['kmo']:.3f}")
    add("Bartlett 检验显著", facts["validity"]["p"] < 0.05)

    exp = facts["meta"].get("expectation", {})
    add("预设显著关系全部命中", exp.get("hits") == exp.get("total"),
        f"{exp.get('hits')}/{exp.get('total')}")

    wb = load_workbook(root / "分析结果.xlsx", read_only=True)
    need = {"说明", "样本结构", "描述统计", "信度", "效度", "差异检验", "相关分析", "隐性使用", "数字对照"}
    add("分析结果包含全部工作表", need.issubset(set(wb.sheetnames)),
        "、".join(wb.sheetnames))
    wb.close()

    passed = sum(1 for _, ok, _ in checks if ok)
    lines = ["# 复核报告", "",
             f"检查 {len(checks)} 项，通过 {passed} 项。", "",
             "| 检查项 | 结果 | 说明 |", "| --- | --- | --- |"]
    for name, ok, note in checks:
        lines.append(f"| {name} | {'通过' if ok else '未通过'} | {note} |")
    (root / "复核报告.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    print(f"复核 {len(checks)} 项，通过 {passed} 项")
    for name, ok, note in checks:
        if not ok:
            print(f"  未通过，{name}，{note}")
    if passed != len(checks):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
