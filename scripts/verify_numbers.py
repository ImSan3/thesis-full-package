# -*- coding: utf-8 -*-
"""核对论文初稿里的统计量是否都能在 facts.json 中找到出处。

只检查小数与百分比，章节号、年份、量表锚点等整数不参与比对，减少误报。
命中规则带按位数的舍入容差，3.16 可以匹配正文里的 3.2，但不会匹配 2.8。

用法
  python3.12 verify_numbers.py --docx 初稿.docx --facts facts.json --out 数字核对报告.md
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document

DECIMAL_RE = re.compile(r"(?<![\d.])(\d+\.\d+)(%|％)?")
PERCENT_RE = re.compile(r"(?<![\d.])(\d+)(?:\.(\d+))?(%|％)")


def doc_text(path):
    doc = Document(path)
    items = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if t:
            items.append((f"段落{i}", t))
    for ti, table in enumerate(doc.tables, start=1):
        for ri, row in enumerate(table.rows, start=1):
            cells = [c.text.strip() for c in row.cells]
            t = " | ".join(cells)
            if t.strip(" |"):
                items.append((f"表{ti}第{ri}行", t))
    return items


def collect_known(facts):
    vals = set()
    pcts = set()
    for v in facts.get("text", {}).values():
        s = str(v)
        for m in DECIMAL_RE.finditer(s):
            vals.add(round(float(m.group(1)), 6))
        for m in PERCENT_RE.finditer(s):
            pcts.add(round(float(m.group(1) + ("." + m.group(2) if m.group(2) else "")), 6))
    return vals, pcts


def decimals_of(token):
    return len(token.split(".")[1]) if "." in token else 0


def match_value(token, known):
    x = float(token)
    d = decimals_of(token)
    tol = 0.5 * (10 ** -d) + 1e-9
    for k in known:
        if abs(k - x) <= tol:
            return True
    return False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", required=True)
    ap.add_argument("--facts", required=True)
    ap.add_argument("--out", default="数字核对报告.md")
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()

    facts = json.loads(Path(args.facts).read_text(encoding="utf-8"))
    known, known_pct = collect_known(facts)
    items = doc_text(args.docx)

    checked, hits, misses = 0, 0, []
    for loc, text in items:
        covered = []
        for m in DECIMAL_RE.finditer(text):
            token = m.group(1)
            is_pct = bool(m.group(2))
            covered.append((m.start(), m.end()))
            checked += 1
            pool = known_pct if is_pct else known
            if match_value(token, pool):
                hits += 1
            else:
                start = max(0, m.start() - 28)
                end = min(len(text), m.end() + 28)
                misses.append((loc, token + (m.group(2) or ""), text[start:end]))
        for m in PERCENT_RE.finditer(text):
            if m.group(2) is None and not any(a <= m.start() < b for a, b in covered):
                token = m.group(1)
                checked += 1
                if match_value(token, known_pct):
                    hits += 1
                else:
                    start = max(0, m.start() - 28)
                    end = min(len(text), m.end() + 28)
                    misses.append((loc, token + "%", text[start:end]))

    rate = hits / checked if checked else 1.0
    lines = ["# 数字核对报告", "",
             f"文件，{Path(args.docx).name}",
             f"统计量出现 {checked} 处，可追溯到 facts.json 的 {hits} 处，"
             f"未匹配 {len(misses)} 处，可追溯率 {rate*100:.1f}%。", ""]
    if misses:
        lines += ["## 未匹配的数字", "",
                  "| 位置 | 数值 | 上下文 |", "| --- | --- | --- |"]
        for loc, token, ctx in misses:
            ctx = ctx.replace("|", "｜").replace("\n", " ")
            lines.append(f"| {loc} | {token} | {ctx} |")
        lines += ["", "处理方式，回到 facts.json 或分析结果.xlsx 确认该数字的来源，"
                      "找不到来源就改写为可追溯的数值，不要保留手算结果。"]
    else:
        lines += ["所有小数与百分比均能在 facts.json 中找到对应值。", ""]
    Path(args.out).write_text("\n".join(lines) + "\n", encoding="utf-8")

    print(f"检查 {checked} 处，命中 {hits} 处，未匹配 {len(misses)} 处，可追溯率 {rate*100:.1f}%")
    if misses:
        for loc, token, ctx in misses[:15]:
            print(f"  [{loc}] {token}  …{ctx}…")
    if args.strict and misses:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
