# -*- coding: utf-8 -*-
"""读取初稿模板的版式，输出可执行的排版说明。

看页面、页边距、正文与各级标题的字体字号、行距、缩进、对齐，以及现有章节标题。
生成的 md 用于对齐用户模板，json 供程序读取。

用法
  python3.12 inspect_template.py --docx 初稿模板.docx --out 模板解析.md
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.shared import Cm


def cm(v):
    return round(v.cm, 2) if v is not None else None


def run_font(run):
    rpr = run._element.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr")
    east = None
    if rpr is not None:
        rf = rpr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts")
        if rf is not None:
            east = rf.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia")
    return {"ascii": run.font.name, "east_asia": east,
            "size": run.font.size.pt if run.font.size else None,
            "bold": run.font.bold}


def para_info(p):
    pf = p.paragraph_format
    fonts = [run_font(r) for r in p.runs if r.text.strip()]
    return {
        "text": p.text.strip()[:80],
        "style": p.style.name,
        "align": str(p.alignment),
        "line_spacing": pf.line_spacing,
        "first_line_indent_cm": cm(pf.first_line_indent),
        "space_before": pf.space_before.pt if pf.space_before else None,
        "space_after": pf.space_after.pt if pf.space_after else None,
        "fonts": fonts[:2],
    }


def is_heading(p):
    s = p.style.name.lower()
    if "heading" in s or "标题" in s:
        return True
    t = p.text.strip()
    if not t or len(t) > 60:
        return False
    if re.match(r"^[一二三四五六七八九十]+、", t):
        return True
    if re.match(r"^（[一二三四五六七八九十]+）", t):
        return True
    return bool(t[0].isdigit()) and (" " in t[:4] or "." in t[:6])


def all_paragraphs(doc):
    out = [("正文", p) for p in doc.paragraphs]
    for ti, table in enumerate(doc.tables, start=1):
        for ri, row in enumerate(table.rows, start=1):
            seen = set()
            for ci, cell in enumerate(row.cells, start=1):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                for p in cell.paragraphs:
                    out.append((f"表{ti}第{ri}行第{ci}列", p))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", required=True)
    ap.add_argument("--out", default="模板解析.md")
    args = ap.parse_args()

    doc = Document(args.docx)
    sec = doc.sections[0]
    paras = all_paragraphs(doc)
    info = {
        "page": {"width_cm": cm(sec.page_width), "height_cm": cm(sec.page_height),
                 "top_cm": cm(sec.top_margin), "bottom_cm": cm(sec.bottom_margin),
                 "left_cm": cm(sec.left_margin), "right_cm": cm(sec.right_margin)},
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "styles_used": sorted({p.style.name for p in doc.paragraphs if p.text.strip()}),
        "body_samples": [(loc, para_info(p)) for loc, p in paras if p.text.strip()][:12],
        "headings": [],
    }
    for i, (loc, p) in enumerate(paras):
        if is_heading(p):
            info["headings"].append({"index": i, "loc": loc, "text": p.text.strip()[:100],
                                     "style": p.style.name})

    out = Path(args.out)
    lines = ["# 模板解析", "",
             "## 页面", "",
             f"纸张 {info['page']['width_cm']} × {info['page']['height_cm']} 厘米，"
             f"页边距 上 {info['page']['top_cm']}、下 {info['page']['bottom_cm']}、"
             f"左 {info['page']['left_cm']}、右 {info['page']['right_cm']} 厘米。", "",
             "## 正文样例", "",
             "| 文本 | 样式 | 对齐 | 行距 | 首行缩进 | 中文字体 | 字号 | 加粗 |",
             "| --- | --- | --- | --- | --- | --- | --- | --- |"]
    for loc, b in info["body_samples"]:
        f = b["fonts"][0] if b["fonts"] else {}
        lines.append(f"| {b['text'][:30]} | {b['style']} | {b['align']} | {b['line_spacing']} | "
                     f"{b['first_line_indent_cm']} | {f.get('east_asia')} | {f.get('size')} | {f.get('bold')} |")
    lines += ["", "## 章节结构", ""]
    for h in info["headings"]:
        lines.append(f"- {h['text']}（位置 {h['loc']}，样式 {h['style']}）")
    lines += ["", "## 对齐要求", "",
              "正文与标题的中文字体、字号、行距、首行缩进按上表设置。"
              "模板未规定的，中文用宋体，正文小四，行距 1.5 倍。"
              "表格统一三线表，表头不加粗，单元格居中，表题在表格上方居中。"]
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    (out.with_suffix(".json")).write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"已输出 {out} 与 {out.with_suffix('.json')}")
    print(f"段落 {info['paragraphs']}，表格 {info['tables']}，识别标题 {len(info['headings'])} 个")


if __name__ == "__main__":
    main()
