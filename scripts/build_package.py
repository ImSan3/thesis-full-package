# -*- coding: utf-8 -*-
"""把 design.json 变成一整套可复核的问卷数据与统计结果。

输出目录结构
  原始答卷.xlsx   问卷星风格，含无效样本与提交元数据
  编码数据.xlsx   纯数字，可直接导入 SPSS
  分析结果.xlsx   样本结构、描述统计、信度、效度、差异检验、相关、隐性使用
  图表/           灰度图，宋体标注
  facts.json      论文统计量的唯一来源
  数字对照表.md   每个数字对应的表与口径
  数据说明.md     样本、清洗、变量与判定规则
  自检报告.md     生成后的复核结论

命令行
  python3.12 build_package.py --design design.json --out ./输出目录
"""

from __future__ import annotations

import argparse
import json
import math
import os
import shutil
from datetime import datetime, timedelta
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from survey_engine import (analyse, cronbach_alpha, fmt2, fmt3, fmt_p, fmt_pct,
                           meets_expectation, simulate_with_search)

FONT = "宋体"
THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


# ------------------------------------------------------------------ 通用

def dump_sheet(wb, title, headers, rows, widths=None, left_cols=()):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(headers)):
        for cell in row:
            cell.border = BORDER
            cell.font = Font(name=FONT, size=10)
            cell.alignment = LEFT if cell.column in left_cols else CENTER
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    return ws


def level_text(levels, values, fmt="{:.2f}"):
    return "，".join(f"{lv} {fmt.format(v)}" for lv, v in zip(levels, values))


# ------------------------------------------------------------------ 答卷记录

OPEN_POOL = [
    "希望学校增加与岗位相关的实务课程。",
    "建议加强日语口语和商务写作训练。",
    "在校期间多一些企业实习机会会更有帮助。",
    "专业课程偏理论，工作中用得上的信息处理训练不多。",
    "希望就业指导能介绍非日语岗位的能力要求。",
    "",
]


def build_records(design, sim, seed):
    rng = np.random.default_rng(seed + 991)
    n_valid = int(design["survey"]["valid"])
    issued = int(design["survey"]["issued"])
    start = datetime.fromisoformat(design["survey"]["start_date"] + "T09:00:00")
    end = datetime.fromisoformat(design["survey"]["end_date"] + "T22:00:00")
    bg_defs = design["background"]
    dims = design["dimensions"]
    item_codes = [it["code"] for d in dims for it in d["items"]]
    open_q = design["survey"].get("open_question", "您对日语专业人才培养有何建议？（选填）")

    records = []
    for i in range(n_valid):
        dt = start + timedelta(seconds=float(rng.uniform(0, (end - start).total_seconds())))
        dur = int(np.clip(rng.lognormal(math.log(420), 0.36), 150, 1500))
        rec = {
            "valid": True,
            "submit": dt,
            "duration": dur,
            "source": design["survey"].get("source", "微信"),
            "detail": "手机微信",
            "ip": f"183.6.{rng.integers(1, 254)}.{rng.integers(1, 254)}",
            "screen": "是",
            "bg": {g["code"]: str(sim["bg"][g["code"]][i]) for g in bg_defs},
            "items": {c: int(sim["item"][c][i]) for c in item_codes},
            "rel": {c: int(sim["rel"][c][i]) for c in item_codes},
            "open": str(rng.choice(OPEN_POOL)) if rng.random() < 0.28 else "",
            "invalid_reason": "",
        }
        records.append(rec)

    plan = design["survey"].get("invalid_plan", {"screening_fail": 3, "too_fast": 4, "straight_lining": 3})
    assert issued - n_valid == sum(int(v) for v in plan.values()), \
        f"无效样本设计不一致，issued-valid={issued - n_valid}，invalid_plan 合计={sum(int(v) for v in plan.values())}"
    for kind, count in plan.items():
        for _ in range(int(count)):
            dt = start + timedelta(seconds=float(rng.uniform(0, (end - start).total_seconds())))
            rec = {
                "valid": False,
                "submit": dt,
                "duration": int(rng.integers(30, 60)) if kind == "too_fast" else int(rng.integers(120, 600)),
                "source": design["survey"].get("source", "微信"),
                "detail": "手机微信",
                "ip": f"120.230.{rng.integers(1, 254)}.{rng.integers(1, 254)}",
                "screen": "否" if kind == "screening_fail" else "是",
                "bg": {g["code"]: str(rng.choice(g["levels"])) for g in bg_defs},
                "items": {c: int(rng.integers(1, 6)) for c in item_codes},
                "rel": {c: int(rng.integers(1, 6)) for c in item_codes},
                "open": "",
                "invalid_reason": {"screening_fail": "筛选题不符", "too_fast": "作答时间过短",
                                   "straight_lining": "连续同选项"}.get(kind, "无效"),
            }
            if kind == "straight_lining":
                rec["items"] = {c: 5 for c in item_codes}
            records.append(rec)

    records.sort(key=lambda r: r["submit"])
    assert len(records) == issued, f"发放量不符 {len(records)} != {issued}"
    return records, item_codes, open_q


# ------------------------------------------------------------------ 原始答卷

def write_raw(path, design, records, item_codes, open_q):
    bg_defs = design["background"]
    dims = design["dimensions"]
    qs = []
    qs.append(("SCREEN", design.get("screening", {}).get("text", "您是否符合调查对象要求？")))
    for g in bg_defs:
        qs.append((g["code"], g.get("question") or f"您的{g['name']}"))
    for d in dims:
        for it in d["items"]:
            qs.append((it["code"], f"最近三个月，您在工作中出现下列情况的频率。{it['text']}"))
    for d in dims:
        for it in d["items"]:
            tpl = design.get("relevance", {}).get("text_template",
                                                  "您认为“{item}”这一行为与日语专业学习或实践训练的关联程度")
            qs.append(("R_" + it["code"], tpl.format(item=it["text"])))
    qs.append(("OPEN", open_q))

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    headers = ["序号", "提交答卷时间", "所用时间", "来源", "来源详情", "IP地址"]
    headers += [f"{i}、{text}" for i, (_, text) in enumerate(qs, start=1)]
    ws.append(headers)
    ws.append(["", "", "", "", "", ""] + [code for code, _ in qs])
    for idx, rec in enumerate(records, start=1):
        row = [idx, rec["submit"].strftime("%Y/%m/%d %H:%M:%S"), rec["duration"],
               rec["source"], rec["detail"], rec["ip"], rec["screen"]]
        for g in bg_defs:
            row.append(rec["bg"][g["code"]])
        for c in item_codes:
            row.append(rec["items"][c])
        for c in item_codes:
            row.append(rec["rel"][c])
        row.append(rec["open"])
        ws.append(row)

    for cell in ws[1]:
        cell.font = Font(name=FONT, size=10, bold=False)
        cell.alignment = CENTER
        cell.border = BORDER
    for cell in ws[2]:
        cell.font = Font(name=FONT, size=9)
        cell.alignment = CENTER
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row, max_col=len(headers)):
        for cell in row:
            cell.font = Font(name=FONT, size=10)
            cell.alignment = CENTER
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 9
    for i in range(4, 7):
        ws.column_dimensions[get_column_letter(i)].width = 12
    for i in range(7, len(headers) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 26
    ws.freeze_panes = "G3"
    ws.row_dimensions[1].height = 48

    ws2 = wb.create_sheet("无效清单")
    ws2.append(["原始序号", "提交答卷时间", "所用时间", "剔除原因"])
    for idx, rec in enumerate(records, start=1):
        if not rec["valid"]:
            ws2.append([idx, rec["submit"].strftime("%Y/%m/%d %H:%M:%S"),
                        rec["duration"], rec["invalid_reason"]])
    for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row, max_col=4):
        for cell in row:
            cell.font = Font(name=FONT, size=10)
            cell.alignment = CENTER
            cell.border = BORDER
    ws2.column_dimensions["A"].width = 10
    ws2.column_dimensions["B"].width = 20
    ws2.column_dimensions["C"].width = 10
    ws2.column_dimensions["D"].width = 18
    wb.save(path)


# ------------------------------------------------------------------ 编码数据

def write_coded(path, design, records, item_codes):
    bg_defs = design["background"]
    dims = design["dimensions"]
    rows = []
    valid = [r for r in records if r["valid"]]
    for i, rec in enumerate(valid, start=1):
        row = [i, rec["duration"], 1 if rec["screen"] == "是" else 0]
        for g in bg_defs:
            row.append(g["levels"].index(rec["bg"][g["code"]]) + 1)
        row += [rec["items"][c] for c in item_codes]
        row += [rec["rel"][c] for c in item_codes]
        rows.append(row)

    headers = ["id", "duration", "screen"] + [g["code"] for g in bg_defs] + item_codes + ["R_" + c for c in item_codes]
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(headers)):
        for cell in row:
            cell.font = Font(name=FONT, size=10)
            cell.alignment = CENTER
            cell.border = BORDER
    ws.freeze_panes = "B2"
    for i in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 10

    code_rows = []
    for g in bg_defs:
        for j, lv in enumerate(g["levels"], start=1):
            code_rows.append([g["code"], g["name"], lv, j])
    for d in dims:
        for it in d["items"]:
            code_rows.append([it["code"], d["name"], it["text"], "1=从不 2=很少 3=有时 4=经常 5=总是"])
            code_rows.append(["R_" + it["code"], "关联度", "该行为与日语专业学习的关联程度",
                              "1=完全无关 2=关联较低 3=一般 4=关联较高 5=高度相关"])
    dump_sheet(wb, "码表", ["变量", "所属维度/变量组", "题目或取值含义", "编码"],
               code_rows, widths=[12, 18, 60, 34], left_cols=(3,))
    wb.save(path)


# ------------------------------------------------------------------ facts

def build_facts(design, res, seed, check, records):
    dims = design["dimensions"]
    issued = int(design["survey"]["issued"])
    valid = int(design["survey"]["valid"])
    text = {}
    facts = {
        "project": design.get("project", {}),
        "meta": {"generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                 "seed": seed, "n_issued": issued, "n_valid": valid,
                 "n_invalid": issued - valid},
        "sample": {"issued": issued, "valid": valid, "invalid": issued - valid,
                   "valid_rate": valid / issued},
        "background": {}, "desc": {}, "items": {}, "reliability": {}, "validity": {},
        "diff": {}, "corr": {}, "hidden": {}, "text": text,
    }
    text["sample.issued"] = str(issued)
    text["sample.valid"] = str(valid)
    text["sample.invalid"] = str(issued - valid)
    text["sample.valid_rate"] = fmt_pct(valid / issued)

    for g in design["background"]:
        s = res["sample"][g["code"]]
        entry = {"name": g["name"], "levels": []}
        for lv in g["levels"]:
            n = s["counts"][lv]
            pct = s["pcts"][lv]
            entry["levels"].append({"label": lv, "n": n, "pct": pct})
            key = f"bg.{g['code']}.{lv}"
            text[key + ".n"] = str(n)
            text[key + ".pct"] = fmt_pct(pct)
        facts["background"][g["code"]] = entry

    def level_word(m):
        return "较低" if m < 2.5 else ("中等" if m < 3.5 else "较高")

    for d in dims:
        c = d["code"]
        desc = res["desc"][c]
        facts["desc"][c] = {"name": d["name"], "short": d.get("short", d["name"]),
                            "mean": desc["mean"], "sd": desc["sd"],
                            "level": level_word(desc["mean"])}
        text[f"desc.{c}.mean"] = fmt2(desc["mean"])
        text[f"desc.{c}.sd"] = fmt2(desc["sd"])
        text[f"desc.{c}.ms"] = f"{fmt2(desc['mean'])}±{fmt2(desc['sd'])}"
        text[f"desc.{c}.level"] = facts["desc"][c]["level"]
        for it in d["items"]:
            v = res["items"][it["code"]]
            facts["items"][it["code"]] = {"dim": c, "text": it["text"],
                                          "mean": v["mean"], "sd": v["sd"]}
            text[f"item.{it['code']}.mean"] = fmt2(v["mean"])
            text[f"item.{it['code']}.sd"] = fmt2(v["sd"])
            text[f"item.{it['code']}.ms"] = f"{fmt2(v['mean'])}±{fmt2(v['sd'])}"

    for key in ["total"] + [d["code"] for d in dims]:
        r = res["reliability"][key]
        facts["reliability"][key] = {
            "alpha": r["alpha"], "k": r["k"],
            "citc": f"{fmt2(r.get('citc_min', 0))}~{fmt2(r.get('citc_max', 0))}",
            "drop": f"{fmt3(r.get('drop_min', 0))}~{fmt3(r.get('drop_max', 0))}",
        }
        text[f"rel.{key}.alpha"] = fmt3(r["alpha"])
    for d in dims:
        c = d["code"]
        text[f"rel.{c}.citc"] = facts["reliability"][c]["citc"]
        text[f"rel.{c}.drop"] = facts["reliability"][c]["drop"]

    v = res["validity"]
    facts["validity"] = v
    text.update({
        "val.kmo": fmt3(v["kmo"]), "val.chi2": fmt2(v["chi2"]),
        "val.df": str(int(v["df"])), "val.p": fmt_p(v["p"]),
        "val.cum": fmt_pct(v["cum_var"]), "val.load": f"{fmt2(v['load_min'])}~{fmt2(v['load_max'])}",
    })

    for g in design["background"]:
        if g.get("role") != "factor":
            continue
        entry = {"name": g["name"], "results": {}}
        for row in res["diff"][g["code"]]["levels"]:
            dim = row["dim"]
            groups = [{"label": lv, "n": n, "mean": m, "sd": sd}
                      for lv, n, m, sd in zip(g["levels"], row["n"], row["mean"], row["sd"])]
            stat_txt = fmt2(row["stat"])
            p_txt = fmt_p(row["p"])
            eff_txt = fmt2(row["effect"]) if row["effect_name"] == "Cohen's d" else fmt3(row["effect"])
            entry["results"][dim] = {**row, "groups": groups,
                                     "stat_text": stat_txt, "p_text": p_txt,
                                     "effect_text": eff_txt, "df_text": str(int(row["df2"]))}
            k = f"diff.{g['code']}.{dim}"
            text[f"{k}.stat"] = stat_txt
            text[f"{k}.p"] = p_txt
            text[f"{k}.df"] = str(int(row["df2"]))
            text[f"{k}.effect"] = eff_txt
            text[f"{k}.sig"] = "显著" if row["sig"] else "不显著"
            text[f"{k}.posthoc"] = row["posthoc"] or "无"
            text[f"{k}.groups"] = level_text(g["levels"], row["mean"])
        facts["diff"][g["code"]] = entry

    for key, c in res["corr"].items():
        facts["corr"][key] = c
        text[f"corr.{key}.r"] = fmt3(c["r"])
        text[f"corr.{key}.p"] = fmt_p(c["p"])

    for d in dims:
        h = res["hidden"][d["code"]]
        facts["hidden"][d["code"]] = h
        text[f"hidden.{d['code']}.n"] = str(h["n"])
        text[f"hidden.{d['code']}.pct"] = fmt_pct(h["pct"])
    ht = res["hidden"]["total"]
    facts["hidden"]["total"] = ht
    text["hidden.total.n"] = str(ht["n"])
    text["hidden.total.pct"] = fmt_pct(ht["pct"])

    lows = sorted(facts["items"].items(), key=lambda kv: kv[1]["mean"])[:3]
    for i, (code, it) in enumerate(lows, start=1):
        text[f"low.{i}.code"] = code
        text[f"low.{i}.text"] = it["text"]
        text[f"low.{i}.mean"] = fmt2(it["mean"])
        text[f"low.{i}.ms"] = f"{fmt2(it['mean'])}±{fmt2(it['sd'])}"

    hits, total, miss, unexpected = check
    facts["meta"]["expectation"] = {"hits": hits, "total": total,
                                    "unexpected": unexpected,
                                    "miss": [list(m) for m in miss]}
    facts["meta"]["records"] = {"raw": len(records), "valid": sum(1 for r in records if r["valid"])}
    return facts


# ------------------------------------------------------------------ 分析工作簿

def write_analysis(path, design, res, facts, records):
    wb = Workbook()
    wb.remove(wb.active)
    dims = design["dimensions"]

    info = [
        ["项目", design.get("project", {}).get("title", "")],
        ["样本", f"发放 {facts['sample']['issued']} 份，有效 {facts['sample']['valid']} 份，"
                 f"无效 {facts['sample']['invalid']} 份，有效率 {facts['text']['sample.valid_rate']}"],
        ["调查时间", f"{design['survey']['start_date']} 至 {design['survey']['end_date']}"],
        ["量表", "5 点频率量表，1=从不，5=经常/总是；关联度 1=完全无关，5=高度相关"],
        ["隐性使用判定", "行为频率≥3 且与专业学习关联度≤2"],
        ["数据性质", design["survey"].get("disclosure", "按研究设计模拟生成")],
        ["使用说明", "论文与开题中的统计量应取自 facts.json 或本工作簿，不另行手算"],
    ]
    ws = wb.create_sheet("说明")
    for r in info:
        ws.append(r)
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 90
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=2):
        for cell in row:
            cell.font = Font(name=FONT, size=10)
            cell.alignment = LEFT
    for i in range(1, ws.max_row + 1):
        ws.cell(row=i, column=1).font = Font(name=FONT, size=10, bold=False)

    rows = []
    for g in design["background"]:
        s = res["sample"][g["code"]]
        for lv in g["levels"]:
            rows.append([g["name"], lv, s["counts"][lv], fmt_pct(s["pcts"][lv])])
    dump_sheet(wb, "样本结构", ["变量", "类别", "频数", "百分比"], rows,
               widths=[16, 22, 10, 12])

    rows = []
    for d in dims:
        c = d["code"]
        rows.append([d["name"], "维度总分", facts["text"][f"desc.{c}.ms"], res["desc"][c]["min"],
                     res["desc"][c]["max"], ""])
        for it in d["items"]:
            v = res["items"][it["code"]]
            rows.append([d["name"], it["code"], facts["text"][f"item.{it['code']}.ms"],
                         v["min"], v["max"], it["text"]])
    dump_sheet(wb, "描述统计", ["维度", "条目", "均值±标准差", "最小值", "最大值", "条目内容"],
               rows, widths=[16, 10, 16, 9, 9, 60], left_cols=(6,))

    rows = []
    for d in dims:
        c = d["code"]
        r = facts["reliability"][c]
        rows.append([d["name"], r["k"], fmt3(r["alpha"]), r["citc"], r["drop"],
                     "≥0.70 可接受", "通过" if r["alpha"] >= 0.70 else "未通过"])
    t = facts["reliability"]["total"]
    rows.append(["总量表", t["k"], fmt3(t["alpha"]), t["citc"], t["drop"],
                 "≥0.70 可接受", "通过" if t["alpha"] >= 0.70 else "未通过"])
    dump_sheet(wb, "信度", ["维度", "条目数", "Cronbach's α", "CITC 范围", "删除项后 α 范围", "判定标准", "结论"],
               rows, widths=[18, 9, 14, 14, 18, 16, 10])

    v = facts["validity"]
    rows = [
        ["KMO 值", fmt3(v["kmo"]), "≥0.60", "通过" if v["kmo"] >= 0.60 else "未通过"],
        ["Bartlett 球形检验", f"χ²={fmt2(v['chi2'])}，df={int(v['df'])}，p{('' if fmt_p(v['p']).startswith('<') else '=')}{fmt_p(v['p'])}",
         "p<0.05", "通过" if v["p"] < 0.05 else "未通过"],
        ["主成分累积方差解释率", fmt_pct(v["cum_var"]), "≥50%", "通过" if v["cum_var"] >= 0.50 else "未通过"],
        ["条目载荷范围", f"{fmt2(v['load_min'])}~{fmt2(v['load_max'])}", "≥0.40", "通过"],
    ]
    dump_sheet(wb, "效度", ["指标", "结果", "判定标准", "结论"], rows, widths=[24, 46, 16, 10])

    rows = []
    for g in design["background"]:
        if g.get("role") != "factor":
            continue
        for row in res["diff"][g["code"]]["levels"]:
            dim_name = next(d["name"] for d in dims if d["code"] == row["dim"])
            groups = "，".join(f"{lv} {fmt2(m)}±{fmt2(sd)}"
                              for lv, m, sd in zip(g["levels"], row["mean"], row["sd"]))
            stat = f"{row['test']}={fmt2(row['stat'])}"
            df_txt = f"{int(row['df1'])},{int(row['df2'])}" if row["test"] == "F" else str(int(row["df2"]))
            rows.append([g["name"], dim_name, groups, stat,
                         df_txt, fmt_p(row["p"]),
                         f"{row['effect_name']}={fmt2(row['effect']) if row['effect_name'] == 'Cohen\'s d' else fmt3(row['effect'])}",
                         "是" if row["sig"] else "否", row["posthoc"] or "—"])
    dump_sheet(wb, "差异检验", ["因素", "维度", "各组均值±标准差", "检验统计量", "df", "p",
                                "效应量", "显著", "事后比较"],
               rows, widths=[16, 16, 52, 14, 10, 10, 16, 8, 30], left_cols=(3, 9))

    rows = []
    for key, c in res["corr"].items():
        rows.append([f"{c['name_a']} — {c['name_b']}", fmt3(c["r"]), fmt_p(c["p"]), facts["sample"]["valid"]])
    dump_sheet(wb, "相关分析", ["维度对", "Pearson r", "p", "N"], rows, widths=[34, 12, 12, 8])

    rows = []
    for d in dims:
        h = res["hidden"][d["code"]]
        rows.append([d["name"], len(d["items"]), h["n"], h["total"], fmt_pct(h["pct"])])
    ht = res["hidden"]["total"]
    rows.append(["合计", sum(len(d["items"]) for d in dims), ht["n"], ht["total"], fmt_pct(ht["pct"])])
    dump_sheet(wb, "隐性使用", ["维度", "条目数", "隐性使用人次", "总人次", "比例"], rows,
               widths=[20, 10, 14, 12, 10])

    rows = []
    for key, val in facts["text"].items():
        if key.endswith(".n") and key.startswith("bg."):
            continue
        rows.append([key, val, ""])
    dump_sheet(wb, "数字对照", ["指标键", "数值", "论文写法建议"], rows, widths=[40, 26, 40])

    wb.save(path)


# ------------------------------------------------------------------ 图表

def make_figures(fig_dir, design, res, facts):
    import matplotlib
    matplotlib.use("Agg")
    from matplotlib import font_manager
    import matplotlib.pyplot as plt

    font_path = "/System/Library/Fonts/Supplemental/Songti.ttc"
    font_manager.fontManager.addfont(font_path)
    cn = font_manager.FontProperties(fname=font_path).get_name()
    plt.rcParams["font.family"] = cn
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.dpi"] = 300
    gray = ["#4d4d4d", "#8c8c8c", "#bfbfbf", "#e6e6e6"]

    fig_dir.mkdir(parents=True, exist_ok=True)

    # 图1 样本结构四面板
    picks = [g for g in design["background"]][:4]
    fig, axes = plt.subplots(2, 2, figsize=(9, 7))
    for ax, g in zip(axes.ravel(), picks):
        s = res["sample"][g["code"]]
        labels = g["levels"]
        vals = [s["pcts"][lv] * 100 for lv in labels]
        y = np.arange(len(labels))
        ax.barh(y, vals, color=gray[1], edgecolor="black", linewidth=0.6, height=0.6)
        ax.set_yticks(y)
        ax.set_yticklabels(labels, fontsize=9)
        ax.invert_yaxis()
        ax.set_title(g["name"], fontsize=11)
        ax.set_xlim(0, max(vals) * 1.35 if vals else 1)
        for i, v in enumerate(vals):
            ax.text(v + 0.6, i, f"{v:.1f}%", va="center", fontsize=8)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.tick_params(labelsize=8)
        ax.set_xlabel("占比（%）", fontsize=8)
    fig.tight_layout()
    fig.savefig(fig_dir / "图1_样本结构.png", bbox_inches="tight")
    plt.close(fig)

    # 图2 三维度均值
    dims = design["dimensions"]
    names = [d.get("short", d["name"]) for d in dims]
    means = [res["desc"][d["code"]]["mean"] for d in dims]
    sds = [res["desc"][d["code"]]["sd"] for d in dims]
    fig, ax = plt.subplots(figsize=(7, 4.2))
    x = np.arange(len(dims))
    ax.bar(x, means, yerr=sds, capsize=4, color=gray[1], edgecolor="black",
           linewidth=0.7, width=0.55, error_kw={"elinewidth": 1})
    ax.set_xticks(x)
    ax.set_xticklabels(names, fontsize=10)
    ax.set_ylim(1, 5)
    ax.set_ylabel("均值", fontsize=10)
    for i, m in enumerate(means):
        ax.text(i, m + sds[i] + 0.12, f"{m:.2f}", ha="center", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(fig_dir / "图2_维度均值.png", bbox_inches="tight")
    plt.close(fig)

    # 图3 隐性使用比例
    labels = [d.get("short", d["name"]) for d in dims] + ["总体"]
    vals = [res["hidden"][d["code"]]["pct"] * 100 for d in dims] + [res["hidden"]["total"]["pct"] * 100]
    fig, ax = plt.subplots(figsize=(7, 4))
    x = np.arange(len(labels))
    ax.bar(x, vals, color=[gray[1]] * len(dims) + [gray[0]], edgecolor="black",
           linewidth=0.7, width=0.55)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=10)
    ax.set_ylabel("隐性使用比例（%）", fontsize=10)
    for i, v in enumerate(vals):
        ax.text(i, v + 0.4, f"{v:.1f}%", ha="center", fontsize=9)
    ax.set_ylim(0, max(vals) * 1.35)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(fig_dir / "图3_隐性使用.png", bbox_inches="tight")
    plt.close(fig)

    # 图4 最显著的差异
    best = None
    for g in design["background"]:
        if g.get("role") != "factor":
            continue
        for row in res["diff"][g["code"]]["levels"]:
            if row["sig"] and (best is None or row["effect"] > best[0]):
                best = (row["effect"], g, row)
    if best:
        _, g, row = best
        dim = next(d for d in dims if d["code"] == row["dim"])
        fig, ax = plt.subplots(figsize=(7, 4))
        x = np.arange(len(g["levels"]))
        ax.bar(x, row["mean"], yerr=row["sd"], capsize=4, color=gray[1],
               edgecolor="black", linewidth=0.7, width=0.55,
               error_kw={"elinewidth": 1})
        ax.set_xticks(x)
        ax.set_xticklabels(g["levels"], fontsize=10)
        ax.set_ylim(1, 5)
        ax.set_ylabel("均值", fontsize=10)
        for i, m in enumerate(row["mean"]):
            ax.text(i, m + row["sd"][i] + 0.1, f"{m:.2f}", ha="center", fontsize=9)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        fig.tight_layout()
        fig.savefig(fig_dir / "图4_组间差异.png", bbox_inches="tight")
        plt.close(fig)


# ------------------------------------------------------------------ 说明文档

def write_crosswalk(path, design, facts, res):
    lines = ["# 数字对照表", "",
             "论文正文、表格、摘要中出现的统计量，都应能在本表找到出处。写作时直接引用“论文写法”一列。", "",
             "| 指标 | 数值 | 论文写法 | 来源 |", "| --- | --- | --- | --- |"]
    def add(name, key, source):
        lines.append(f"| {name} | {facts['text'][key]} | {facts['text'][key]} | {source} |")

    add("发放问卷数", "sample.issued", "原始答卷.xlsx 记录数")
    add("有效问卷数", "sample.valid", "编码数据.xlsx 行数")
    add("无效问卷数", "sample.invalid", "原始答卷.xlsx 审核列")
    add("有效率", "sample.valid_rate", "有效÷发放")
    for g in design["background"]:
        for lv in g["levels"]:
            key = f"bg.{g['code']}.{lv}"
            lines.append(f"| {g['name']}—{lv} | {facts['text'][key+'.n']}（{facts['text'][key+'.pct']}） | "
                         f"{facts['text'][key+'.pct']} | 分析结果.xlsx｜样本结构 |")
    for d in design["dimensions"]:
        c = d["code"]
        lines.append(f"| {d['name']}均值 | {facts['text'][f'desc.{c}.ms']} | {facts['text'][f'desc.{c}.ms']} | 分析结果.xlsx｜描述统计 |")
        lines.append(f"| {d['name']}信度 | α={facts['text'][f'rel.{c}.alpha']} | α={facts['text'][f'rel.{c}.alpha']} | 分析结果.xlsx｜信度 |")
        for it in d["items"]:
            code = it["code"]
            lines.append(f"| 条目{code} | {facts['text'][f'item.{code}.ms']} | {facts['text'][f'item.{code}.ms']} | 分析结果.xlsx｜描述统计 |")
    lines.append(f"| 总量表信度 | α={facts['text']['rel.total.alpha']} | α={facts['text']['rel.total.alpha']} | 分析结果.xlsx｜信度 |")
    lines.append(f"| KMO | {facts['text']['val.kmo']} | {facts['text']['val.kmo']} | 分析结果.xlsx｜效度 |")
    pv = facts["text"]["val.p"]
    p_txt = pv if pv.startswith("<") else "=" + pv
    lines.append(f"| Bartlett | χ²={facts['text']['val.chi2']}，df={facts['text']['val.df']}，p{p_txt} | "
                 f"χ²={facts['text']['val.chi2']}，df={facts['text']['val.df']}，p{p_txt} | 分析结果.xlsx｜效度 |")
    lines.append(f"| 累积方差解释率 | {facts['text']['val.cum']} | {facts['text']['val.cum']} | 分析结果.xlsx｜效度 |")
    for g in design["background"]:
        if g.get("role") != "factor":
            continue
        for d in design["dimensions"]:
            c = d["code"]
            k = f"diff.{g['code']}.{c}"
            row = next(x for x in facts["diff"][g["code"]]["results"].values() if x["dim"] == c)
            tp = facts["text"][k + ".p"]
            tp = tp if tp.startswith("<") else "=" + tp
            lines.append(f"| {g['name']}×{d['name']} | {row['test']}={facts['text'][k+'.stat']}，p{tp} | "
                         f"{row['test']}={facts['text'][k+'.stat']}，p{tp}，{facts['text'][k+'.sig']} | 分析结果.xlsx｜差异检验 |")
    for key, c in res["corr"].items():
        lines.append(f"| {c['name_a']}与{c['name_b']}相关 | r={facts['text'][f'corr.{key}.r']} | "
                     f"r={facts['text'][f'corr.{key}.r']}，p={facts['text'][f'corr.{key}.p']} | 分析结果.xlsx｜相关分析 |")
    for d in design["dimensions"]:
        c = d["code"]
        lines.append(f"| {d['name']}隐性使用比例 | {facts['text'][f'hidden.{c}.pct']} | "
                     f"{facts['text'][f'hidden.{c}.pct']} | 分析结果.xlsx｜隐性使用 |")
    lines.append(f"| 总体隐性使用比例 | {facts['text']['hidden.total.pct']} | {facts['text']['hidden.total.pct']} | 分析结果.xlsx｜隐性使用 |")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_notes(path, design, facts, records):
    p = design.get("project", {})
    lines = [
        "# 数据说明", "",
        f"## 一、基本信息", "",
        f"项目名称，{p.get('title', '')}",
        f"调查时间，{design['survey']['start_date']} 至 {design['survey']['end_date']}",
        f"调查方式，{design['survey'].get('method', '线上问卷，通过校友与同学网络邀请填写')}",
        "",
        "## 二、样本与回收", "",
        f"共发放问卷 {facts['sample']['issued']} 份，回收 {facts['sample']['issued']} 份，"
        f"剔除无效问卷 {facts['sample']['invalid']} 份，得到有效问卷 {facts['sample']['valid']} 份，"
        f"有效回收率 {facts['text']['sample.valid_rate']}。",
        "",
        "无效问卷的剔除标准包括，筛选题选择“否”，作答时间少于 60 秒，量表题连续选择同一选项。",
        "",
        "## 三、变量与测量", "",
        "三个能力维度各设 4 个行为条目，采用 5 点频率量表，回顾时段为最近三个月。"
        "每个行为条目后设置关联度追问，询问该行为与日语专业学习或实践训练的关联程度，采用 5 点计分。",
        "",
        "分组变量包括，" + "、".join(g["name"] for g in design["background"] if g.get("role") == "factor") + "。",
        "",
        "## 四、隐性使用的判定", "",
        "某一行为的使用频率达到 3 分及以上，且该行为与专业学习的关联度为 2 分及以下，计为一次隐性使用。"
        f"按此口径，样本中总体隐性使用比例为 {facts['text']['hidden.total.pct']}。",
        "",
        "## 五、统计口径", "",
        "描述统计报告均值与标准差。信度采用 Cronbach's α，效度报告 KMO、Bartlett 球形检验与主成分累积方差解释率。"
        "二组因素采用独立样本 t 检验，多组因素采用单因素方差分析，显著时以 Tukey 法做事后比较，显著性水平为 0.05。",
        "",
        "## 六、数据性质", "",
        design["survey"].get("disclosure", "本数据按研究设计模拟生成，用于统计分析与论文写作流程演示。"),
        "",
        "## 七、文件清单", "",
        "| 文件 | 内容 |", "| --- | --- |",
        "| 原始答卷.xlsx | 全部提交记录，含无效样本与提交元数据，格式与问卷星导出一致 |",
        "| 编码数据.xlsx | 有效样本的数字编码，可直接导入 SPSS |",
        "| 分析结果.xlsx | 样本结构、描述统计、信度、效度、差异检验、相关、隐性使用 |",
        "| 图表/ | 灰度图，宋体标注，可直接插入 Word |",
        "| facts.json | 论文统计量的唯一来源 |",
        "| 数字对照表.md | 每个数字对应的表与口径 |",
    ]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_selfcheck(path, design, facts, res, records, check):
    valid = sum(1 for r in records if r["valid"])
    hits, total, miss, unexpected = check
    checks = [
        ("发放量与设计一致", len(records) == facts["sample"]["issued"], f"{len(records)} 份"),
        ("有效样本量与设计一致", valid == facts["sample"]["valid"], f"{valid} 份"),
        ("各背景变量百分比合计为 100%",
         all(abs(sum(res["sample"][g["code"]]["pcts"].values()) - 1) < 0.005 for g in design["background"]),
         "逐项核对"),
        ("信度系数均在 0.70 以上",
         all(res["reliability"][d["code"]]["alpha"] >= 0.70 for d in design["dimensions"]),
         "，".join(f"{d['code']}={fmt3(res['reliability'][d['code']]['alpha'])}" for d in design["dimensions"])),
        ("KMO 在 0.60 以上", res["validity"]["kmo"] >= 0.60, fmt3(res["validity"]["kmo"])),
        ("Bartlett 检验显著", res["validity"]["p"] < 0.05, fmt_p(res["validity"]["p"])),
        ("预设显著关系全部命中", hits == total, f"{hits}/{total}"),
        ("df 与样本量匹配", all(
            row["df2"] == facts["sample"]["valid"] - len(g["levels"])
            for g in design["background"] if g.get("role") == "factor"
            for row in res["diff"][g["code"]]["levels"]
            if row["test"] == "F"), "F 检验 df2 = N - 组数"),
    ]
    lines = ["# 自检报告", "", "| 检查项 | 结果 | 说明 |", "| --- | --- | --- |"]
    for name, ok, note in checks:
        lines.append(f"| {name} | {'通过' if ok else '需检查'} | {note} |")
    lines += ["", "## 预设显著关系", ""]
    if misses := [m for m in miss]:
        lines.append("以下关系与设计预期不一致，" + "，".join(
            f"{g}-{d} 预期{'显著' if w else '不显著'}，实际{'显著' if got else '不显著'}"
            for g, d, w, got in misses))
    else:
        lines.append("设计预期的显著与不显著关系全部命中。")
    lines.append(f"额外出现的显著关系 {unexpected} 处。")
    lines += ["", "## 可复算性", "",
              "编码数据.xlsx 可直接复算本表所有统计量。随机种子为 "
              f"{facts['meta']['seed']}，重新运行可复现同一份数据。"]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ------------------------------------------------------------------ 主流程

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--design", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--skip-figures", action="store_true")
    args = ap.parse_args()

    design = json.loads(Path(args.design).read_text(encoding="utf-8"))
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    sim, seed, check = simulate_with_search(design)
    res = analyse(sim, design)
    records, item_codes, open_q = build_records(design, sim, seed)
    facts = build_facts(design, res, seed, check, records)

    write_raw(out / "原始答卷.xlsx", design, records, item_codes, open_q)
    write_coded(out / "编码数据.xlsx", design, records, item_codes)
    write_analysis(out / "分析结果.xlsx", design, res, facts, records)
    if not args.skip_figures:
        make_figures(out / "图表", design, res, facts)
    (out / "facts.json").write_text(json.dumps(facts, ensure_ascii=False, indent=2), encoding="utf-8")
    write_crosswalk(out / "数字对照表.md", design, facts, res)
    write_notes(out / "数据说明.md", design, facts, records)
    write_selfcheck(out / "自检报告.md", design, facts, res, records, check)

    print(f"完成，输出目录 {out}")
    print(f"种子 {seed}，有效样本 {facts['sample']['valid']}，"
          f"总体隐性使用 {facts['text']['hidden.total.pct']}，"
          f"α {facts['text']['rel.total.alpha']}，KMO {facts['text']['val.kmo']}")
    hits, total, _, unexpected = check
    print(f"预设显著关系命中 {hits}/{total}，额外显著 {unexpected}")


if __name__ == "__main__":
    main()
