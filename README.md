# thesis-full-package

从开题报告生成整套毕业论文材料，含论文初稿、问卷原始数据、编码数据、信效度与差异检验结果。

核心是一条约束，论文里的每个统计量都必须能在数据表里复算。写作时从 `facts.json` 取值，交付前用脚本核对。

## 快速开始

```bash
SKILL=/Users/san/.codex/skills/thesis-full-package
PY=/usr/local/bin/python3.12

# 1 以示例为底稿写研究设计
cp $SKILL/templates/design.example.json ./design.json

# 2 生成整套数据
$PY $SKILL/scripts/build_package.py --design design.json --out 数据

# 3 独立复核
$PY $SKILL/scripts/check_package.py --dir 数据 --design design.json

# 4 写初稿时解析模板
$PY $SKILL/scripts/inspect_template.py --docx 初稿模板.docx --out 模板解析.md

# 5 核对初稿数字
$PY $SKILL/scripts/verify_numbers.py --docx 论文初稿.docx --facts 数据/facts.json --out 数据/数字核对报告.md
```

## 产出

| 文件 | 内容 |
| --- | --- |
| 原始答卷.xlsx | 问卷星风格，含无效样本与提交元数据，另附无效清单 |
| 编码数据.xlsx | 纯数字编码，可直接进 SPSS |
| 分析结果.xlsx | 样本结构、描述统计、信度、效度、差异检验、相关、隐性使用 |
| 图表/ | 灰度图，宋体标注 |
| facts.json | 论文统计量的唯一来源 |
| 数字对照表.md | 每个数字对应的表与口径 |
| 数据说明.md | 样本、清洗、变量、判定规则 |
| 自检报告.md | 生成后的自动复核 |

## 文档

- `SKILL.md`，完整工作流与写作要求
- `references/design-schema.md`，design.json 字段说明
- `references/stat-rules.md`，统计口径与报告规范
- `references/drafting-rules.md`，初稿语言与章节写法
- `references/checklist.md`，交付验收清单
- `templates/初稿骨架.md`，章节骨架与表图清单

## 依赖

`/usr/local/bin/python3.12`，需要 numpy、scipy、openpyxl、python-docx、matplotlib。系统自带的 `python3` 缺少 scipy 与 openpyxl，不要用。
