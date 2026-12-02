# design.json 字段说明

一份 design.json 描述一项问卷调查的全部设定。数据生成、统计分析、论文写作都以它为准，改一处就要同步改开题与初稿。

## 顶层结构

```json
{
  "project": {},
  "survey": {},
  "screening": {},
  "background": [],
  "dimensions": [],
  "relevance": {},
  "dimension_corr": [],
  "seed": 20261202,
  "seed_search": {}
}
```

## project

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| title | 是 | 论文题目，与开题、封面一致 |
| school | 是 | 学校全称 |
| major | 是 | 专业 |
| author | 是 | 学生姓名 |
| student_id | 是 | 学号 |
| advisor | 是 | 指导教师 |
| year | 是 | 答辩年份 |

## survey

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| issued | 是 | 发放份数，含无效 |
| valid | 是 | 有效份数，等于 analysis 的 N |
| start_date | 是 | 调查开始日，YYYY-MM-DD |
| end_date | 是 | 调查结束日 |
| source | 否 | 答卷来源，默认微信 |
| method | 否 | 调查方式描述，写进数据说明 |
| open_question | 否 | 最后一道开放题 |
| disclosure | 否 | 数据性质说明，写进 xlsx 说明页与数据说明 |
| invalid_plan | 是 | 无效样本构成，各项之和等于 issued 减 valid |

`invalid_plan` 默认三项。

```json
{"screening_fail": 3, "too_fast": 4, "straight_lining": 3}
```

分别对应筛选题不符、作答时间少于 60 秒、量表连续同选项。三项之和必须等于 `issued - valid`，否则生成时会断言失败。

## screening

```json
{"text": "您是否为日语专业本科毕业、且当前从事非对口岗位工作？", "levels": ["是", "否"], "pass": "是"}
```

筛选题不计入分析变量。有效样本全部选择 `pass`，无效样本中 `screening_fail` 那部分选择另一项。

## background

背景变量数组，既包括用于描述样本的性别、届别，也包括用于差异检验的分组因素。顺序决定原始答卷的题目顺序和样本结构表的行序。

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| code | 是 | 变量编码，如 G1，全表唯一 |
| name | 是 | 中文变量名 |
| role | 是 | `descriptive` 仅描述，`factor` 进入差异检验 |
| question | 否 | 问卷题干，缺省用"您的+name" |
| levels | 是 | 类别，2 至 5 个为宜 |
| weights | 是 | 各水平占比，和为 1 |
| effects | factor 必填 | 各水平在各维度上的效应，单位是标准差 |
| expect | factor 必填 | 各维度预期是否显著 |

`effects` 的写法。

```json
"effects": {"A": [0.00, 0.45], "B": [0.00, 0.12], "C": [0.00, 0.40]}
```

数组长度等于 levels 长度，第一项通常是参照组，写 0。0.2 以下基本测不出差异，0.35 至 0.5 在 N=180 时通常能得到 p 小于 0.05，0.6 以上效应偏大，审稿时容易被追问。

`expect` 的写法。

```json
"expect": {"A": true, "B": false, "C": false}
```

true 表示希望该因素在该维度上出现显著差异。不要把所有格子都设成 true，一组数据里三四处分显著已经足够支撑论文。至少要有一处 true，否则第五章没有可写的发现。

## dimensions

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| code | 是 | 维度编码 A、B、C |
| name | 是 | 维度全称 |
| short | 否 | 图表用简称，控制在 6 字内 |
| target_mean | 否 | 目标均值，1 至 5 |
| target_sd | 否 | 目标标准差，0.7 至 0.9 较自然 |
| target_alpha | 是 | 目标信度，0.78 至 0.88 |
| items | 是 | 条目数组 |

条目字段。

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| code | 是 | 条目编码，如 A1，全表唯一 |
| text | 是 | 行为描述，一句一事，不超过 30 字 |
| mean | 是 | 该条目目标均值 |

条目写作要求。一条只描述一个可观察行为，使用"在……中做……"的句式，不用"能够""具备"这类能力判断。频率量表的题干是"最近三个月，您在工作中出现下列情况的频率"，条目本身不要再写"经常"。

维度数量建议 3 至 4 个，每个维度 4 至 6 条。少于 3 个维度做不了主成分三因子结构，少于 4 条 α 容易低于 0.7。

## relevance

关联度追问的设定，用于判定隐性使用。

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| text_template | 是 | 追问题干，用 `{item}` 占位条目原文 |
| target_hidden_rate | 是 | 目标隐性使用比例，0.10 至 0.20 |
| slope | 否 | 频率对关联度的负向斜率，默认 0.28 |
| sigma | 否 | 关联度噪声，默认 0.95 |

## dimension_corr

维度间相关矩阵，行列顺序与 dimensions 一致。对角线为 1，非对角线 0.45 至 0.6 较自然。相关太高会导致区分效度存疑，太低会导致 KMO 偏低。

## seed 与 seed_search

`seed` 是起始随机种子。`seed_search.enabled` 为 true 时，脚本从 seed 开始逐个尝试，直到 `expect` 全部命中。

| 字段 | 说明 |
| --- | --- |
| max_tries | 最多尝试多少个种子，默认 120，难度大时调到 300 |
| allow_unexpected | 允许出现几处预期外的显著，默认 1 |

找不到满足条件的种子时，脚本返回命中最多的那一组，并在自检报告里列出偏差。此时优先调大效应量，而不是无限加种子。

## 最小可用示例

```json
{
  "project": {"title": "示例题目", "school": "示例学院", "major": "日语", "author": "张三", "student_id": "0001", "advisor": "李四", "year": 2027},
  "survey": {"issued": 190, "valid": 180, "start_date": "2026-11-05", "end_date": "2026-11-26",
             "invalid_plan": {"screening_fail": 3, "too_fast": 4, "straight_lining": 3}},
  "screening": {"text": "您是否符合调查条件？", "levels": ["是", "否"], "pass": "是"},
  "background": [
    {"code": "G1", "name": "性别", "role": "descriptive", "levels": ["男", "女"], "weights": [0.3, 0.7]},
    {"code": "G2", "name": "实践经历", "role": "factor", "levels": ["无", "有"], "weights": [0.45, 0.55],
     "effects": {"A": [0, 0.45]}, "expect": {"A": true}}
  ],
  "dimensions": [
    {"code": "A", "name": "跨文化沟通", "target_alpha": 0.84,
     "items": [{"code": "A1", "text": "在会议中向不同文化背景的同事说明想法", "mean": 3.3}]}
  ],
  "dimension_corr": [[1]],
  "seed": 20261202,
  "seed_search": {"enabled": true, "max_tries": 150, "allow_unexpected": 1}
}
```

实际使用时维度至少 3 个、每个维度至少 4 条，上面只是字段示范，不能直接拿去生成。
