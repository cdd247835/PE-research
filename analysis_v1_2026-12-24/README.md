# PE给水管材实验数据分析包

本目录是对 `D:\质检院\research\实验数据` 的只读审计与回顾性分析。**源 Excel 文件没有被修改**；所有派生结果都在 `analysis/` 下。

## 一、先看什么

| 顺序 | 文件 | 内容 |
|---|---|---|
| 1 | [`00_data_audit.md`](00_data_audit.md) | 数据审计：公式错误、均值/修约、标签、规格、静液压/伸长率问题 |
| 2 | [`01_exploratory_summary.md`](01_exploratory_summary.md) | 回顾性分析：灰分轮次/位置、回缩率-SDR、尺寸-压力、伸长率、炭黑-密度 |
| 3 | [`02_trackC_dimension_hydrostatic.md`](02_trackC_dimension_hydrostatic.md) | 2 周可完成的内部技术报告：尺寸偏差对静液压试验条件的影响 |
| 4 | [`03_trackA_ash_protocol.md`](03_trackA_ash_protocol.md) | 主课题前瞻方案：灰分取样/灰化/不确定度/判定风险 |
| 5 | [`04_trackB_reversion_protocol.md`](04_trackB_reversion_protocol.md) | 第二课题方案：回缩率的 SDR/壁厚效应 |
| 6 | [`data/tidy/`](data/tidy/) | 按试验拆分的 tidy 表 |
| 7 | [`data/measurements_long.csv`](data/measurements_long.csv) | 628 行合并长表（含来源行/列、记录值、重算值、状态） |
| 8 | [`data/summary_stats.json`](data/summary_stats.json) | 关键统计量（便于程序读取） |
| 9 | [`figures/`](figures/) | 3 张 SVG 图 |
| 10 | [`templates/`](templates/) | 前瞻试验的记录模板（灰分、回缩率、样品元数据） |
| 11 | [`data/data_audit_findings.csv`](data/data_audit_findings.csv) | 20 条审计发现（分类、证据、处理建议） |
| 12 | [`PE给水管材数据审计与科研建议.docx`](PE给水管材数据审计与科研建议.docx) | 3 页 Word 摘要报告（适合转发/汇报） |
| 13 | [`PE给水管材数据审计与科研建议.pdf`](PE给水管材数据审计与科研建议.pdf) | 同一报告的 PDF 版 |

## 二、一句话结论

- **灰分**：`数据记录7449~F7453.xlsx` 的灰分表公式用错分母，7551-7555 灰分被低估约 6—8 倍；同编号多轮/分区差异远大于重复测量；部分均值只取前 3 个重复。→ 最适合做“灰分方法学/不确定度/判定风险”主课题。
- **纵向回缩率**：低 SDR（厚壁）组回缩率更高，但口径与 SDR、批次混杂；另有 24 个值只统计 12 个、L0/L1 列序相反、7553-110 编号待核对。→ 适合做第二课题，但必须平衡取样。
- **静液压**：24 个试样全部 100 h 通过，压力是按最小壁厚计算值，不是独立性能响应。→ 只能做合规记录/尺寸敏感性，不能做寿命或性能预测。
- **断裂伸长率**：速度/标距不统一、11/39 为“未断裂”、2 行状态为空、跨样品同值。→ 暂不适合作为核心响应。
- **炭黑/密度**：5 个样品 r≈0.966，但 n 太小、标签含义不明。→ 只作线索，暂不成文。

## 三、可复现步骤

在本目录下依次运行（使用带 `pandas`/`openpyxl` 的 Python）：

```powershell
python analysis/scripts/parse_workbooks.py
python analysis/scripts/prepare_analysis.py
python analysis/scripts/trackC_pressure_sensitivity.py
python analysis/scripts/make_svg_figures.py
```

- `parse_workbooks.py`：从源 xlsx 解析出 tidy 表，保留 `source_row/source_col`。
- `prepare_analysis.py`：合并长表、计算汇总/审计标记、生成 `summary_stats.json`。
- `trackC_pressure_sensitivity.py`：尺寸—静液压压力敏感性计算。
- `make_svg_figures.py`：生成 SVG 图（不依赖 matplotlib）。

## 四、数据质量标记

| 标记 | 含义 | 处理 |
|---|---|---|
| `analysis_set=pipe_primary` | 管材主记录 | 可用于回顾性分析/选题 |
| `analysis_set=duplicate_formula_error` | 7449 灰分表公式错误 | 不并入统计，只作审计 |
| `analysis_set=mislabeled_retest` | 管件表中误标 7551-160 | 待确认，暂不并入管件统计 |
| `flag_mean_uses_subset` | 记录均值只取部分重复 | 报告差异，待确认标准平行样数 |
| `flag_rounding_mismatch` | 修约值与均值不符 | 核对修约公式 |
| `flag_recorded_uses_empty_mass_denominator` | 灰分记录用了空坩埚质量作分母 | 该表作废/重算 |
| `flag_mean_excludes_first_group` | 回缩率均值只统计部分行 | 用全部重复重算 |
| `flag_censored_not_broken` | 伸长率“未断裂” | 按删失/终点处理 |
| `flag_wall_gt_50mm` | 壁厚数值量级异常（325 mm） | 核对原始记录 |

## 五、下一步建议

1. **先确认标签**：`new`、`浅/深`、`双光/双糙`、`7553-110`、`未断裂`、规格来源。没有这些信息，前瞻试验设计无法定稿。
2. **主课题 A**：按 `03_trackA_ash_protocol.md` 先做 67 次（位置+方法配对+空白）；如果时间/样品有限，至少做“3 个样品×2 个位置×3 重复 + 3 个样品×2 种方法×3 对 + 5 个空白”。
3. **第二课题 B**：先盘点留样，确认能否做“固定 SDR 比较口径 / 固定口径比较 SDR”的平衡设计；不能平衡就降级为探索性。
4. **内部报告 C**：先用现有尺寸/压力数据完成，不等新试验。
5. **长期**：把长表模板固化为 LIMS 导出格式；积累 100 批以上再考虑多指标诊断/机器学习。

## 六、说明

- 本分析是探索性/审计性工作，不是确认性统计；现有样本量、批次信息和试验条件不足以做行业外推或因果推断。
- 所有统计结论都建立在源记录的真实性上；如果原始记录/标签有误，结论需相应修正。
- 所有标准号/限值/试验条件在执行前需与现行有效标准核对；本数据包不替代标准方法。
