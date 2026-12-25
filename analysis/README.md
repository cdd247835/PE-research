# PE给水管材实验数据分析包（修订版）

本目录基于 **2026-12-24 15:59 修改后的 `实验数据`** 重新审计。源 Excel 仍未被修改；上一版分析保存在 `D:\质检院\research\analysis_v1_2026-12-24`。

**约束：** 目标至少科技核心；拿不到生产企业工艺参数；不能组织多实验室比对；产品标准按 **GB/T 13663.2-2018**（灰分≤0.1%，纵向回缩率≤3%，断裂伸长率≥350%，炭黑 2.0%—2.5%）。

**样品状态：** 7449/7551 等旧实物留样已清理；工作簿仍在。前瞻试验改用新收样，见 [`05_after_sample_cleanup.md`](05_after_sample_cleanup.md)。

## 一、先看什么

| 顺序 | 文件 | 内容 |
|---|---|---|
| 1 | [`00_data_audit.md`](00_data_audit.md) | 修订版数据审计：7551 已清理、7449 仍冲突、石英组/8379/回缩率问题 |
| 2 | [`01_exploratory_summary.md`](01_exploratory_summary.md) | 回顾性分析：0.1% 限值、SDR/回缩率、尺寸/静液压、伸长率、炭黑/密度 |
| 3 | [`02_trackC_dimension_hydrostatic.md`](02_trackC_dimension_hydrostatic.md) | 2 周内部报告：尺寸偏差对静液压试验条件的影响 |
| 4 | [`03_trackA_ash_protocol.md`](03_trackA_ash_protocol.md) + [`03A_trackA_title_terms.md`](03A_trackA_title_terms.md) | 主课题A V2.1：方案；题目与术语 |
| 5 | [`04_trackB_reversion_protocol.md`](04_trackB_reversion_protocol.md) | 第二课题 V2：无工艺参数条件下的 SDR/回缩率抽样研究 |
| 6 | [`05_after_sample_cleanup.md`](05_after_sample_cleanup.md) | 样品清理后的处理：封存 7449、改用新收样、拿不到新样怎么办 |
| 7 | [`data/measurements_long.csv`](data/measurements_long.csv) | 608 行合并长表 |
| 8 | [`data/ash_version_pairs.csv`](data/ash_version_pairs.csv) | 7551 当前值与 7449 旧值对照（记录值/重算值） |
| 9 | [`data/data_audit_findings.csv`](data/data_audit_findings.csv) | 22 条审计发现 |
| 10 | [`figures/`](figures/) | 3 张 SVG 图 |
| 11 | [`templates/`](templates/) | 前瞻试验记录模板 |
| 12 | [`PE给水管材数据审计与科研建议.docx`](PE给水管材数据审计与科研建议.docx) | 3 页 Word 摘要报告 |
| 13 | [`PE给水管材数据审计与科研建议.pdf`](PE给水管材数据审计与科研建议.pdf) | 同一报告的 PDF 版 |

## 二、修订后的关键结论

- **7551 当前灰分已清理**：7 个块、每个 3 个重复；均值/修约与重复值一致；上一版的“多轮差异、只取前3、0.060%记0.00”等问题已消除。
- **7449 仍不能当最终结果**：前 3 个样品公式仍错；后 3 个样品公式正确但为 0.316%/0.343%/0.249%，与 7551 当前值 0.036%/0.085%/0.091% 冲突，按 0.1% 限值判定相反。
- **7551-160-石英组 0.427% vs 瓷坩埚组 0.060%**：但称样量从约 10 g 降到约 2.2—2.5 g，坩埚与称样量混杂；不能直接归因。
- **0.1% 限值附近有现实样本**：7552-50 0.099%、7555-225 0.091%、7554-110 0.085%。这是主课题最有价值的切入点。
- **8379-8383 仍是旧数据**：均值只取前 3 个、8380-75 有 1.429% 异常值、“浅/深”（管材颜色组）差 3.2 倍；多数 >0.1%，需确认是否适用同一标准。
- **回缩率**：24 个值只统计 12 个；`7553-110` 与 `7554-110` 编号不一致；SDR与口径混杂。无工艺参数，只能做产品性能/抽样研究。
- **静液压**：24 个试样全部 100 h 通过；压力是尺寸计算值，不能做寿命/性能预测。

## 三、推荐组合（按你的约束）

1. **主课题 A（优先）**：单实验室灰分测定的径向位置/称样量/坩埚/灰化程序/中间精密度 + 0.1% 限值判定风险。约 67 次灰分测定；不需要工艺参数、不需要多实验室，适合科技核心。
2. **第二课题 B（可选）**：SDR/壁厚对回缩率的影响及抽样代表性。没有工艺参数，不写机理；做不了平衡取样就降级为探索性/技术报告。
3. **快速内部报告 C**：尺寸—静液压压力敏感性；2 周可完成，不单独投论文。
4. **暂不做**：静液压寿命、小样本机器学习、炭黑—密度单独成文、多实验室比对。

## 四、可复现步骤

在本目录下依次运行（使用带 `pandas`/`openpyxl` 的 Python）：

```powershell
python analysis/scripts/parse_workbooks.py
python analysis/scripts/prepare_analysis.py
python analysis/scripts/trackC_pressure_sensitivity.py
python analysis/scripts/make_svg_figures.py
python analysis/scripts/build_docx_report.py
```

- `parse_workbooks.py`：从源 xlsx 解析出 tidy 表，保留 `source_row/source_col`。
- `prepare_analysis.py`：合并长表、计算汇总/审计标记、生成 `summary_stats.json`、`ash_version_pairs.csv`。
- `trackC_pressure_sensitivity.py`：尺寸—静液压压力敏感性计算。
- `make_svg_figures.py`：生成 SVG 图（不依赖 matplotlib）。
- `build_docx_report.py`：生成 Word 摘要报告；PDF 由 Word 转换。

## 五、数据质量标记

| 标记 | 含义 | 处理 |
|---|---|---|
| `analysis_set=pipe_primary` | 管材主记录 | 可用于回顾性分析/选题 |
| `analysis_set=duplicate_formula_error` | 7449 前 3 个样品灰分公式错误 | 不并入统计，只作审计 |
| `analysis_set=conflicting_legacy` | 7449 后 3 个样品公式正确但与 7551 冲突 | 待确认；不合并 |
| `analysis_set=mislabeled_retest` | 管件表中误标 7551-160 | 待确认，暂不并入管件统计 |
| `flag_mean_uses_subset` | 记录均值只取部分重复 | 报告差异，待确认标准平行样数 |
| `flag_recorded_uses_empty_mass_denominator` | 灰分记录用了空坩埚质量作分母 | 该表作废/重算 |
| `flag_mean_excludes_first_group` | 回缩率均值只统计部分行 | 用全部重复重算 |
| `flag_censored_not_broken` | 伸长率“未断裂” | 按删失/终点处理 |
| `flag_wall_gt_50mm` | 壁厚数值量级异常（325 mm） | 核对原始记录 |

## 六、下一步

1. 先确认：**7449 灰分表是旧版/方法对比/另一批样品？7551-160-石英组是什么？8379-8383 是否适用 GB/T 13663.2-2018？**
2. 主课题 A 按 `03_trackA_ash_protocol.md` 先做 67 次：3 个近限值样品×3 位置×3 重复 + 2 种灰化程序×5 对 + 10 个空白。
3. 第二课题 B 先盘点留样，确认能否做“固定 SDR 比较口径 / 固定口径比较 SDR”的平衡设计。
4. 内部报告 C 先用现有尺寸/压力数据完成。
5. 长期：把长表模板固化为 LIMS 导出格式；积累 100 批以上再考虑多指标诊断/机器学习。
