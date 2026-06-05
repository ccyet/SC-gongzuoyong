---
name: sc-op-report-core
description: 经营分析类技能的通用基座。适用于飞书电子表格与本地经营台账取数、核心数字校验、城区映射校验、双亏组织识别、两期管报细分科目对比、报告类型识别、模板保护回写等场景，并为专题归因稿、月度经营分析会稿、战略研讨稿提供共用规则。
---

# 经营分析通用基座

## 前置防错规则

涉及 shell/CLI、飞书文档、飞书表格、邮件草稿、Markdown/XML 或大段内容写入时，先读取并遵循 [shell-doc-cli-hygiene](../shell-doc-cli-hygiene/SKILL.md)。本技能中的导出、回写、格式化、分表和文档生成步骤均受该规则约束。

当任务涉及经营分析类文稿，但用户关注的不是单一专题归因，而是共用的取数、口径、模板保护、飞书回写规则时，先用这个技能。

如果用户明确说的是以下三类稿件，优先触发对应模板技能，再按需回读本技能的参考文件：

- 专题归因稿：`sc-op-analysis-report`
- 月度经营分析会稿：`sc-op-monthly-review-report`
- 战略研讨稿：`sc-op-strategy-workshop-report`
- 日报、次日待办、周任务令或转录任务单：`sc-daily-work-report`

## 先做哪一步

0. 如果任务就在当前 `SC办公室-2026` 工作区内执行，先看 [references/current-workspace-background.md](references/current-workspace-background.md)，确认资料分层和高频源文件。
1. 先看 [references/report-type-selection.md](references/report-type-selection.md)，判断当前任务属于哪一类报告。
2. 再看 [references/common-style.md](references/common-style.md)，统一写法和回写边界。
3. 涉及城区汇总时，读取 [references/area-mapping.md](references/area-mapping.md)。
4. 涉及模板链接时，读取 [references/monthly-template-fill-rules.md](references/monthly-template-fill-rules.md)。

## 通用工作流

### 1. 先拿到源数据

- 飞书电子表格优先导出为本地 `xlsx`。
- 本地公式型台账优先读取缓存值，不把公式文本当结果。
- 用 `openpyxl.load_workbook(..., data_only=True, read_only=False)` 读取复杂 workbook。

### 2. 先核关键数字，再写稿

至少先确认以下数字和口径：

- 收入
- 净利润
- 经营性净现金流或净现金流
- 目标差额
- 同比差额

如果任务是归因稿，还要确认：

- 城区汇总
- Top 拖累项目
- 共性原因与大额案例

### 3. 城区口径先锁死再输出

- 默认按 [references/area-mapping.md](references/area-mapping.md) 执行。
- **上海睿家**、**上海睿商** 默认拆分。
- 协同默认拆分为 **楼宇**、**中和**、**职能部门**、**其他协同**。
- 只有用户明确要求“上海总口径”时，才允许合并。
- 如果源表组织名称超出当前规则，先补映射，再出汇总。

### 4. 飞书回写遵守模板保护

- 有模板链接时，默认在模板内填充，不改结构。
- 优先局部更新，不做整篇覆盖。
- 回写后必须再次 `fetch` 检查标题层级、表格数量和正文强调格式。
- `/wiki/` 链接先解析真实对象类型；若是 `sheet`，切到 `sheets +info` / `sheets +read`，不要强行按 docx 读取。

### 4A. 表格输出默认格式

- 涉及飞书电子表格、本地 `xlsx` 和模板内表格时，首行整体居中。
- 名称类、类别类字符单元格统一居中，例如城区名、组织名、分类名。
- 数字单元格统一居中。
- 说明、备注、判断、结论、行动类文本单元格统一靠左。
- 数字单元格统一使用千分位整数格式。
- 百分比单元格统一保留两位小数。
- 用户明确指定其他格式时，再按用户要求覆盖。

### 5. 双亏组织盘点与止损汇报

- 如果任务是“盘点双亏组织”“制定双亏组织止损方案”“按城区汇总双亏项目”，先跑双亏识别脚本，再做写稿。
- 双亏识别优先用 `scripts/identify_double_loss_projects.py`，输入利润源表和现金流底稿，输出：
  - 双亏组织明细
  - 城区汇总
  - 汇总 JSON
  - 未匹配现金流项目清单
- 如果还要把管报细分科目补进汇报，再跑 `scripts/compare_mgmt_subjects.py`，输入：
  - 双亏明细 csv
  - 当前期管报
  - 对比期管报
- 管报对比的输出重点看三层：
  - 城区层面的主拖累科目
  - 项目层面的 top adverse 科目
  - 当前仍双亏但同比改善的项目
- 双亏止损类写稿时，优先回读 `sc-op-analysis-report` 的双亏止损写法，不要临时发明结构。
- 如果双亏识别的 `match_rate` 明显偏低，先核对源文件类型、sheet 选择和组织名称口径，再继续写稿。

## 配套参考文件

- [references/common-style.md](references/common-style.md)
- [references/issue-brief-style.md](references/issue-brief-style.md)
- [references/monthly-review-style.md](references/monthly-review-style.md)
- [references/strategy-workshop-style.md](references/strategy-workshop-style.md)
- [references/area-mapping.md](references/area-mapping.md)
- [references/report-type-selection.md](references/report-type-selection.md)
- [references/monthly-template-fill-rules.md](references/monthly-template-fill-rules.md)
- [references/current-workspace-background.md](references/current-workspace-background.md)

## 配套脚本

- [scripts/build_metric_overview.py](scripts/build_metric_overview.py)：从本地指标表生成收入、净利润、净现金流概括段和摘要表。
- [scripts/build_monthly_diagnosis_pack.py](scripts/build_monthly_diagnosis_pack.py)：从预实同比、管理报表和现金流底稿生成月度经营复盘增强模式的统一诊断底稿。
- [scripts/identify_double_loss_projects.py](scripts/identify_double_loss_projects.py)：从利润源表和 C/D 现金流底稿识别双亏组织，并输出城区汇总与明细。
- [scripts/compare_mgmt_subjects.py](scripts/compare_mgmt_subjects.py)：对双亏项目做两期管报细分科目对比，输出城区和项目级拖累项。
