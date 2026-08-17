---
name: sc-op-monthly-review-report
description: 基于用户给出的月度经营分析会模板链接编制飞书文档，只填数据表格和对应说明段，不改模板标题、小标题、表格、顺序和版式。适用于每月按固定模板填报收入、净利润、净现金流等经营分析会稿的场景。
---

# 月度经营分析会稿

## 前置防错规则

涉及 shell/CLI、飞书文档、飞书表格、邮件草稿、Markdown/XML 或大段内容写入时，先读取并遵循 [shell-doc-cli-hygiene](../shell-doc-cli-hygiene/SKILL.md)。本技能中的导出、回写、格式化、分表和文档生成步骤均受该规则约束。

这个技能用于“按月度模板填报”的经营分析会稿。若用户同时要求城区晾晒、重点项目分析、目标未达成或同比下滑模块汇报，则进入“月度经营复盘增强模式”，在保留月报结构的前提下调用专题归因规则。

## 必要输入

- `template_url`
- `report_period`
- `source_files`
- `area_mapping_mode`

默认执行约束：

- `preserve_template_structure=true`

## 先看哪些文件

1. [../sc-op-report-core/references/report-type-selection.md](../sc-op-report-core/references/report-type-selection.md)
2. [../sc-op-report-core/references/monthly-template-fill-rules.md](../sc-op-report-core/references/monthly-template-fill-rules.md)
3. [../sc-op-report-core/references/monthly-review-style.md](../sc-op-report-core/references/monthly-review-style.md)
4. [../sc-op-report-core/references/area-mapping.md](../sc-op-report-core/references/area-mapping.md)
5. [../sc-op-report-core/references/common-style.md](../sc-op-report-core/references/common-style.md)
6. 如果任务就在当前 `SC办公室-2026` 工作区内执行，再看 [../sc-op-report-core/references/current-workspace-background.md](../sc-op-report-core/references/current-workspace-background.md)

## 工作流

### 1. 先读模板，不先写稿

- 先 `fetch` 模板，确认标题顺序和表格数量。
- 识别哪些内容是表格槽位，哪些内容是说明段。
- 没有模板链接时，不用这个技能。

### 2. 表格先填数据，再补文字

- 经营概览类数据先用 [../sc-op-report-core/scripts/build_metric_overview.py](../sc-op-report-core/scripts/build_metric_overview.py) 生成摘要。
- 需要城区晾晒或重点项目分析时，先用 [../sc-op-report-core/scripts/build_monthly_diagnosis_pack.py](../sc-op-report-core/scripts/build_monthly_diagnosis_pack.py) 生成统一诊断底稿，再回填报告。
- 模板局部填充和结构校验用 [scripts/fill_monthly_template.py](scripts/fill_monthly_template.py)。
- 表格只填数，不改表头和顺序。
- 首行整体居中。
- 名称类、类别类字符单元格统一居中，例如城区名、组织名、分类名。
- 数字单元格统一居中，并使用千分位整数格式。
- 百分比单元格统一居中，并保留两位小数。
- 差距分析、滚动预测、备注说明等文本单元格统一靠左。
- 文字只补：
  - `差距分析及行动计划`
  - `滚动预测`
  - 模板明确预留的少量说明段

### 2A. 月度经营复盘增强模式

触发增强模式后，按以下顺序写每个细分模块：

1. 按触发规则筛选：目标差异小于 0，或同比变动率小于等于 -10%。
2. 指标整体复盘和单项指标复盘先按同一颗粒度完整列示所有城区完成情况，立场保持中正；表格和正文长段中的关键结果数据均按“亏损、负向差额、未达成标红；盈利、正向差额、已达成标绿”处理，不在复盘正文单独公布无关个别城区。
3. 重点项目分析部分再筛选拖累最大的 2-3 个城区及对应项目，点评必须落到结果下降原因。
4. 城区汇总表和项目分析表分开呈现，避免把城区、事业部、项目三个层级混在同一张表。
5. 原因层必须归类，不能只列科目金额变化。
6. 亏损项目和同比下滑类项目分析清单默认剔除楼宇相关项目；楼宇只保留在整体复盘表或单独楼宇专题中。
7. 收缴率模块只有在提供明确收缴率数据时保留；未提供时留空或删除，不用回款说明替代。
8. 原因摘要和结果下降原因不得用“…”截断；长文本用分行分段处理。
9. 正式报告不得出现“。；”“：；”“；；”“，；”“；。”等连续错误标点；枚举项之间用换行承接。
10. 资料不完整时标明负责补充的模块或“待补充”，不根据经验补原因或举措。

增强模式下，月报可以在既有小标题下新增必要的三级标题或表格，但不得新增无关一级章节。

### 3. 回写时保护模板

- 默认只做局部更新，不做整篇覆盖。
- 标题、小标题、表格、顺序、版式都视为受保护对象。
- 模板缺少数据位时，默认报缺口并停下，不擅自新增结构。

## 不要这样做

- 不要把模板改写成普通 Markdown 长文。
- 不要新增自定义一级标题。
- 不要删除模板已有表格。
- 不要默认把 **上海睿家** 和 **上海睿商** 合并。
- 不要把城区、事业部和项目明细混在同一张表里。
- 不要为缺失原因的数据自行编写行动或举措。
