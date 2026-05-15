---
name: sc-op-strategy-workshop-report
description: 基于战略研讨模板链接填报营业收入、净利润、现金流量净额等关键目标的指标对比、差距举措和工作计划，不改模板结构。适用于区域或核心经营单元战略研讨会模板编制场景。
---

# 战略研讨稿

## 前置防错规则

涉及 shell/CLI、飞书文档、飞书表格、邮件草稿、Markdown/XML 或大段内容写入时，先读取并遵循 [shell-doc-cli-hygiene](../shell-doc-cli-hygiene/SKILL.md)。本技能中的导出、回写、格式化、分表和文档生成步骤均受该规则约束。

这个技能用于按既有战略研讨模板填报，不用于生成月度经营分析会稿，也不用于专题归因稿。

## 先看哪些文件

1. [../sc-op-report-core/references/report-type-selection.md](../sc-op-report-core/references/report-type-selection.md)
2. [../sc-op-report-core/references/strategy-workshop-style.md](../sc-op-report-core/references/strategy-workshop-style.md)
3. [../sc-op-report-core/references/area-mapping.md](../sc-op-report-core/references/area-mapping.md)
4. [../sc-op-report-core/references/monthly-template-fill-rules.md](../sc-op-report-core/references/monthly-template-fill-rules.md)
5. 如果任务就在当前 `SC办公室-2026` 工作区内执行，再看 [../sc-op-report-core/references/current-workspace-background.md](../sc-op-report-core/references/current-workspace-background.md)

## 工作流

- 先 `fetch` 模板，确认关键目标章节没有变化。
- 每个关键目标都补三类内容：
  - 指标设定与对比
  - 差距举措分析
  - 主要工作计划
- 亏损项目提升、合规治理、需大区协助事项按模板独立填充。
- 如果模板里已有表格，优先填表，不改表头和顺序。
- 表格首行整体居中。
- 名称类、类别类字符单元格统一居中，例如城区名、组织名、分类名。
- 数字单元格统一居中，并使用千分位整数格式。
- 百分比单元格统一居中，并保留两位小数。
- 差距举措、工作计划、备注说明等文本单元格统一靠左。

## 约束

- 不改模板标题和小标题。
- 不调整关键目标顺序。
- 不把战略模板写成散文化长报告。
- **上海睿家**、**上海睿商** 默认拆分，除非用户明确要求总口径。
