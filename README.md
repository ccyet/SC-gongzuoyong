# SC 工作用

面向 SC 工作场景整理的一组 Codex skills，当前仓库包含 5 个可复用技能、配套脚本、参考规则，以及针对当前 `SC办公室-2026` 工作区建立的背景知识和开发计划。

## 包含内容

- `sc-op-report-core`
  - 经营分析类技能通用基座，负责取数、口径、模板保护、双亏识别等共用规则。
- `sc-op-analysis-report`
  - 专题归因稿技能，适用于收入下降、利润下降、C/D 现金流专项、双亏组织盘点与止损汇报。
- `sc-op-monthly-review-report`
  - 月度经营分析会稿技能，按既有模板填报数据和说明内容。
- `sc-op-strategy-workshop-report`
  - 战略研讨稿技能，按既有模板填报关键目标、差距举措和工作计划。
- `sc-weekly-minutes`
  - 周度 SC 会议纪要技能，汇总飞书妙记、议题附件和汇总表，生成带页眉日期、页脚分割线和签字区的正式 DOCX。

## 目录结构

```text
SC工作用/
├── docs/
├── sc-op-analysis-report/
├── sc-op-monthly-review-report/
├── sc-op-report-core/
├── sc-op-strategy-workshop-report/
└── sc-weekly-minutes/
```

各 skill 目录内保留：

- `SKILL.md`
- `agents/openai.yaml`
- `references/`
- `scripts/`

## 当前新增资料

- `sc-op-report-core/references/current-workspace-background.md`
  - 当前 `SC办公室-2026` 工作区的资料分层、核心源文件与使用风险。
- `docs/skill-review-and-plan.md`
  - 本轮对 skills 的复核结果、已完成改进和后续开发计划。

## 使用说明

1. 使用前先阅读对应 skill 内的 `SKILL.md`。
2. 如果任务发生在当前 `SC办公室-2026` 工作区，优先回看 `current-workspace-background.md`。
3. 双亏流程优先检查脚本输出中的匹配率、未匹配项目和 skipped 清单。
4. 如需复制到 Codex skills 目录，保持目录名不变，避免相对引用失效。

## 备注

- 当前仓库只打包 skills 及其直接依赖文件。
- `tmp/` 和 `output/` 属于本地运行产物，不作为正式资料沉淀。
