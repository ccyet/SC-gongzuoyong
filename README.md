# SC工作用

面向 SC 工作场景整理的一组 Codex skills，当前仓库包含 4 个可复用技能及其配套脚本、参考规则。

## 包含内容

- `sc-op-report-core`
  - 经营分析类技能通用基座，负责取数、口径、模板保护、双亏识别等共用规则。
- `sc-op-analysis-report`
  - 专题归因稿技能，适用于收入/利润下降归因、C/D 类项目经营性净现金流专项、双亏组织盘点与止损汇报。
- `sc-op-monthly-review-report`
  - 月度经营分析会稿技能，按既有模板填报数据和说明内容。
- `sc-op-strategy-workshop-report`
  - 战略研讨稿技能，按既有模板填报关键指标对比、差距举措和工作计划。

## 目录结构

```text
SC工作用/
├─ sc-op-analysis-report/
├─ sc-op-monthly-review-report/
├─ sc-op-report-core/
└─ sc-op-strategy-workshop-report/
```

各 skill 目录内保留：

- `SKILL.md`
- `agents/openai.yaml`
- `references/`（如有）
- `scripts/`（如有）

## 使用说明

1. 将需要的 skill 目录复制到 Codex skills 目录。
2. 保持目录名不变，避免相对引用失效。
3. 使用前先阅读各目录内 `SKILL.md`，按其中约定调用配套脚本和参考文件。

## 备注

- 当前仓库只打包 skills 及其直接依赖文件。
- 未包含工作过程中的临时文件、输出文件、日志和业务素材。
