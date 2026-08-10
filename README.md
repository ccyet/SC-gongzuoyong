# SC 工作用 Skills

面向 SC 工作场景整理的一组 Codex skills，当前仓库包含 7 个可复用技能、配套脚本、参考规则，以及针对当前 `SC办公室-2026` 工作区建立的背景知识和开发计划。

当前仓库包含 7 个技能：

| 技能目录 | 用途 |
| --- | --- |
| `sc-op-report-core` | 经营分析通用基座，统一取数、城区口径、模板保护、飞书回写、双亏识别等共用规则。 |
| `sc-op-analysis-report` | 专题归因稿，包括收入下降、利润下降、C/D 现金流专项、双亏组织盘点与止损汇报。 |
| `sc-op-monthly-review-report` | 月度经营分析会稿，按既有模板填报数据表格和说明段。 |
| `sc-op-strategy-workshop-report` | 战略研讨稿，按模板填报关键目标、差距举措和工作计划。 |
| `sc-weekly-minutes` | 华东 SC 周会纪要，汇总本周会议记录、妙记和议题资料，输出带页眉页脚和签字区的正式 DOCX。 |
| `sc-daily-work-report` | 飞书日报、次日待办、周任务令和转录任务单，汇总妙记、邮件和蓝丰相关 IM 线索，输出 OGSM-T 执行台账或管理层日报。 |
| `shell-doc-cli-hygiene` | Shell、飞书 CLI、Markdown/XML、表格格式和邮件草稿的防错规则。 |

## 近期使用复核（2026-08）

- 近期高频场景仍由现有 7 个技能覆盖：日报/任务令、周会纪要、月度或半年度经营复盘、目标差距与行动计划表。
- 本轮未新增技能；已将 7 月实际使用中形成的转录纠错、会议账号识别、飞书表格自动换行、垂直居中、列宽/行高和长文本分段规则沉淀到现有技能。
- 通用 `lark-*` skills 继续由飞书工具链单独维护，不复制到本仓库，避免与上游版本分叉。

## 生效关系

业务技能不会自动继承其他技能的规则。需要在对应 `SKILL.md` 里显式引用，触发时才会稳定生效。

目前以下技能已引用 `shell-doc-cli-hygiene` 作为前置防错规则：

- `sc-op-report-core`
- `sc-op-analysis-report`
- `sc-op-monthly-review-report`
- `sc-op-strategy-workshop-report`
- `sc-daily-work-report`

后续新增涉及飞书报告、飞书表格、文档回写、邮件草稿或大段内容写入的技能，也应在开头加入同类引用：

```markdown
## 前置防错规则

涉及 shell/CLI、飞书文档、飞书表格、邮件草稿、Markdown/XML 或大段内容写入时，先读取并遵循 [shell-doc-cli-hygiene](../shell-doc-cli-hygiene/SKILL.md)。
```

## 目录结构

```text
SC-gongzuoyong/
├── docs/
├── sc-op-analysis-report/
├── sc-op-monthly-review-report/
├── sc-op-report-core/
├── sc-op-strategy-workshop-report/
├── sc-daily-work-report/
├── sc-weekly-minutes/
└── shell-doc-cli-hygiene/
```

每个技能目录通常包含：

- `SKILL.md`：技能入口和执行规则。
- `agents/openai.yaml`：技能元信息和触发描述。
- `references/`：口径、风格、模板规则等参考文件。
- `scripts/`：可复用的数据处理或模板填充脚本。

不是每个目录都必须有 `references/` 或 `scripts/`，以实际需要为准。

## 使用方式

1. 根据任务类型先选业务技能：
   - 经营分析通用取数和口径：`sc-op-report-core`
   - 专题归因或双亏汇报：`sc-op-analysis-report`
   - 月度经营分析会模板：`sc-op-monthly-review-report`
   - 战略研讨模板：`sc-op-strategy-workshop-report`
   - 华东 SC 周会纪要：`sc-weekly-minutes`
   - 日报、次日待办、任务令、转录任务单：`sc-daily-work-report`
2. 如果任务涉及飞书 CLI、文档、表格、邮件草稿或复杂 shell 调用，先执行 `shell-doc-cli-hygiene` 中的检查规则。
3. 如果任务发生在当前 `SC办公室-2026` 工作区，先看 `sc-op-report-core/references/current-workspace-background.md`。
4. 涉及城区汇总时，按 `sc-op-report-core/references/area-mapping.md` 锁定口径。
5. 涉及模板回写时，优先局部更新，不默认覆盖整篇文档。

## 关键规则

- 飞书表格链接先导出为本地 `xlsx`，再做复杂分析。
- 本地公式型台账优先读取缓存值，不把公式文本当结果。
- 复杂 workbook 使用 `openpyxl.load_workbook(..., data_only=True, read_only=False)`。
- 飞书文档或表格写入后必须回读验证。
- 城区口径默认拆分 **上海睿家**、**上海睿商**，除非用户明确要求合并。
- 接收方需要数据隔离时，必须创建独立文件；同一个表格里的不同 sheet 不算隔离。
- Markdown/XML/邮件正文等大段内容不要直接拼进 shell 命令参数。
- 月度经营复盘增强模式下，亏损项目、利润同比下滑、收入同比下滑、净现金流同比下滑等项目穿透清单默认剔除楼宇相关项目。
- 未提供明确收缴率字段、sheet 或数据时，不生成收缴率模块，也不用现金流回款或物业费回款说明替代。
- 正式报告中的原因摘要、结果下降原因和回款影响说明不得用“…”截断；长文本应分行分段呈现。
- 正式报告不得出现“。；”“：；”“；；”“，；”“；。”等连续错误标点。
- 正式汇报默认不写“来源说明”“数据口径”“建议”“应”“需跟进”“下一步安排”等说明性或建议性章节；除非用户明确要求。
- 妙记、邮件、IM 等来源读取不到时，要标明“无当天记录”“无权限”或“未读取到”，不能用其他来源替代。
- 转录、妙记生成任务单前先做术语和称呼纠错，例如 `住小率 -> 收缴率`、`天和景园 -> 天和锦园`。
- 转录纠错还包括 `批办 -> P 办（PJEC 办公室）`、`义驿站 -> 一应驿站`；`王沁菽` 仅作为会议账号，不落为参会人或责任人。
- 飞书表格和文档内表格默认垂直居中；长文本自动换行并设置可读列宽/行高。合并单元格自动行高仍截断时，改用显式行高。
- 管理层阅读版避免把多个长文本字段挤在超宽横表中，必要时改为纵向区块；执行台账再按数据量拆分总览、明细和风险表。

## 同步与更新

- 保持各技能目录名不变，否则相对引用会失效。
- 新增业务技能时，优先复用 `sc-op-report-core` 的共用规则，不重复维护口径。
- 新增脚本后，在对应 `SKILL.md` 写清输入、输出和适用场景。
- 修改飞书 CLI、文档格式、表格格式相关规则时，优先更新 `shell-doc-cli-hygiene`，再检查业务技能是否需要补引用。
- 同步前运行全部 skill 的 frontmatter 校验、`agents/openai.yaml` 校验、相关脚本最小测试和 `git diff --check`。
- `tmp/`、`output/` 等运行产物不作为正式资料沉淀。

## 参考文档

- `docs/skill-review-and-plan.md`：skills 复核结果、已完成改进和后续开发计划。
- `sc-op-report-core/references/current-workspace-background.md`：当前 `SC办公室-2026` 工作区背景资料。
