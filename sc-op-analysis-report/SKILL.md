---
name: sc-op-analysis-report
description: 专题归因稿技能。适用于导出飞书表、分析收入下降、利润下降、C/D 类项目经营性净现金流专项、双亏组织盘点或双亏止损汇报，按城区汇总、生成原因分类及案例，并写成总分式内部汇报稿的场景。
---

# 专题归因稿

## 前置防错规则

涉及 shell/CLI、飞书文档、飞书表格、邮件草稿、Markdown/XML 或大段内容写入时，先读取并遵循 [shell-doc-cli-hygiene](../shell-doc-cli-hygiene/SKILL.md)。本技能中的导出、回写、格式化、分表和文档生成步骤均受该规则约束。

这个技能只处理 **专题归因稿**，不处理月度经营分析会模板，也不处理战略研讨模板。

如果用户给的是“当月模板链接”，改用 `sc-op-monthly-review-report`；如果给的是“关键目标1/2/3...”模板，改用 `sc-op-strategy-workshop-report`。

## 专题模式

默认把专题归因稿分为 5 类：

- 收入下降归因
- 利润下降归因
- C/D 类项目经营性净现金流专项
- `double_loss_inventory`：双亏组织盘点
- `double_loss_stoploss_report`：双亏组织止损汇报

如果用户提到“双亏组织”“止损方案”“双亏盘点”“按城区汇总双亏项目”，优先按后两类模式处理。

如果任务就在当前 `SC办公室-2026` 工作区内执行，先回看 [../sc-op-report-core/references/current-workspace-background.md](../sc-op-report-core/references/current-workspace-background.md)，确认月份对应的管理报表和现金流底稿。

## 工作流

### 1. 先把源文件拉到本地

- 如果源文件是飞书电子表格链接，先走 `lark-sheets` 流程导出为本地 `xlsx`。
- 标准导出命令：

```powershell
lark-cli sheets +export --url "<sheet-url>" --file-extension xlsx --output-path "./tmp_feishu_export.xlsx"
```

- 如果最终产物需要回写飞书文档，使用 `lark-doc` 的 `docs +create`、`docs +update`、`docs +fetch`。
- 这一流程常见的 scope：
  - `sheets:spreadsheet:read`
  - `sheets:spreadsheet.meta:read`
  - `docx:document:write_only`
- 如果链接跳登录页，或 API 返回鉴权错误，先完成飞书 device-flow 授权，再继续。

### 2. 本地分析时遵守 workbook 安全规则

- 飞书导出的 workbook 用 `openpyxl.load_workbook(..., data_only=True, read_only=False)` 打开。
- 这类报表不要用 `read_only=True`。导出的 workbook 可能存在 sheet 维度异常，导致读取不完整。
- 本地公式型台账优先看缓存值，不要把公式文本当结果。
- 在当前 Windows 环境下，路径含中文时，优先进入目标目录后用相对路径跑 Python。

### 2A. 表格输出格式

- 导出飞书表、本地分析表和模板内表格时，首行整体居中。
- 名称类、类别类字符单元格统一居中，例如城区名、组织名、分类名。
- 数字单元格统一居中。
- 解释、备注、结论、行动类文本单元格统一靠左。
- 数字单元格统一使用千分位整数格式。
- 百分比单元格统一保留两位小数。

### 3. 按这个顺序组织分析

1. 先确认核心数字：
   - 经营性净现金流变动额
   - 收入下降总额及结构
   - 利润下降总额及结构
2. 用 [../sc-op-report-core/references/area-mapping.md](../sc-op-report-core/references/area-mapping.md) 做城区汇总。
3. 提取各部分的重点拖累项目。
4. 生成收入、利润的原因分类表。
5. 对金额较大的原因类别，在正文里补 `如：……` 的案例说明。

- 用 [scripts/extract_reason_tables.py](scripts/extract_reason_tables.py) 从飞书导出的工作簿里自动生成原因分类表和案例草稿。
- 如果任务是 `double_loss_inventory`，先用 [../sc-op-report-core/scripts/identify_double_loss_projects.py](../sc-op-report-core/scripts/identify_double_loss_projects.py) 识别双亏项目，再做城区汇总和明细表。
- 如果任务是 `double_loss_stoploss_report`，在双亏识别后继续跑 [../sc-op-report-core/scripts/compare_mgmt_subjects.py](../sc-op-report-core/scripts/compare_mgmt_subjects.py)，把两期管报的细分科目变化补进城区判断和项目明细。
- 双亏识别完成后，先检查 summary 里的 `match_rate`、`match_warning` 和未匹配项目清单；匹配率偏低时先纠正源文件，不直接写稿。
- 利润原因分类按“覆盖口径”理解，不是互斥分类；同一项目可能同时命中多个类别。
- 默认参数视为：
  - `separate_sh_rj_rs=true`
  - `area_mapping_mode=default`
  - `coordination_split=true`
- 如果用户明确给了额外映射文件，可加：
  - `area_mapping_override=<mapping-file>`

### 4. 按专题归因稿风格写稿

- 起草前先看 [../sc-op-report-core/references/common-style.md](../sc-op-report-core/references/common-style.md) 和 [../sc-op-report-core/references/issue-brief-style.md](../sc-op-report-core/references/issue-brief-style.md)。
- 默认章节顺序：
  - `一、整体判断`
  - `二、专项整体情况`
  - `三、城区汇总`
  - `四、共性原因`
  - `五、重点城区或重点项目分析`
- 如果是 `double_loss_stoploss_report`，改看 [references/double-loss-stoploss-style.md](references/double-loss-stoploss-style.md)，默认章节顺序为：
  - `一、整体盘点`
  - `二、城区汇总`
  - `三、按城区细分科目盘点`
  - `四、双亏组织明细`
- 除非用户明确要求，否则不要主动加：
  - 独立的 `口径说明`
  - `汇报建议口径`
  - `待补充事项`
  - AI 味很重的说明性章节
- 金额、项目名、章节名、城区名不要用行内代码格式。
- 关键数字和关键对象只用加粗。
- 原因分析里不能只给分类表；大额类别后面要跟具体案例。
- 总分式稿件优先先说主因，再分析前三严重城区或重点项目。

### 5. 安全回写飞书文档

- 如果没有目标文档，用 `docs +create` 新建。
- 如果是已有文档，优先用 `docs +update --mode replace_range` 做局部替换。
- 尽量保留文档标题，只替换正文。优先用 `--selection-by-title` 或较窄的 `--selection-with-ellipsis` 定位，不要默认用 `overwrite`。
- 更新后要再跑一次 `docs +fetch --format pretty`，确认：
  - 没有重复标题
  - 表格正常渲染
  - 正文没有误用反引号强调

## 校验清单

- 核心数字和工作簿取值一致。
- 城区汇总结果和当前归并规则一致。
- **上海睿家**、**上海睿商** 默认分开，除非用户明确要求汇总。
- 收入原因里有分类金额，也有大额类别案例。
- 利润原因里明确说明“覆盖金额不可横向加总”。
- 双亏止损类稿件里，城区判断必须同时带：
  - 当前利润和经营性净现金流状态
  - 两期管报的主要拖累科目
  - 至少一个代表项目
- 成稿读起来像内部经营分析会稿，不像方法说明。
- 飞书文档正文层级正确，且没有重复一级标题。

## 参考文件

- [references/report-style.md](references/report-style.md)
- [references/double-loss-stoploss-style.md](references/double-loss-stoploss-style.md)
- [references/area-mapping.md](references/area-mapping.md)
- [../sc-op-report-core/references/issue-brief-style.md](../sc-op-report-core/references/issue-brief-style.md)
- [../sc-op-report-core/references/area-mapping.md](../sc-op-report-core/references/area-mapping.md)
- [scripts/extract_reason_tables.py](scripts/extract_reason_tables.py)
