# SC 工作技能包复核与开发计划

## 本轮结论

- 现有 7 个 skills 的分工清晰，报告类型边界基本完整。
- 城区映射、模板保护、专题写法这三块已经具备稳定基线。
- 当前最主要的风险集中在源文件选择、脚本诊断反馈、日报/任务令来源缺失标注，以及月报增强模式下缺失数据不应被替代填报。

## 已复核的工作区背景

当前 `SC办公室-2026` 目录中的资料大致分为 4 类：

- 经营分析与管理报表
- 目标责任、预算差异、绩效拆解
- 战略研讨与年度规划
- 专项事项与合同材料

其中后续最常复用的源文件是：

- 各月 `管理报表*.xlsx`
- `202603月结累计数据-经营举措底稿.xlsx`
- 两份 `华东预算目标差异` 文件
- `城区净现金流目标测算-0304.xlsx`
- 各城区目标责任书、底线承诺书、绩效拆解表

详细背景已沉淀到：

- `sc-op-report-core/references/current-workspace-background.md`

## 对现有 skills 的评价

### 1. `sc-op-report-core`

优点：

- 通用规则覆盖了报告类型选择、城区映射、模板保护和双亏流程。
- 参考文件拆分合理，后续扩展成本低。

不足：

- 之前缺少与当前工作区绑定的背景参考。
- 双亏脚本默认依赖固定 sheet 下标，换文件时容易拿错源。

### 2. `sc-op-analysis-report`

优点：

- 专题归因、双亏盘点、止损汇报的结构清楚。
- 对写法和飞书回写边界约束明确。

不足：

- 源文件兼容性依赖人工判断，缺少对低匹配率场景的显式拦截和提示。
- 原因分类脚本仍以固定列位为主，对表头变化敏感。

### 3. `sc-op-monthly-review-report`

优点：

- 模板保护约束清晰。
- 只填表和补说明的边界定义准确。
- 已沉淀月度经营复盘增强模式：整体复盘先完整列示城区，穿透分析再筛选重点城区和项目。
- 已明确亏损、同比下滑类项目穿透清单默认剔除楼宇相关项目；收缴率模块只有在提供明确收缴率数据时保留。

不足：

- 还没有把“当前工作区有哪些固定源表可直接拿来填报”前置给模型。
- 结构校验脚本针对 Markdown 快照有效，对原始数据源侧的诊断较弱。
- 收缴率等非固定来源指标仍依赖输入侧显式提供数据，缺失时只能留空或省略。

### 4. `sc-op-strategy-workshop-report`

优点：

- 关键目标、差距举措、工作计划三段式足够实用。
- 与月报、专题稿边界清楚。

不足：

- 与战略相关的本地素材和现有模板之间还没有形成明确索引。

## 本轮已完成的改进

### 1. 增加当前工作区背景参考

新增：

- `sc-op-report-core/references/current-workspace-background.md`

作用：

- 固化当前目录下的资料分层
- 标明高频源文件
- 提醒报告期、组织命名和口径风险

### 2. 补强双亏识别脚本

更新：

- `sc-op-report-core/scripts/identify_double_loss_projects.py`

新增能力：

- 支持按 sheet 名称指定源表
- 未指定时自动识别更可能的工作表
- 输出未匹配现金流项目清单
- 在 summary 中输出匹配率和低匹配率提示

### 3. 补强双亏管报对比脚本

更新：

- `sc-op-report-core/scripts/compare_mgmt_subjects.py`

新增能力：

- 支持按 sheet 名称指定项目报表
- 未指定时自动识别项目级工作表
- 输出被跳过项目及原因
- 在 summary 中给出 skipped 统计

### 4. 回写技能说明

已更新以下文档引用和使用顺序：

- `README.md`
- `sc-op-report-core/SKILL.md`
- `sc-op-analysis-report/SKILL.md`
- `sc-op-monthly-review-report/SKILL.md`
- `sc-op-strategy-workshop-report/SKILL.md`
- `sc-daily-work-report/SKILL.md`
- `shell-doc-cli-hygiene/SKILL.md`

### 5. 补强月度复盘增强模式

更新：

- `sc-op-monthly-review-report/SKILL.md`
- `sc-op-report-core/references/monthly-review-style.md`
- `sc-op-report-core/scripts/build_monthly_diagnosis_pack.py`

新增规则：

- 亏损项目、利润同比下滑、收入同比下滑、净现金流同比下滑等项目穿透清单默认剔除楼宇相关项目。
- 楼宇仍可保留在城区整体复盘表或单独楼宇专题中。
- 收缴率模块只有在提供明确收缴率字段、sheet 或数据时保留；未提供时留空或省略，不用回款说明替代。
- 原因摘要、结果下降原因和回款影响说明不得用“…”截断；生成器保留完整文本，报告中通过换行控制可读性。
- 正式报告不得出现“。；”“：；”“；；”“，；”“；。”等连续错误标点，生成器先做标点规整。

### 6. 新增日报与任务令技能

新增：

- `sc-daily-work-report/SKILL.md`
- `sc-daily-work-report/agents/openai.yaml`

沉淀规则：

- 用户未指定日期时，按 `Asia/Shanghai` 当天 `00:00` 至执行时刻取数。
- 默认读取飞书妙记、邮件、蓝丰相关 IM 三类来源。
- 来源读取不到时明确写“无当天记录”“无权限”或“未读取到”，不允许用其他来源替代。
- 日报默认输出 `数据读取结果 -> 今日主要进展 -> 风险/阻塞/待决策事项 -> 次日 OGSM-T 待办`。
- 次日待办、周任务令和转录任务单默认写成下属可执行清单，包含责任人、协作方、下一步动作、交付物、验收标准和待确认问题。
- 转录生成材料前先做术语和称呼纠错，默认纠正 `住小率 -> 收缴率`、`天和景园 -> 天和锦园`。
- 自动化日报成功后，结果追加到 `/Users/a1234/.codex/automations/automation-3/memory.md`，并对飞书文档/表格做回读验证。

### 7. 补强飞书 CLI 与正式报告防错规则

更新：

- `shell-doc-cli-hygiene/SKILL.md`
- `shell-doc-cli-hygiene/agents/openai.yaml`
- `sc-op-report-core/references/common-style.md`
- `sc-op-report-core/SKILL.md`

新增规则：

- 当前工作区优先使用 repo-local `tools/lark-cli-local/package/bin/lark-cli`。
- `/wiki/` 链接先解析真实对象类型，若是 `sheet` 切到 `sheets +info/+read`。
- `mail +triage` 先看本地 schema，稳定使用 `time_range`。
- repo-local `lark-cli` 升级后必须执行 `update --json` 与 `update --check --json`，直到 `skills_status.in_sync: true`。
- 正式报告默认不写“来源说明”“数据口径”“建议”“应”“需跟进”“下一步安排”等说明性或建议性表达。

## 后续开发计划

### P1. 源文件识别标准化

目标：

- 让不同月份、不同导出模板下的管理报表和底稿都能稳定识别。

建议动作：

- 为高频 workbook 建立“文件画像”规则
- 用表头识别替代更多固定列位
- 把工作表自动识别逻辑抽成共享模块

### P2. 经营指标抽取标准化

目标：

- 把收入、利润、现金流、预算差额、绩效指标统一到同一套字段名。

建议动作：

- 建统一字段字典
- 建统一组织名称清洗规则
- 给各类报表补指标口径映射

### P3. 报告编制流程化

目标：

- 从“先取数，再分析，再写稿”走到半自动流水线。

建议动作：

- 增加任务入口参数模板
- 固定中间产物命名
- 把摘要、表格、正文分层输出

### P4. 测试与回归样本

目标：

- 每次改脚本后可以快速确认没有破坏既有口径。

建议动作：

- 用脱敏样例做最小 smoke tests
- 针对双亏、月报、预算差异各保留 1 到 2 组基准样本

## 当前建议的使用原则

- 先确认报告期，再选源文件。
- 先确认模板类型，再选 skill。
- 双亏流程先看匹配率，再决定是否继续写稿。
- 遇到新组织、新口径或新模板，先补规则，再出结论。
