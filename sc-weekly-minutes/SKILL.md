---
name: sc-weekly-minutes
description: Compile weekly 华东大区业务管理委员会（SC）会议议题与纪要 from Feishu Minutes/Docs and source attachments into a formal DOCX meeting memo, preserving the SC纪要 house style, including bold labels, issue headings, header date, and footer signature area.
---

# 华东 SC 周会纪要

用于把本周 SC 会议妙记、飞书导出文档、邮件附件或议题汇总表整理成正式《华东大区业务管理委员会（SC）会议纪要》。

## 固定版式

- 标题：`华东大区业务管理委员会（SC）会议纪要`，居中，仿宋，加粗。
- 编号：`CCPGHDSC-2026-待编号`，居中，仿宋，加粗；用户给出编号时替换。
- 会议要素：时间、地点、参加人员、列席人员、记录人。
- 每个议题按以下小标题组织：
  - `决议背景：`
  - `决议事项：`
  - `城区决议：`
  - 会议意见/结论段
  - `*该议题抄送...`
- 小标题和重点结论、金额、折扣、通过/暂缓意见要加粗。
- 会议意见段使用区别于正文的样式，内容必须来自妙记或明确来源，不编造最终决议。

## 页眉页脚规则

- 页眉：所有页统一输入会议日期，格式为 `时间：YYYY年MM月DD日`。
- 页脚：所有页脚距离底部 `3cm`。
- 页脚内容：先加一条分割线，下一行输入 `签字区：`。
- 为避免页脚压住正文，正文底部页边距要留足，建议 `4.2cm`；页脚距底部仍保持 `3cm`。

## 编制流程

1. 从用户给出的飞书妙记、导出文档、附件、汇总表中提取实际上会议题。
2. 对照妙记确认每个议题的会议结论：通过、原则通过、暂缓、退回补充、按授权流程处理等。
3. 按固定版式生成 DOCX；不要只输出在线飞书正文，因为页眉页脚需要 DOCX 版式承载。
4. 生成后必须渲染页面检查：标题、页眉、页脚、签字区、分割线、正文不重叠。
5. 如需上传飞书，优先上传 DOCX 文件以保留页眉页脚；在线导入为 docx 可能无法完整呈现 Word 页眉页脚。

## 推荐脚本

生成或整理 DOCX 后，运行：

```bash
python scripts/apply_sc_minutes_layout.py <docx路径>
```

脚本会自动从正文 `时间：YYYY年MM月DD日` 提取会议日期，并应用统一页眉页脚。
