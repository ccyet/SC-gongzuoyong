from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook


REVENUE_RULES = [
    ("确认时点/核算差异", ["时间差", "同期", "确认", "推送错误", "冲销", "计提", "往期", "提前至", "手动进行调整", "入账方式变更", "未按时确认", "未完成收入推送"]),
    ("单价下调/核减", ["单价下调", "下调", "调减", "核减"]),
    ("合同流失/业务缩减", ["到期未续签", "未续签", "未中标", "退租", "丧失租赁权", "合同到期"]),
    ("收缴/空置/经营承压", ["空置", "出租出去小部分", "临时停车减少", "经营承压", "入驻面积减少"]),
    ("签约/推送/确认滞后", ["未签订完毕", "未按时确认", "未完成收入推送"]),
]

PROFIT_RULES = [
    ("人工、分包、能耗、维保等成本上升", ["人工成本", "成本上升", "能耗", "维保", "办公费用增加", "保洁成本", "秩序成本", "园艺成本", "服务费", "合作方的费用"]),
    ("坏账/减值计提增加", ["坏账", "资产减值", "减值损失", "减值较同期上升"]),
    ("收入下滑传导", ["收入减少", "收入下降", "导致利润下滑", "导致利润同比下降", "利润率同比下降", "利润总额下降", "利润下降"]),
    ("核算口径/同期基数差异", ["同期", "冲销", "模板", "数值差异", "往年", "去年同期未计算", "提前至25年12月", "收费云转B端"]),
]


@dataclass
class StockRow:
    org: str
    revenue_diff: float
    profit_diff: float
    revenue_reason: str
    profit_reason: str


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="从飞书导出的经营分析 workbook 中抽取收入、利润原因分类表及案例草稿。"
    )
    parser.add_argument("workbook", help="导出的 xlsx 文件路径")
    parser.add_argument("--examples", type=int, default=2, help="每个分类保留的案例数")
    return parser.parse_args()


def to_float(value: object) -> float:
    if value is None or value == "":
        return 0.0
    return float(value)


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def short_reason(text: str, limit: int = 48) -> str:
    cleaned = " ".join(text.replace("\n", " ").split())
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[: limit - 1] + "…"


def load_stock_rows(path: Path) -> list[StockRow]:
    workbook = load_workbook(path, data_only=True, read_only=False)
    sheet = None
    for candidate in workbook.worksheets:
        if "存量" in candidate.title and "下降明细" in candidate.title:
            sheet = candidate
            break
    if sheet is None:
        raise SystemExit("未找到包含“存量”和“下降明细”的工作表。")

    rows: list[StockRow] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        org = normalize_text(row[0] if len(row) > 0 else "")
        if not org:
            continue
        revenue_2026 = to_float(row[1] if len(row) > 1 else 0)
        revenue_last = to_float(row[2] if len(row) > 2 else 0)
        profit_2026 = to_float(row[5] if len(row) > 5 else 0)
        profit_last = to_float(row[6] if len(row) > 6 else 0)
        rows.append(
            StockRow(
                org=org,
                revenue_diff=round(revenue_2026 - revenue_last, 2),
                profit_diff=round(profit_2026 - profit_last, 2),
                revenue_reason=normalize_text(row[9] if len(row) > 9 else ""),
                profit_reason=normalize_text(row[10] if len(row) > 10 else ""),
            )
        )
    return rows


def matches_any(text: str, keywords: Iterable[str]) -> bool:
    return any(keyword in text for keyword in keywords)


def build_examples(rows: list[StockRow], diff_attr: str, reason_attr: str, examples: int) -> str:
    if not rows:
        return "无"
    ordered = sorted(rows, key=lambda item: getattr(item, diff_attr))[:examples]
    rendered = []
    for row in ordered:
        reason = short_reason(getattr(row, reason_attr))
        rendered.append(f"**{row.org}**（{getattr(row, diff_attr):.2f}万元，{reason}）")
    return "如：" + "；".join(rendered) + "。"


def revenue_table(rows: list[StockRow], examples: int) -> str:
    lines = [
        "### 收入原因分类（存量项目）",
        "",
        "| 原因类别 | 项目数 | 拖累金额 | 典型说明 |",
        "| --- | ---: | ---: | --- |",
    ]

    matched_ids: set[int] = set()
    for label, keywords in REVENUE_RULES:
        indexed = [
            (idx, row)
            for idx, row in enumerate(rows)
            if row.revenue_diff < 0 and row.revenue_reason not in {"", "/"} and matches_any(row.revenue_reason, keywords)
        ]
        matched = [row for _, row in indexed]
        total = round(sum(row.revenue_diff for row in matched), 2)
        lines.append(f"| {label} | {len(matched)} | {total:.2f} | {build_examples(matched, 'revenue_diff', 'revenue_reason', examples)} |")
        matched_ids.update(idx for idx, _ in indexed)

    unspecified = [row for row in rows if row.revenue_diff < 0 and row.revenue_reason in {"", "/"}]
    lines.append(
        f"| 未说明 | {len(unspecified)} | {sum(row.revenue_diff for row in unspecified):.2f} | 原表未填写具体原因，需逐项补充。 |"
    )

    other = [
        row
        for idx, row in enumerate(rows)
        if row.revenue_diff < 0 and row.revenue_reason not in {"", "/"} and idx not in matched_ids
    ]
    lines.append(
        f"| 其他 | {len(other)} | {sum(row.revenue_diff for row in other):.2f} | {build_examples(other, 'revenue_diff', 'revenue_reason', examples)} |"
    )
    return "\n".join(lines)


def profit_table(rows: list[StockRow], examples: int) -> str:
    lines = [
        "### 利润共性原因（存量项目）",
        "",
        "| 共性原因 | 涉及项目数 | 覆盖拖累金额 | 典型说明 |",
        "| --- | ---: | ---: | --- |",
    ]

    for label, keywords in PROFIT_RULES:
        matched = [
            row
            for row in rows
            if row.profit_diff < 0 and row.profit_reason not in {"", "/"} and matches_any(row.profit_reason, keywords)
        ]
        total = round(sum(row.profit_diff for row in matched), 2)
        lines.append(f"| {label} | {len(matched)} | {total:.2f} | {build_examples(matched, 'profit_diff', 'profit_reason', examples)} |")

    lines.extend(
        [
            "",
            "上述“覆盖拖累金额”为共性因素覆盖口径，同一项目可能同时命中多个因素，因此金额不作横向加总。",
        ]
    )
    return "\n".join(lines)


def main() -> None:
    args = parse_args()
    rows = load_stock_rows(Path(args.workbook))
    print(revenue_table(rows, args.examples))
    print()
    print(profit_table(rows, args.examples))


if __name__ == "__main__":
    main()
