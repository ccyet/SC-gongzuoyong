# -*- coding: utf-8 -*-

"""识别利润与经营性净现金流双亏项目，并输出城区汇总与明细。"""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook


def num(value) -> float:
    if value in (None, ""):
        return 0.0
    return float(value)


def to_wan(value) -> float:
    return round(float(value) / 10000.0, 2)


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_area(area: str) -> str:
    text = normalize_text(area)
    if text.endswith("城区"):
        return text[:-2]
    return text


def is_exit_project(status: str) -> bool:
    return "撤场" in normalize_text(status)


def maybe_num(value) -> float | None:
    if value in (None, ""):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def workbook_sheets(path: Path):
    return load_workbook(path, data_only=True).worksheets


def score_profit_sheet(sheet) -> int:
    score = 0
    title = normalize_text(sheet.title)
    if any(keyword in title for keyword in ("利润", "项目", "原数据", "明细")):
        score += 8
    for row in range(3, min(sheet.max_row, 24) + 1):
        org = normalize_text(sheet.cell(row, 1).value)
        if not org:
            continue
        score += 1
        if any(sheet.cell(row, col).value not in (None, "") for col in (6, 7, 9)):
            score += 2
        if org.startswith("（"):
            score += 2
    return score


def score_cashflow_sheet(sheet) -> int:
    score = 0
    title = normalize_text(sheet.title)
    if any(keyword in title for keyword in ("C/D", "CD", "现金流")):
        score += 8
    for row in range(3, min(sheet.max_row, 24) + 1):
        org = normalize_text(sheet.cell(row, 2).value)
        if not org:
            continue
        score += 1
        if org.startswith("（"):
            score += 3
        if any(sheet.cell(row, col).value not in (None, "") for col in (7, 8, 9)):
            score += 2
    return score


def resolve_sheet(path: Path, sheet_index: int | None, sheet_name: str | None, role: str):
    sheets = workbook_sheets(path)
    if sheet_name:
        for sheet in sheets:
            if sheet.title == sheet_name:
                return sheet
        raise SystemExit(f"{role} workbook 中不存在工作表：{sheet_name}")

    if sheet_index is not None:
        if sheet_index < 0 or sheet_index >= len(sheets):
            raise SystemExit(f"{role} workbook 的 sheet 下标越界：{sheet_index}，当前共有 {len(sheets)} 个工作表。")
        return sheets[sheet_index]

    scorer = score_profit_sheet if role == "profit" else score_cashflow_sheet
    ranked = sorted(((scorer(sheet), sheet) for sheet in sheets), key=lambda item: item[0], reverse=True)
    if not ranked or ranked[0][0] <= 0:
        candidates = ", ".join(sheet.title for sheet in sheets)
        raise SystemExit(f"无法自动识别 {role} workbook 的工作表，可选工作表：{candidates}")
    return ranked[0][1]


def load_profit_map(path: Path, sheet_index: int | None, sheet_name: str | None) -> tuple[dict[str, dict[str, float]], str]:
    ws = resolve_sheet(path, sheet_index, sheet_name, role="profit")
    profit_map: dict[str, dict[str, float]] = {}
    for row in range(3, ws.max_row + 1):
        org_text = normalize_text(ws.cell(row, 1).value)
        if not org_text:
            continue
        current_profit = maybe_num(ws.cell(row, 6).value)
        prior_profit = maybe_num(ws.cell(row, 7).value)
        diff_profit = maybe_num(ws.cell(row, 9).value)
        if current_profit is None and prior_profit is None:
            continue
        profit_map[org_text] = {
            "profit_2026_wan": round(current_profit or 0.0, 2),
            "profit_2025_wan": round(prior_profit or 0.0, 2),
            "profit_diff_wan": round(diff_profit if diff_profit is not None else (current_profit or 0.0) - (prior_profit or 0.0), 2),
        }
    return profit_map, ws.title


def load_cashflow_rows(path: Path, sheet_index: int | None, sheet_name: str | None) -> tuple[list[dict[str, object]], str]:
    ws = resolve_sheet(path, sheet_index, sheet_name, role="cashflow")
    rows: list[dict[str, object]] = []
    for row in range(3, ws.max_row + 1):
        org_text = normalize_text(ws.cell(row, 2).value)
        if not org_text:
            continue
        # 只保留项目行，跳过城区/财务汇总行。
        if not org_text.startswith("（"):
            continue
        rows.append(
            {
                "org": org_text,
                "code": normalize_text(ws.cell(row, 4).value),
                "area": normalize_area(normalize_text(ws.cell(row, 3).value)),
                "status": normalize_text(ws.cell(row, 5).value),
                "property": normalize_text(ws.cell(row, 6).value),
                "cashflow_202603_wan": to_wan(num(ws.cell(row, 7).value)),
                "cashflow_202503_wan": to_wan(num(ws.cell(row, 8).value)),
                "cashflow_diff_wan": to_wan(num(ws.cell(row, 9).value)),
                "cash_in_202603_wan": to_wan(num(ws.cell(row, 21).value)),
                "cash_out_202603_wan": to_wan(num(ws.cell(row, 24).value)),
            }
        )
    return rows, ws.title


def split_cashflow_rows(
    profit_map: dict[str, dict[str, float]],
    cashflow_rows: list[dict[str, object]],
) -> tuple[list[dict[str, object]], list[dict[str, object]]]:
    matched: list[dict[str, object]] = []
    unmatched: list[dict[str, object]] = []
    for item in cashflow_rows:
        if str(item["org"]) in profit_map:
            matched.append(item)
        else:
            unmatched.append(item)
    return matched, unmatched


def build_detail_rows(
    profit_map: dict[str, dict[str, float]],
    cashflow_rows: list[dict[str, object]],
) -> list[dict[str, object]]:
    details: list[dict[str, object]] = []
    for item in cashflow_rows:
        org = str(item["org"])
        profit_info = profit_map.get(org)
        if not profit_info:
            continue
        if profit_info["profit_2026_wan"] >= 0 or float(item["cashflow_202603_wan"]) >= 0:
            continue
        details.append(
            {
                "area": item["area"],
                "org": org,
                "code": item["code"],
                "status": item["status"],
                "property": item["property"],
                "profit_2026_wan": profit_info["profit_2026_wan"],
                "profit_2025_wan": profit_info["profit_2025_wan"],
                "profit_diff_wan": profit_info["profit_diff_wan"],
                "cashflow_202603_wan": item["cashflow_202603_wan"],
                "cashflow_202503_wan": item["cashflow_202503_wan"],
                "cashflow_diff_wan": item["cashflow_diff_wan"],
                "cash_in_202603_wan": item["cash_in_202603_wan"],
                "cash_out_202603_wan": item["cash_out_202603_wan"],
            }
        )
    details.sort(key=lambda row: (str(row["area"]), float(row["cashflow_202603_wan"]), float(row["profit_2026_wan"])))
    return details


def build_area_summary(detail_rows: list[dict[str, object]]) -> list[dict[str, object]]:
    bucket: dict[str, dict[str, object]] = defaultdict(
        lambda: {
            "double_loss_org_count": 0,
            "profit_2026_wan": 0.0,
            "cashflow_202603_wan": 0.0,
            "cash_in_202603_wan": 0.0,
            "cash_out_202603_wan": 0.0,
            "stock_project_count": 0,
            "exit_project_count": 0,
        }
    )
    for row in detail_rows:
        area = str(row["area"])
        target = bucket[area]
        target["double_loss_org_count"] += 1
        target["profit_2026_wan"] += float(row["profit_2026_wan"])
        target["cashflow_202603_wan"] += float(row["cashflow_202603_wan"])
        target["cash_in_202603_wan"] += float(row["cash_in_202603_wan"])
        target["cash_out_202603_wan"] += float(row["cash_out_202603_wan"])
        if is_exit_project(str(row["status"])):
            target["exit_project_count"] += 1
        else:
            target["stock_project_count"] += 1

    summary_rows: list[dict[str, object]] = []
    for area, values in bucket.items():
        summary_rows.append(
            {
                "area": area,
                "double_loss_org_count": values["double_loss_org_count"],
                "profit_2026_wan": round(float(values["profit_2026_wan"]), 2),
                "cashflow_202603_wan": round(float(values["cashflow_202603_wan"]), 2),
                "cash_in_202603_wan": round(float(values["cash_in_202603_wan"]), 2),
                "cash_out_202603_wan": round(float(values["cash_out_202603_wan"]), 2),
                "stock_project_count": values["stock_project_count"],
                "exit_project_count": values["exit_project_count"],
            }
        )
    summary_rows.sort(key=lambda row: str(row["area"]))
    return summary_rows


def write_csv(path: Path, rows: list[dict[str, object]]) -> None:
    if not rows:
        path.write_text("", encoding="utf-8-sig")
        return
    with path.open("w", encoding="utf-8-sig", newline="") as fp:
        writer = csv.DictWriter(fp, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def build_summary(
    detail_rows: list[dict[str, object]],
    matched_cashflow_rows: list[dict[str, object]],
    unmatched_cashflow_rows: list[dict[str, object]],
    profit_sheet: str,
    cashflow_sheet: str,
) -> dict[str, object]:
    input_project_rows = len(matched_cashflow_rows) + len(unmatched_cashflow_rows)
    match_rate = round(len(matched_cashflow_rows) / input_project_rows, 4) if input_project_rows else None
    match_warning = None
    if match_rate is not None and match_rate < 0.3:
        match_warning = "利润源表与现金流底稿的项目匹配率偏低，先核对源文件类型、sheet 选择和组织名称口径。"

    matched_orgs = {str(row["org"]) for row in detail_rows}
    return {
        "profit_sheet": profit_sheet,
        "cashflow_sheet": cashflow_sheet,
        "input_project_rows": input_project_rows,
        "matched_project_count": len(matched_cashflow_rows),
        "unmatched_project_count": len(unmatched_cashflow_rows),
        "match_rate": match_rate,
        "match_warning": match_warning,
        "double_loss_org_count": len(detail_rows),
        "total_profit_2026_wan": round(sum(float(row["profit_2026_wan"]) for row in detail_rows), 2),
        "total_cashflow_202603_wan": round(sum(float(row["cashflow_202603_wan"]) for row in detail_rows), 2),
        "matched_double_loss_orgs": sorted(matched_orgs),
        "unmatched_project_org_preview": sorted(str(row["org"]) for row in unmatched_cashflow_rows)[:20],
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="识别利润和经营性净现金流双亏项目。")
    parser.add_argument("--profit-workbook", required=True, help="利润源表 xlsx 路径，通常为飞书导出的项目利润表。")
    parser.add_argument("--cashflow-workbook", required=True, help="现金流底稿 xlsx 路径，通常为 C/D 类项目底稿。")
    parser.add_argument("--profit-sheet-index", type=int, help="利润 workbook 的 sheet 下标。")
    parser.add_argument("--profit-sheet-name", help="利润 workbook 的 sheet 名称。")
    parser.add_argument("--cashflow-sheet-index", type=int, help="现金流 workbook 的 sheet 下标。")
    parser.add_argument("--cashflow-sheet-name", help="现金流 workbook 的 sheet 名称。")
    parser.add_argument("--output-prefix", required=True, help="输出前缀，如 tmp/double_loss。")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    output_prefix = Path(args.output_prefix)
    output_prefix.parent.mkdir(parents=True, exist_ok=True)

    profit_map, profit_sheet = load_profit_map(
        Path(args.profit_workbook),
        sheet_index=args.profit_sheet_index,
        sheet_name=args.profit_sheet_name,
    )
    cashflow_rows, cashflow_sheet = load_cashflow_rows(
        Path(args.cashflow_workbook),
        sheet_index=args.cashflow_sheet_index,
        sheet_name=args.cashflow_sheet_name,
    )
    matched_cashflow_rows, unmatched_cashflow_rows = split_cashflow_rows(profit_map, cashflow_rows)
    detail_rows = build_detail_rows(profit_map, matched_cashflow_rows)
    area_rows = build_area_summary(detail_rows)
    summary = build_summary(detail_rows, matched_cashflow_rows, unmatched_cashflow_rows, profit_sheet, cashflow_sheet)

    write_csv(output_prefix.with_name(output_prefix.name + "_detail.csv"), detail_rows)
    write_csv(output_prefix.with_name(output_prefix.name + "_area_summary.csv"), area_rows)
    write_csv(output_prefix.with_name(output_prefix.name + "_unmatched_cashflow_projects.csv"), unmatched_cashflow_rows)
    output_prefix.with_name(output_prefix.name + "_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    main()
