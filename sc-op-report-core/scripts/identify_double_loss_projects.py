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


def normalize_area(area: str) -> str:
    text = (area or "").strip()
    if text.endswith("城区"):
        return text[:-2]
    return text


def is_exit_project(status: str) -> bool:
    return "撤场" in (status or "")


def load_profit_map(path: Path, sheet_index: int) -> dict[str, dict[str, float]]:
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[sheet_index]
    profit_map: dict[str, dict[str, float]] = {}
    for row in range(3, ws.max_row + 1):
        org = ws.cell(row, 1).value
        if not org:
            continue
        org_text = str(org).strip()
        current_profit = num(ws.cell(row, 6).value)
        prior_profit = num(ws.cell(row, 7).value)
        diff_profit = ws.cell(row, 9).value
        profit_map[org_text] = {
            "profit_2026_wan": round(current_profit, 2),
            "profit_2025_wan": round(prior_profit, 2),
            "profit_diff_wan": round(num(diff_profit) if diff_profit not in (None, "") else current_profit - prior_profit, 2),
        }
    return profit_map


def load_cashflow_rows(path: Path, sheet_index: int) -> list[dict[str, object]]:
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[sheet_index]
    rows: list[dict[str, object]] = []
    for row in range(3, ws.max_row + 1):
        org = ws.cell(row, 2).value
        if not org:
            continue
        org_text = str(org).strip()
        # 只保留项目行，跳过城区/财务汇总行。
        if not org_text.startswith("（"):
            continue
        rows.append(
            {
                "org": org_text,
                "code": str(ws.cell(row, 4).value).strip(),
                "area": normalize_area(str(ws.cell(row, 3).value or "")),
                "status": str(ws.cell(row, 5).value or "").strip(),
                "property": str(ws.cell(row, 6).value or "").strip(),
                "cashflow_202603_wan": to_wan(num(ws.cell(row, 7).value)),
                "cashflow_202503_wan": to_wan(num(ws.cell(row, 8).value)),
                "cashflow_diff_wan": to_wan(num(ws.cell(row, 9).value)),
                "cash_in_202603_wan": to_wan(num(ws.cell(row, 21).value)),
                "cash_out_202603_wan": to_wan(num(ws.cell(row, 24).value)),
            }
        )
    return rows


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


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="识别利润和经营性净现金流双亏项目。")
    parser.add_argument("--profit-workbook", required=True, help="利润源表 xlsx 路径，通常为飞书导出的项目利润表。")
    parser.add_argument("--cashflow-workbook", required=True, help="现金流底稿 xlsx 路径，通常为 C/D 类项目底稿。")
    parser.add_argument("--profit-sheet-index", type=int, default=5, help="利润 workbook 的 sheet 下标，默认 5（原数据）。")
    parser.add_argument("--cashflow-sheet-index", type=int, default=1, help="现金流 workbook 的 sheet 下标，默认 1（7.CD类项目）。")
    parser.add_argument("--output-prefix", required=True, help="输出前缀，如 tmp/double_loss。")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    output_prefix = Path(args.output_prefix)
    output_prefix.parent.mkdir(parents=True, exist_ok=True)

    profit_map = load_profit_map(Path(args.profit_workbook), args.profit_sheet_index)
    cashflow_rows = load_cashflow_rows(Path(args.cashflow_workbook), args.cashflow_sheet_index)
    detail_rows = build_detail_rows(profit_map, cashflow_rows)
    area_rows = build_area_summary(detail_rows)

    matched_orgs = {str(row["org"]) for row in detail_rows}
    summary = {
        "matched_project_count": len([row for row in cashflow_rows if str(row["org"]) in profit_map]),
        "double_loss_org_count": len(detail_rows),
        "total_profit_2026_wan": round(sum(float(row["profit_2026_wan"]) for row in detail_rows), 2),
        "total_cashflow_202603_wan": round(sum(float(row["cashflow_202603_wan"]) for row in detail_rows), 2),
        "matched_double_loss_orgs": sorted(matched_orgs),
    }

    write_csv(output_prefix.with_name(output_prefix.name + "_detail.csv"), detail_rows)
    write_csv(output_prefix.with_name(output_prefix.name + "_area_summary.csv"), area_rows)
    output_prefix.with_name(output_prefix.name + "_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    main()
