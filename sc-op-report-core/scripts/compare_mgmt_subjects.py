# -*- coding: utf-8 -*-

"""对双亏项目做两期管报细分科目对比，输出城区与项目级拖累项。"""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook


SUBJECTS = [
    {"index": 16, "label": "基础管理费收入", "kind": "revenue"},
    {"index": 19, "label": "未确认管理费收入", "kind": "revenue"},
    {"index": 32, "label": "停车场管理服务收入", "kind": "revenue"},
    {"index": 48, "label": "园区空间管理服务收入", "kind": "revenue"},
    {"index": 53, "label": "园区公共服务收入", "kind": "revenue"},
    {"index": 60, "label": "生活垃圾清运收入", "kind": "revenue"},
    {"index": 61, "label": "装修垃圾清运收入", "kind": "revenue"},
    {"index": 62, "label": "充电收入", "kind": "revenue"},
    {"index": 175, "label": "物业社商咨询服务收入", "kind": "revenue"},
    {"index": 176, "label": "物业社商特约服务收入", "kind": "revenue"},
    {"index": 178, "label": "物业社商食堂餐饮收入", "kind": "revenue"},
    {"index": 272, "label": "人工成本", "kind": "cost"},
    {"index": 276, "label": "人工成本-加班工资", "kind": "cost"},
    {"index": 284, "label": "人工成本-过节费", "kind": "cost"},
    {"index": 289, "label": "人工成本-辞退福利", "kind": "cost"},
    {"index": 291, "label": "人工成本-社保", "kind": "cost"},
    {"index": 297, "label": "秩序服务成本", "kind": "cost"},
    {"index": 305, "label": "保洁成本", "kind": "cost"},
    {"index": 313, "label": "生活垃圾处理成本", "kind": "cost"},
    {"index": 317, "label": "绿化园艺成本", "kind": "cost"},
    {"index": 320, "label": "绿植租摆成本", "kind": "cost"},
    {"index": 328, "label": "电梯维保成本", "kind": "cost"},
    {"index": 329, "label": "电梯分包成本", "kind": "cost"},
    {"index": 354, "label": "公共能耗成本", "kind": "cost"},
    {"index": 359, "label": "项目办公成本", "kind": "cost"},
    {"index": 387, "label": "项目办公成本-咨询顾问费", "kind": "cost"},
    {"index": 391, "label": "项目办公成本-其他办公成本", "kind": "cost"},
    {"index": 399, "label": "管理费用分摊成本", "kind": "cost"},
    {"index": 405, "label": "食堂餐饮成本", "kind": "cost"},
    {"index": 407, "label": "增值服务成本", "kind": "cost"},
    {"index": 630, "label": "装修垃圾清运成本", "kind": "cost"},
    {"index": 678, "label": "社区商务成本-充电服务", "kind": "cost"},
    {"index": 692, "label": "物业社商成本", "kind": "cost"},
    {"index": 694, "label": "物业社商特约服务成本", "kind": "cost"},
    {"index": 701, "label": "物业社商食堂餐饮成本", "kind": "cost"},
    {"index": 870, "label": "销售费用", "kind": "cost"},
    {"index": 942, "label": "管理费用", "kind": "cost"},
    {"index": 998, "label": "管理费用-咨询顾问费", "kind": "cost"},
    {"index": 1012, "label": "财务费用", "kind": "cost"},
    {"index": 1045, "label": "资产减值损失", "kind": "cost"},
]

SUMMARY_INDEXES = {
    "revenue_total": 8,
    "cost_total": 9,
    "profit_total": 1079,
}


def num(value) -> float:
    if value in (None, ""):
        return 0.0
    return float(value)


def to_wan(value) -> float:
    return round(float(value) / 10000.0, 2)


def load_detail_rows(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as fp:
        return list(csv.DictReader(fp))


def load_sheet_rows(path: Path, sheet_index: int) -> tuple[dict[str, list[object]], dict[str, str]]:
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[sheet_index]
    rows: dict[str, list[object]] = {}
    company_to_code: dict[str, str] = {}
    for row in range(4, ws.max_row + 1):
        code = ws.cell(row, 1).value
        company = ws.cell(row, 2).value
        if not code or not company:
            continue
        code_text = str(code).strip()
        company_text = str(company).strip()
        rows[code_text] = [ws.cell(row, col).value for col in range(1, ws.max_column + 1)]
        company_to_code[company_text] = code_text
    return rows, company_to_code


def build_project_analysis(
    detail_rows: list[dict[str, str]],
    prior_rows: dict[str, list[object]],
    current_rows: dict[str, list[object]],
    company_to_code: dict[str, str],
    max_subjects: int,
) -> list[dict[str, object]]:
    projects: list[dict[str, object]] = []
    for detail in detail_rows:
        code = (detail.get("code") or "").strip()
        if not code:
            code = company_to_code.get((detail.get("org") or "").strip(), "")
        if not code or code not in prior_rows or code not in current_rows:
            continue

        row_prior = prior_rows[code]
        row_current = current_rows[code]
        adverse_items: list[dict[str, float | str]] = []
        favorable_items: list[dict[str, float | str]] = []

        for subject in SUBJECTS:
            idx = subject["index"]
            delta = num(row_current[idx]) - num(row_prior[idx])
            impact = -delta if subject["kind"] == "revenue" else delta
            if impact > 0.01:
                adverse_items.append(
                    {
                        "label": subject["label"],
                        "delta_wan": to_wan(delta),
                        "impact_wan": to_wan(impact),
                    }
                )
            elif impact < -0.01:
                favorable_items.append(
                    {
                        "label": subject["label"],
                        "delta_wan": to_wan(delta),
                        "impact_wan": to_wan(-impact),
                    }
                )

        adverse_items.sort(key=lambda item: float(item["impact_wan"]), reverse=True)
        favorable_items.sort(key=lambda item: float(item["impact_wan"]), reverse=True)

        projects.append(
            {
                "code": code,
                "area": detail["area"],
                "org": detail["org"],
                "status": detail["status"],
                "property": detail["property"],
                "profit_2026_wan": float(detail["profit_2026_wan"]),
                "profit_diff_wan": float(detail["profit_diff_wan"]),
                "cashflow_202603_wan": float(detail["cashflow_202603_wan"]),
                "cashflow_diff_wan": float(detail["cashflow_diff_wan"]),
                "revenue_delta_wan": to_wan(num(row_current[SUMMARY_INDEXES["revenue_total"]]) - num(row_prior[SUMMARY_INDEXES["revenue_total"]])),
                "cost_delta_wan": to_wan(num(row_current[SUMMARY_INDEXES["cost_total"]]) - num(row_prior[SUMMARY_INDEXES["cost_total"]])),
                "profit_delta_from_mgmt_wan": to_wan(num(row_current[SUMMARY_INDEXES["profit_total"]]) - num(row_prior[SUMMARY_INDEXES["profit_total"]])),
                "top_adverse": adverse_items[:max_subjects],
                "top_favorable": favorable_items[:max_subjects],
            }
        )
    return projects


def build_area_summary(projects: list[dict[str, object]], max_subjects: int) -> list[dict[str, object]]:
    area_subjects: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
    area_projects: dict[str, list[dict[str, object]]] = defaultdict(list)
    for project in projects:
        area = str(project["area"])
        area_projects[area].append(project)
        for item in project["top_adverse"]:
            area_subjects[area][str(item["label"])] += float(item["impact_wan"])

    areas: list[dict[str, object]] = []
    for area, project_rows in area_projects.items():
        subject_ranking = sorted(
            [{"label": label, "impact_wan": round(impact, 2)} for label, impact in area_subjects[area].items()],
            key=lambda item: float(item["impact_wan"]),
            reverse=True,
        )
        areas.append(
            {
                "area": area,
                "top_projects_by_cashflow": [
                    {
                        "code": str(item["code"]),
                        "org": str(item["org"]),
                        "profit_2026_wan": float(item["profit_2026_wan"]),
                        "cashflow_202603_wan": float(item["cashflow_202603_wan"]),
                    }
                    for item in sorted(project_rows, key=lambda row: float(row["cashflow_202603_wan"]))[:3]
                ],
                "top_projects_by_profit": [
                    {
                        "code": str(item["code"]),
                        "org": str(item["org"]),
                        "profit_2026_wan": float(item["profit_2026_wan"]),
                        "cashflow_202603_wan": float(item["cashflow_202603_wan"]),
                    }
                    for item in sorted(project_rows, key=lambda row: float(row["profit_2026_wan"]))[:3]
                ],
                "top_subject_impacts": subject_ranking[:max_subjects],
            }
        )
    areas.sort(key=lambda item: str(item["area"]))
    return areas


def write_csv(path: Path, rows: list[dict[str, object]]) -> None:
    if not rows:
        path.write_text("", encoding="utf-8-sig")
        return
    with path.open("w", encoding="utf-8-sig", newline="") as fp:
        writer = csv.DictWriter(fp, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def flatten_project_impacts(projects: list[dict[str, object]]) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    for project in projects:
        for item in project["top_adverse"]:
            rows.append(
                {
                    "area": project["area"],
                    "code": project["code"],
                    "org": project["org"],
                    "status": project["status"],
                    "property": project["property"],
                    "direction": "adverse",
                    "subject": item["label"],
                    "delta_wan": item["delta_wan"],
                    "impact_wan": item["impact_wan"],
                }
            )
        for item in project["top_favorable"]:
            rows.append(
                {
                    "area": project["area"],
                    "code": project["code"],
                    "org": project["org"],
                    "status": project["status"],
                    "property": project["property"],
                    "direction": "favorable",
                    "subject": item["label"],
                    "delta_wan": item["delta_wan"],
                    "impact_wan": item["impact_wan"],
                }
            )
    return rows


def flatten_area_impacts(areas: list[dict[str, object]]) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    for area in areas:
        for item in area["top_subject_impacts"]:
            rows.append(
                {
                    "area": area["area"],
                    "subject": item["label"],
                    "impact_wan": item["impact_wan"],
                }
            )
    return rows


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="对双亏项目做两期管报细分科目对比。")
    parser.add_argument("--detail-csv", required=True, help="双亏识别脚本输出的 detail.csv。")
    parser.add_argument("--current-workbook", required=True, help="当前期管报 xlsx 路径。")
    parser.add_argument("--prior-workbook", required=True, help="上年同期或对比期管报 xlsx 路径。")
    parser.add_argument("--sheet-index", type=int, default=4, help="项目报表 sheet 下标，默认 4（社商拆分至项目报表）。")
    parser.add_argument("--output-prefix", required=True, help="输出前缀，如 tmp/double_loss。")
    parser.add_argument("--max-subjects", type=int, default=6, help="每个项目和城区保留的主要科目数量。")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    output_prefix = Path(args.output_prefix)
    output_prefix.parent.mkdir(parents=True, exist_ok=True)

    detail_rows = load_detail_rows(Path(args.detail_csv))
    prior_rows, _ = load_sheet_rows(Path(args.prior_workbook), args.sheet_index)
    current_rows, company_to_code = load_sheet_rows(Path(args.current_workbook), args.sheet_index)

    projects = build_project_analysis(detail_rows, prior_rows, current_rows, company_to_code, args.max_subjects)
    areas = build_area_summary(projects, args.max_subjects)
    analysis = {"projects": projects, "areas": areas}

    output_prefix.with_name(output_prefix.name + "_mgmt_analysis.json").write_text(
        json.dumps(analysis, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    write_csv(output_prefix.with_name(output_prefix.name + "_project_subject_impacts.csv"), flatten_project_impacts(projects))
    write_csv(output_prefix.with_name(output_prefix.name + "_area_subject_summary.csv"), flatten_area_impacts(areas))
    print(json.dumps({"project_count": len(projects), "area_count": len(areas)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
