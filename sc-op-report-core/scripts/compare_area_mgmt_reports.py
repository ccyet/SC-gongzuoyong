from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook


AREA_MAPPING = {
    "上海睿家": "上海睿家",
    "上海睿商": "上海睿商",
    "上海": "上海",
    "南京城区": "苏州",
    "南京朗城": "南京朗城",
    "安徽城区": "安徽",
    "安徽北区": "安徽",
    "安徽南区": "安徽",
    "山东城区": "山东",
    "济宁城投": "山东",
    "苏州城区": "苏州",
    "苏州胜城": "苏州",
    "苏州长旅漕": "苏州",
    "浙锡城区": "浙锡",
    "泰州长城": "泰州",
    "楼宇无城区": "楼宇",
    "中和长城": "中和",
    "中和长城业务组": "中和",
    "上海浦原": "中和",
    "IFM事业部": "IFM",
    "华东大区职能部门": "职能部门",
    "华西大区职能部门": "职能部门",
}

SUMMARY_COLUMNS = {
    "revenue": 9,
    "operating_cost_total": 10,
    "impairment_loss": 1046,
    "profit_total": 1080,
}

COST_BUCKETS = {
    "labor_cost": {
        "label": "人工成本",
        "columns": [273],
    },
    "security_cleaning_greening": {
        "label": "三保成本",
        "columns": [298, 306, 318],
    },
    "maintenance_cost": {
        "label": "维保成本",
        "columns": [327],
    },
    "energy_cost": {
        "label": "公共能耗成本",
        "columns": [355],
    },
    "office_and_allocated_cost": {
        "label": "办公折摊及分摊成本",
        "columns": [360, 393, 398, 399, 400, 405, 406, 407],
    },
    "value_added_cost": {
        "label": "增值服务成本",
        "columns": [408],
    },
}

RAW_AREA_ORDER = [
    "上海睿家",
    "上海睿商",
    "上海",
    "南京",
    "安徽",
    "山东",
    "苏州",
    "浙锡",
    "泰州",
    "楼宇",
    "中和",
    "职能部门",
    "其他协同",
]


@dataclass
class RowMetrics:
    area: str
    revenue: float
    operating_cost_total: float
    impairment_loss: float
    profit_total: float
    buckets: dict[str, float]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="对两期管理报表按城区汇总收入、利润、减值和经营成本同比。")
    parser.add_argument("--current-workbook", required=True, help="当前期管报，例如 202603 管报。")
    parser.add_argument("--prior-workbook", required=True, help="去年同期管报，例如 202503 管报。")
    parser.add_argument(
        "--sheet-index",
        type=int,
        default=3,
        help="城区级明细 sheet 下标，默认 3（社商拆分至区域报表）。",
    )
    parser.add_argument(
        "--format",
        choices=("json", "markdown"),
        default="json",
        help="输出格式，默认 json。",
    )
    parser.add_argument(
        "--unit",
        choices=("yuan", "wan"),
        default="wan",
        help="输出单位，默认 wan（万元）。",
    )
    return parser.parse_args()


def num(value: object) -> float:
    if value in (None, ""):
        return 0.0
    return float(value)


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def mapped_area(raw_area: str) -> str:
    clean = normalize_text(raw_area)
    if any(keyword in clean for keyword in ("金融", "科技", "医疗")):
        return "IFM"
    if "浦原" in clean:
        return "中和"
    return AREA_MAPPING.get(clean, "其他协同")


def load_rows(path: Path, sheet_index: int) -> list[RowMetrics]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheet = workbook.worksheets[sheet_index]
    rows: list[RowMetrics] = []
    for raw in sheet.iter_rows(min_row=4, values_only=True):
        if not raw or normalize_text(raw[0]) == "" or normalize_text(raw[1]) == "":
            continue
        # 只取汇总行，避免把同一账套拆分到核算项目后的明细重复计入。
        if normalize_text(raw[2]) != "":
            continue
        raw_area = normalize_text(raw[6])
        if raw_area == "":
            continue
        rows.append(
            RowMetrics(
                area=mapped_area(raw_area),
                revenue=num(raw[SUMMARY_COLUMNS["revenue"] - 1]),
                operating_cost_total=num(raw[SUMMARY_COLUMNS["operating_cost_total"] - 1]),
                impairment_loss=num(raw[SUMMARY_COLUMNS["impairment_loss"] - 1]),
                profit_total=num(raw[SUMMARY_COLUMNS["profit_total"] - 1]),
                buckets={
                    bucket_key: round(sum(num(raw[column - 1]) for column in bucket["columns"]), 2)
                    for bucket_key, bucket in COST_BUCKETS.items()
                },
            )
        )
    return rows


def aggregate(rows: list[RowMetrics]) -> dict[str, dict[str, float]]:
    result: dict[str, dict[str, float]] = {}
    for row in rows:
        target = result.setdefault(
            row.area,
            {
                "revenue": 0.0,
                "operating_cost_total": 0.0,
                "impairment_loss": 0.0,
                "profit_total": 0.0,
                **{bucket_key: 0.0 for bucket_key in COST_BUCKETS},
            },
        )
        target["revenue"] += row.revenue
        target["operating_cost_total"] += row.operating_cost_total
        target["impairment_loss"] += row.impairment_loss
        target["profit_total"] += row.profit_total
        for bucket_key, bucket_value in row.buckets.items():
            target[bucket_key] += bucket_value

    for values in result.values():
        for key, value in list(values.items()):
            values[key] = round(value, 2)
    return result


def build_comparison(current: dict[str, dict[str, float]], prior: dict[str, dict[str, float]]) -> list[dict[str, object]]:
    areas = [area for area in RAW_AREA_ORDER if area in current or area in prior]
    for area in sorted(set(current) | set(prior)):
        if area not in areas:
            areas.append(area)

    comparison: list[dict[str, object]] = []
    for area in areas:
        current_values = current.get(area, {})
        prior_values = prior.get(area, {})
        row: dict[str, object] = {"area": area}
        for metric_key in ["revenue", "operating_cost_total", "impairment_loss", "profit_total", *COST_BUCKETS]:
            current_value = round(float(current_values.get(metric_key, 0.0)), 2)
            prior_value = round(float(prior_values.get(metric_key, 0.0)), 2)
            row[f"{metric_key}_current"] = current_value
            row[f"{metric_key}_prior"] = prior_value
            row[f"{metric_key}_diff"] = round(current_value - prior_value, 2)
        comparison.append(row)
    return comparison


def scale_rows(rows: list[dict[str, object]], unit: str) -> list[dict[str, object]]:
    if unit == "yuan":
        return rows
    scaled: list[dict[str, object]] = []
    for row in rows:
        item: dict[str, object] = {"area": row["area"]}
        for key, value in row.items():
            if key == "area":
                continue
            item[key] = round(float(value) / 10000.0, 2)
        scaled.append(item)
    return scaled


def describe_amount(value: float) -> str:
    return f"{value:,.2f}"


def render_markdown(rows: list[dict[str, object]]) -> str:
    lines = [
        "| 城区 | 收入 | 同比 | 利润 | 同比 | 资产减值损失 | 同比 | 经营成本 | 同比 | 人工 | 三保 | 维保 | 能耗 | 办公折摊及分摊 | 增值服务 |",
        "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
    ]
    for row in rows:
        lines.append(
            "| {area} | {revenue_current} | {revenue_diff} | {profit_total_current} | {profit_total_diff} | {impairment_loss_current} | {impairment_loss_diff} | {operating_cost_total_current} | {operating_cost_total_diff} | {labor_cost_current} | {security_cleaning_greening_current} | {maintenance_cost_current} | {energy_cost_current} | {office_and_allocated_cost_current} | {value_added_cost_current} |".format(
                area=row["area"],
                revenue_current=describe_amount(float(row["revenue_current"])),
                revenue_diff=describe_amount(float(row["revenue_diff"])),
                profit_total_current=describe_amount(float(row["profit_total_current"])),
                profit_total_diff=describe_amount(float(row["profit_total_diff"])),
                impairment_loss_current=describe_amount(float(row["impairment_loss_current"])),
                impairment_loss_diff=describe_amount(float(row["impairment_loss_diff"])),
                operating_cost_total_current=describe_amount(float(row["operating_cost_total_current"])),
                operating_cost_total_diff=describe_amount(float(row["operating_cost_total_diff"])),
                labor_cost_current=describe_amount(float(row["labor_cost_current"])),
                security_cleaning_greening_current=describe_amount(float(row["security_cleaning_greening_current"])),
                maintenance_cost_current=describe_amount(float(row["maintenance_cost_current"])),
                energy_cost_current=describe_amount(float(row["energy_cost_current"])),
                office_and_allocated_cost_current=describe_amount(float(row["office_and_allocated_cost_current"])),
                value_added_cost_current=describe_amount(float(row["value_added_cost_current"])),
            )
        )
    return "\n".join(lines)


def main() -> None:
    args = parse_args()
    current = aggregate(load_rows(Path(args.current_workbook), args.sheet_index))
    prior = aggregate(load_rows(Path(args.prior_workbook), args.sheet_index))
    comparison = scale_rows(build_comparison(current, prior), args.unit)
    payload = {
        "sheet_index": args.sheet_index,
        "unit": args.unit,
        "cost_bucket_labels": {bucket_key: bucket["label"] for bucket_key, bucket in COST_BUCKETS.items()},
        "rows": comparison,
    }
    if args.format == "markdown":
        print(render_markdown(comparison))
        return
    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
