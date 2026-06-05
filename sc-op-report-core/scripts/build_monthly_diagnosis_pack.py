from __future__ import annotations

import argparse
import json
import re
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


CITY_EXCLUDE_KEYWORDS = ("IFM", "中和", "职能", "其他协同", "金融", "科技", "医疗", "浦原")
SUMMARY_CITY_VALUES = {"#N/A", "", "总计", None}
NO_BUILDING_PROJECT_LIST_METRICS = {"revenue_yoy", "profit_yoy"}


@dataclass
class CityMetric:
    city: str
    revenue_actual: float
    revenue_target: float
    revenue_prior: float
    revenue_target_gap: float
    revenue_yoy_gap: float
    revenue_yoy_rate: float | None
    profit_actual: float
    profit_target: float
    profit_prior: float
    profit_target_gap: float
    profit_yoy_gap: float
    profit_yoy_rate: float | None


@dataclass
class ProjectMetric:
    project_code: str
    project_name: str
    city: str
    project_type: str
    revenue_actual: float
    revenue_target: float
    revenue_prior: float
    revenue_target_gap: float
    revenue_yoy_gap: float
    revenue_yoy_rate: float | None
    profit_actual: float
    profit_target: float
    profit_prior: float
    profit_target_gap: float
    profit_yoy_gap: float
    profit_yoy_rate: float | None
    loss_reason: str
    revenue_target_reason: str
    profit_target_reason: str
    revenue_yoy_reason: str
    profit_yoy_reason: str


@dataclass
class CashMetric:
    project_name: str
    city: str
    project_code: str
    subject: str
    current: float
    prior: float
    yoy_gap: float
    yoy_rate: float | None
    reason: str
    action: str


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成月度经营复盘增强模式统一诊断底稿。")
    parser.add_argument("workbook", help="城区板经营分析 workbook")
    parser.add_argument("--output-dir", default="tmp/monthly_diagnosis", help="输出目录")
    parser.add_argument("--top", type=int, default=3, help="每个模块保留的城区或项目数量")
    return parser.parse_args()


def to_float(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, str):
        value = value.replace(",", "").replace("%", "").strip()
        if value == "":
            return 0.0
    return float(value)


def to_rate(value: Any) -> float | None:
    if value is None or value == "":
        return None
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        if text.endswith("%"):
            return float(text[:-1]) / 100
        return float(text)
    return float(value)


def text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def norm_city(value: Any, project_name: Any = "") -> str:
    project_text = text(project_name)
    if "（南京朗城）" in project_text or "(南京朗城)" in project_text:
        return "南京朗城"
    raw = text(value)
    mapping = {
        "上海睿家城区": "上海睿家",
        "上海睿商城区": "上海睿商",
        "苏州胜城": "苏州城区",
        "苏州长旅漕": "苏州城区",
        "楼宇无城区": "楼宇",
        "泰州长城": "泰州城区",
        "南京城区": "苏州城区",
        "南京朗城": "南京朗城",
        "上海浦原": "中和",
        "IFM事业部": "IFM",
        "中核中信事业部": "中和",
        "金地长城": "其他协同",
        "兴化长城": "其他协同",
        "院校": "其他协同",
    }
    for key in ("金融", "科技", "医疗"):
        if key in raw:
            return "IFM"
    if "浦原" in raw:
        return "中和"
    return mapping.get(raw, raw)


def include_city(city: str) -> bool:
    if city in SUMMARY_CITY_VALUES:
        return False
    return not any(keyword in city for keyword in CITY_EXCLUDE_KEYWORDS)


def is_org_summary_project(name: str, code: str) -> bool:
    normalized = name.replace(" ", "")
    if not normalized:
        return True
    if normalized in {
        "安徽城区-财务",
        "苏州城区",
        "南京城区",
        "山东城区",
        "浙锡城区",
        "泰州城区",
        "上海睿家城区",
        "上海睿商城区",
    }:
        return True
    if normalized.endswith("城区-财务") or normalized.endswith("区域公司本部"):
        return True
    if code.lower() in {"ahnq", "suzhou", "nanjing", "shdq", "shrscq"}:
        return True
    return False


def reason_category(reason: str) -> str:
    value = reason.replace("\n", " ")
    if not value or value in {"/", "无"}:
        return "资料未填报"
    rules = [
        ("收费及回款", ("物业费", "收缴", "催收", "回款", "欠款", "缴费", "预收", "收费")),
        ("撤场或合同变化", ("撤场", "合同到期", "续签", "未续签", "退出", "租赁权", "中标")),
        ("成本或分包支付", ("分包", "人工", "成本", "能耗", "维保", "保洁", "秩序", "支付", "费用")),
        ("一次性事项", ("诉讼", "赔付", "补偿", "保证金", "坏账", "减值", "冲销")),
        ("核算或时间性影响", ("同期", "确认", "计提", "调整", "结转", "往年", "提前", "推送")),
    ]
    for label, keywords in rules:
        if any(keyword in value for keyword in keywords):
            return label
    return "经营变化"


def report_reason(reason: str) -> str:
    value = " ".join(reason.replace("\n", "；").split())
    if not value or value == "/":
        return "待补充"
    value = value.replace("；；", "；")
    value = value.replace("。；", "。\n")
    value = value.replace("：；", "：\n")
    value = value.replace("，；", "，\n")
    value = value.replace("、；", "、\n")
    value = value.replace("；。", "。")
    value = value.replace("；，", "，")
    value = value.replace("。。", "。")
    value = value.replace("，，", "，")
    value = re.sub(r"；(?=(?:[1-9]|10|11)、)", "\n", value)
    value = re.sub(r"；(?=(?:收入|成本|坏账|利润|现金流流入|现金流流出)：)", "\n", value)
    return re.sub(r"\n+", "\n", value).strip()


def read_city_metrics(wb) -> list[CityMetric]:
    ws = wb["城区汇总数据（利润剔除运营费用分摊）"]
    grouped: dict[str, dict[str, float]] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        city = norm_city(row[0])
        if not include_city(city):
            continue
        item = grouped.setdefault(
            city,
            {
                "revenue_target": 0.0,
                "revenue_actual": 0.0,
                "revenue_prior": 0.0,
                "profit_target": 0.0,
                "profit_actual": 0.0,
                "profit_prior": 0.0,
            },
        )
        item["revenue_target"] += to_float(row[1])
        item["revenue_actual"] += to_float(row[2])
        item["revenue_prior"] += to_float(row[3])
        item["profit_target"] += to_float(row[4])
        item["profit_actual"] += to_float(row[5])
        item["profit_prior"] += to_float(row[6])
    rows: list[CityMetric] = []
    for city, item in grouped.items():
        revenue_actual = item["revenue_actual"]
        revenue_prior = item["revenue_prior"]
        profit_actual = item["profit_actual"]
        profit_prior = item["profit_prior"]
        revenue_target_gap = revenue_actual - item["revenue_target"]
        revenue_yoy_gap = revenue_actual - revenue_prior
        profit_target_gap = profit_actual - item["profit_target"]
        profit_yoy_gap = profit_actual - profit_prior
        rows.append(
            CityMetric(
                city=city,
                revenue_target=item["revenue_target"],
                revenue_actual=revenue_actual,
                revenue_prior=revenue_prior,
                profit_target=item["profit_target"],
                profit_actual=profit_actual,
                profit_prior=profit_prior,
                revenue_target_gap=revenue_target_gap,
                revenue_yoy_gap=revenue_yoy_gap,
                profit_target_gap=profit_target_gap,
                profit_yoy_gap=profit_yoy_gap,
                revenue_yoy_rate=((revenue_actual - revenue_prior) / revenue_prior) if revenue_prior else None,
                profit_yoy_rate=((profit_actual - profit_prior) / abs(profit_prior)) if profit_prior else None,
            )
        )
    return rows


def read_project_sheet(wb, sheet_name: str) -> list[ProjectMetric]:
    ws = wb[sheet_name]
    is_exit_sheet = "撤场" in sheet_name
    rows: list[ProjectMetric] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        project_name = text(row[1])
        if not project_name:
            continue
        project_code = text(row[0])
        if is_org_summary_project(project_name, project_code):
            continue
        city = norm_city(row[2], project_name)
        if not include_city(city):
            continue
        revenue_actual = to_float(row[6])
        revenue_prior = to_float(row[7])
        profit_actual = to_float(row[9])
        profit_prior = to_float(row[10])
        rows.append(
            ProjectMetric(
                project_code=project_code,
                project_name=project_name,
                city=city,
                project_type=text(row[4]),
                revenue_target=to_float(row[5]),
                revenue_actual=revenue_actual,
                revenue_prior=revenue_prior,
                profit_target=to_float(row[8]),
                profit_actual=profit_actual,
                profit_prior=profit_prior,
                revenue_target_gap=to_float(row[11]),
                revenue_yoy_gap=to_float(row[12]),
                profit_target_gap=to_float(row[13]),
                profit_yoy_gap=to_float(row[14]),
                revenue_yoy_rate=to_rate(row[16]),
                profit_yoy_rate=to_rate(row[18]),
                loss_reason=text(row[19]) if len(row) > 19 else "",
                revenue_target_reason="" if is_exit_sheet else text(row[20]) if len(row) > 20 else "",
                profit_target_reason="" if is_exit_sheet else text(row[21]) if len(row) > 21 else "",
                revenue_yoy_reason="" if is_exit_sheet else text(row[22]) if len(row) > 22 else "",
                profit_yoy_reason="" if is_exit_sheet else text(row[23]) if len(row) > 23 else "",
            )
        )
    return rows


def read_cash_metrics(wb) -> list[CashMetric]:
    ws = wb["现金流差异分析"]
    rows: list[CashMetric] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        project_name = text(row[0])
        city = norm_city(row[1], project_name)
        code = text(row[2])
        if not project_name or not include_city(city):
            continue
        if code.lower() in {"", "#n/a"} or code.endswith("cq") or code in {"shdq", "ahnq"}:
            continue
        rows.append(
            CashMetric(
                project_name=project_name,
                city=city,
                project_code=code,
                subject=text(row[3]),
                current=to_float(row[4]) / 10000,
                prior=to_float(row[5]) / 10000,
                yoy_gap=to_float(row[6]) / 10000,
                yoy_rate=to_rate(row[7]),
                reason=text(row[8]),
                action=text(row[9]),
            )
        )
    return rows


def top_negative(items: list[Any], attr: str, top: int) -> list[Any]:
    return sorted([item for item in items if getattr(item, attr) < 0], key=lambda item: getattr(item, attr))[:top]


def exclude_building_projects(projects: list[ProjectMetric]) -> list[ProjectMetric]:
    return [item for item in projects if item.city != "楼宇"]


def projects_for_city(projects: list[ProjectMetric], city: str, attr: str, top: int) -> list[ProjectMetric]:
    return top_negative([item for item in projects if item.city == city], attr, top)


def metric_payload(cities: list[CityMetric], projects: list[ProjectMetric], metric: str, top: int) -> dict[str, Any]:
    if metric == "revenue_target":
        city_attr, project_attr, reason_attr = "revenue_target_gap", "revenue_target_gap", "revenue_target_reason"
    elif metric == "revenue_yoy":
        city_attr, project_attr, reason_attr = "revenue_yoy_gap", "revenue_yoy_gap", "revenue_yoy_reason"
    elif metric == "profit_target":
        city_attr, project_attr, reason_attr = "profit_target_gap", "profit_target_gap", "profit_target_reason"
    else:
        city_attr, project_attr, reason_attr = "profit_yoy_gap", "profit_yoy_gap", "profit_yoy_reason"

    metric_cities = [item for item in cities if not (metric in NO_BUILDING_PROJECT_LIST_METRICS and item.city == "楼宇")]
    metric_projects = exclude_building_projects(projects) if metric in NO_BUILDING_PROJECT_LIST_METRICS else projects
    selected_cities = top_negative(metric_cities, city_attr, top)
    payload = []
    for city in selected_cities:
        selected_projects = []
        for project in projects_for_city(metric_projects, city.city, project_attr, top):
            reason = getattr(project, reason_attr) or project.loss_reason
            selected_projects.append(
                {
                    "city": project.city,
                    "project_code": project.project_code,
                    "project_name": project.project_name,
                    "project_type": project.project_type,
                    "gap": getattr(project, project_attr),
                    "reason_category": reason_category(reason),
                    "reason": report_reason(reason),
                }
            )
        payload.append({"city": asdict(city), "projects": selected_projects})
    return {"metric": metric, "items": payload}


def build_pack(path: Path, top: int) -> dict[str, Any]:
    wb = load_workbook(path, data_only=True, read_only=False)
    cities = read_city_metrics(wb)
    projects = read_project_sheet(wb, "存量项目（分子公司剔除运营分摊）分析") + read_project_sheet(wb, "撤场项目分析")
    cash = read_cash_metrics(wb)
    non_building_projects = exclude_building_projects(projects)
    loss_projects = sorted([item for item in non_building_projects if item.profit_actual < 0], key=lambda item: item.profit_actual)[:10]
    profit_decline = top_negative(non_building_projects, "profit_yoy_gap", 10)
    cash_top = top_negative([item for item in cash if item.city != "楼宇"], "yoy_gap", 10)
    return {
        "source_file": str(path),
        "city_metrics": [asdict(item) for item in cities],
        "triggered_modules": {
            "revenue_target": metric_payload(cities, projects, "revenue_target", top),
            "revenue_yoy": metric_payload(cities, projects, "revenue_yoy", top),
            "profit_target": metric_payload(cities, projects, "profit_target", top),
            "profit_yoy": metric_payload(cities, projects, "profit_yoy", top),
        },
        "cashflow_top10": [
            {
                **asdict(item),
                "reason_category": reason_category(item.reason),
                "reason": report_reason(item.reason),
            }
            for item in cash_top
        ],
        "loss_projects": [
            {
                **asdict(item),
                "reason_category": reason_category(item.loss_reason or item.profit_yoy_reason),
                "reason": report_reason(item.loss_reason or item.profit_yoy_reason),
            }
            for item in loss_projects
        ],
        "profit_decline_projects": [
            {
                **asdict(item),
                "reason_category": reason_category(item.profit_yoy_reason or item.loss_reason),
                "reason": report_reason(item.profit_yoy_reason or item.loss_reason),
            }
            for item in profit_decline
        ],
    }


def main() -> None:
    args = parse_args()
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    pack = build_pack(Path(args.workbook), args.top)
    output = output_dir / "monthly_diagnosis_pack.json"
    output.write_text(json.dumps(pack, ensure_ascii=False, indent=2), encoding="utf-8")
    print(output)


if __name__ == "__main__":
    main()
