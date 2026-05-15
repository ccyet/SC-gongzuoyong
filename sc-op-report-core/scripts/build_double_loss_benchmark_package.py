from __future__ import annotations

import argparse
import csv
import json
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

import compare_mgmt_subjects


OUTPUT_DIR = Path(__file__).resolve().parents[3] / "output" / "double-loss"

THIN_GRAY = Side(style="thin", color="D9D9D9")
TITLE_FILL = PatternFill("solid", fgColor="DDEBF7")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_HEADER_FILL = PatternFill("solid", fgColor="D9E2F3")
CAUTION_FILL = PatternFill("solid", fgColor="FFF2CC")
HIGH_FILL = PatternFill("solid", fgColor="FCE4D6")
MEDIUM_FILL = PatternFill("solid", fgColor="FFF2CC")
LOW_FILL = PatternFill("solid", fgColor="E2F0D9")

MGMT_PROJECT_SHEET_INDEX = 4
SUMMARY_COLUMNS = {
    "revenue": 9,
    "cost": 10,
    "impairment": 1046,
    "profit": 1080,
}

BENCHMARK_COLUMNS = {
    "code": 0,
    "area": 1,
    "project": 2,
    "profit": 3,
    "cashflow": 4,
    "remark": 5,
    "reason": 6,
    "turnaround": 7,
    "measures": 8,
    "goal": 9,
    "owner": 10,
    "support": 11,
    "progress": 12,
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="按项目基准清单复核双亏结果，并生成发布用台账和文档。")
    parser.add_argument("--benchmark-workbook", required=True, help="手工维护的双亏项目清单。")
    parser.add_argument("--cashflow-workbook", required=True, help="经营现金流底稿。")
    parser.add_argument("--current-workbook", required=True, help="当前期管理报表。")
    parser.add_argument("--prior-workbook", required=True, help="对比期管理报表。")
    parser.add_argument("--report-period", default="202603", help="报告期间，如 202603。")
    parser.add_argument("--output-dir", default=str(OUTPUT_DIR), help="输出目录。")
    return parser.parse_args()


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def num(value: object) -> float:
    if value in (None, ""):
        return 0.0
    return float(value)


def to_wan(value: float) -> float:
    return round(float(value) / 10000.0, 2)


def normalize_area(area: str) -> str:
    mapping = {
        "上海睿家城区": "上海睿家",
        "上海睿商城区": "上海睿商",
        "南京城区": "苏州",
        "南京朗城": "南京朗城",
        "安徽城区": "安徽",
        "安徽北区": "安徽",
        "安徽南区": "安徽",
        "山东城区": "山东",
        "济宁城投": "山东",
        "苏州城区": "苏州",
        "苏州胜城": "苏州",
        "苏州长旅": "苏州",
        "浙锡城区": "浙锡",
        "泰州长城": "泰州",
        "华东大区职能部门": "职能部门",
        "华西大区职能部门": "职能部门",
        "楼宇无城区": "楼宇",
        "中和长城": "中和",
        "中和长城业务组": "中和",
        "上海浦原": "中和",
        "IFM事业部": "IFM",
    }
    text = normalize_text(area)
    if not text:
        return "其他协同"
    if any(keyword in text for keyword in ("金融", "科技", "医疗")):
        return "IFM"
    if "浦原" in text:
        return "中和"
    if text in mapping:
        return mapping[text]
    if text.endswith("城区"):
        return text.replace("城区", "")
    return text


def load_benchmark_rows(path: Path) -> list[dict[str, object]]:
    ws = load_workbook(path, data_only=True, read_only=True).worksheets[0]
    rows: list[dict[str, object]] = []
    for raw in ws.iter_rows(min_row=2, values_only=True):
        code = normalize_text(raw[BENCHMARK_COLUMNS["code"]])
        if not code:
            continue
        rows.append(
            {
                "code": code,
                "area_raw": normalize_text(raw[BENCHMARK_COLUMNS["area"]]),
                "area": normalize_area(normalize_text(raw[BENCHMARK_COLUMNS["area"]])),
                "project": normalize_text(raw[BENCHMARK_COLUMNS["project"]]),
                "profit_202603_wan": round(num(raw[BENCHMARK_COLUMNS["profit"]]), 2),
                "cashflow_202603_wan": round(num(raw[BENCHMARK_COLUMNS["cashflow"]]), 2),
                "remark": normalize_text(raw[BENCHMARK_COLUMNS["remark"]]),
                "reason": normalize_text(raw[BENCHMARK_COLUMNS["reason"]]),
                "turnaround": normalize_text(raw[BENCHMARK_COLUMNS["turnaround"]]),
                "measures": normalize_text(raw[BENCHMARK_COLUMNS["measures"]]),
                "goal": normalize_text(raw[BENCHMARK_COLUMNS["goal"]]),
                "owner": normalize_text(raw[BENCHMARK_COLUMNS["owner"]]),
                "support": normalize_text(raw[BENCHMARK_COLUMNS["support"]]),
                "progress": normalize_text(raw[BENCHMARK_COLUMNS["progress"]]),
            }
        )
    return rows


def load_mgmt_rows(path: Path, sheet_index: int) -> dict[str, dict[str, object]]:
    ws = load_workbook(path, data_only=True, read_only=True).worksheets[sheet_index]
    rows: dict[str, dict[str, object]] = {}
    for raw in ws.iter_rows(min_row=4, values_only=True):
        code = normalize_text(raw[0])
        company = normalize_text(raw[1])
        if not code or not company:
            continue
        raw_area = normalize_text(raw[6])
        rows[code] = {
            "code": code,
            "company": company,
            "raw_area": raw_area,
            "area": normalize_area(raw_area),
            "revenue_wan": to_wan(num(raw[SUMMARY_COLUMNS["revenue"] - 1])),
            "cost_wan": to_wan(num(raw[SUMMARY_COLUMNS["cost"] - 1])),
            "impairment_wan": to_wan(num(raw[SUMMARY_COLUMNS["impairment"] - 1])),
            "profit_wan": to_wan(num(raw[SUMMARY_COLUMNS["profit"] - 1])),
        }
    return rows


def load_cashflow_rows(path: Path) -> list[dict[str, object]]:
    ws = load_workbook(path, data_only=True, read_only=True).worksheets[0]
    rows: list[dict[str, object]] = []
    for raw in ws.iter_rows(min_row=3, values_only=True):
        code = normalize_text(raw[2])
        org = normalize_text(raw[0])
        if not code or not org:
            continue
        raw_area = normalize_text(raw[1])
        rows.append(
            {
                "org": org,
                "code": code,
                "raw_area": raw_area,
                "area": normalize_area(raw_area),
                "status": normalize_text(raw[3]),
                "property": normalize_text(raw[4]),
                "cashflow_202603_wan": to_wan(num(raw[5])),
                "cashflow_202503_wan": to_wan(num(raw[6])),
                "cashflow_diff_wan": to_wan(num(raw[7])),
                "cash_in_202603_wan": to_wan(num(raw[20])),
                "cash_out_202603_wan": to_wan(num(raw[23])),
            }
        )
    return rows


def org_kind(org: str) -> str:
    return "项目" if normalize_text(org).startswith("（") else "管理单元"


def priority_level(profit_wan: float, cashflow_wan: float) -> str:
    peak = max(abs(profit_wan), abs(cashflow_wan))
    severity = abs(profit_wan) + abs(cashflow_wan)
    if peak >= 100 or severity >= 100:
        return "A"
    if peak >= 30 or severity >= 40:
        return "B"
    return "C"


def build_all_double_loss_rows(
    current_map: dict[str, dict[str, object]],
    prior_map: dict[str, dict[str, object]],
    cashflow_rows: list[dict[str, object]],
) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    for item in cashflow_rows:
        current_cf = float(item["cashflow_202603_wan"])
        if current_cf >= 0:
            continue
        current = current_map.get(str(item["code"]))
        if not current or float(current["profit_wan"]) >= 0:
            continue
        prior = prior_map.get(str(item["code"]), {})
        rows.append(
            {
                "priority": priority_level(float(current["profit_wan"]), current_cf),
                "area": item["area"],
                "raw_area": item["raw_area"],
                "org": item["org"],
                "mgmt_org": current["company"],
                "code": str(item["code"]),
                "org_kind": org_kind(str(item["org"])),
                "status": item["status"],
                "property": item["property"],
                "profit_2026_wan": round(float(current["profit_wan"]), 2),
                "profit_2025_wan": round(float(prior.get("profit_wan", 0.0)), 2),
                "profit_diff_wan": round(float(current["profit_wan"]) - float(prior.get("profit_wan", 0.0)), 2),
                "cashflow_202603_wan": round(current_cf, 2),
                "cashflow_202503_wan": round(float(item["cashflow_202503_wan"]), 2),
                "cashflow_diff_wan": round(float(item["cashflow_diff_wan"]), 2),
                "cash_in_202603_wan": round(float(item["cash_in_202603_wan"]), 2),
                "cash_out_202603_wan": round(float(item["cash_out_202603_wan"]), 2),
                "revenue_202603_wan": round(float(current["revenue_wan"]), 2),
                "cost_202603_wan": round(float(current["cost_wan"]), 2),
                "impairment_202603_wan": round(float(current["impairment_wan"]), 2),
            }
        )
    rows.sort(key=lambda item: (str(item["priority"]), float(item["cashflow_202603_wan"]), float(item["profit_2026_wan"])))
    return rows


def write_csv(path: Path, rows: list[dict[str, object]]) -> None:
    if not rows:
        path.write_text("", encoding="utf-8-sig")
        return
    with path.open("w", encoding="utf-8-sig", newline="") as fp:
        writer = csv.DictWriter(fp, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def load_subject_analysis(
    detail_rows: list[dict[str, object]],
    current_workbook: Path,
    prior_workbook: Path,
) -> dict[str, dict[str, object]]:
    prior_rows, _, _ = compare_mgmt_subjects.load_sheet_rows(
        prior_workbook,
        sheet_index=MGMT_PROJECT_SHEET_INDEX,
        sheet_name=None,
        role="prior",
    )
    current_rows, company_to_code, _ = compare_mgmt_subjects.load_sheet_rows(
        current_workbook,
        sheet_index=MGMT_PROJECT_SHEET_INDEX,
        sheet_name=None,
        role="current",
    )
    projects, skipped = compare_mgmt_subjects.build_project_analysis(
        detail_rows,
        prior_rows,
        current_rows,
        company_to_code,
        max_subjects=4,
    )
    areas = compare_mgmt_subjects.build_area_summary(projects, max_subjects=4)
    return {
        "projects": {str(item["code"]): item for item in projects},
        "areas": {str(item["area"]): item for item in areas},
        "skipped": {"rows": skipped},
    }


def combine_subject_labels(items: list[dict[str, object]]) -> str:
    if not items:
        return "本期未识别到显著拖累科目"
    return "、".join(f"{item['label']}{float(item['impact_wan']):.2f}万元" for item in items[:3])


def issue_direction(item: dict[str, object]) -> str:
    top_adverse = list(item.get("top_adverse", []))
    remark = str(item.get("remark", ""))
    if "撤场" in remark:
        return "撤场收口"
    impairment_impact = sum(float(x["impact_wan"]) for x in top_adverse if x["label"] == "资产减值损失")
    revenue_impact = sum(float(x["impact_wan"]) for x in top_adverse if "收入" in str(x["label"]))
    cost_impact = sum(float(x["impact_wan"]) for x in top_adverse if "收入" not in str(x["label"]) and x["label"] != "资产减值损失")
    if impairment_impact >= max(revenue_impact, cost_impact) and impairment_impact >= 5:
        return "清欠减值"
    if revenue_impact >= cost_impact and revenue_impact >= 5:
        return "收入恢复"
    if cost_impact >= 5:
        return "成本压降"
    if abs(float(item["cashflow_202603_wan"])) >= abs(float(item["profit_2026_wan"])):
        return "回款止血"
    return "综合止损"


def q2_target(value: float, kind: str, remark: str) -> int:
    base = abs(value)
    ratio = 0.40 if kind == "cashflow" else 0.30
    if "撤场" in remark:
        ratio = 0.70 if kind == "cashflow" else 0.50
    if base < 1:
        return 0
    target = base * ratio
    if base >= 20 and target < 5:
        target = 5
    return int(round(target))


def owner_placeholder(area: str, remark: str, value: str) -> str:
    if value:
        return value
    if "撤场" in remark:
        return "清收负责人（待实名）"
    return "项目经理（待实名）"


def support_placeholder(area: str, value: str) -> str:
    if value:
        return value
    return f"{area}负责人（待实名）"


def turnaround_assessment(item: dict[str, object]) -> str:
    remark = str(item["remark"])
    peak = max(abs(float(item["profit_202603_wan"])), abs(float(item["cashflow_202603_wan"])))
    direction = str(item["direction"])
    if "撤场" in remark:
        return "年内以收口止损为主"
    if direction == "清欠减值" and peak >= 40:
        return "预计可收窄亏损"
    if peak <= 15 and direction in {"收入恢复", "成本压降", "回款止血"}:
        return "预计具备扭亏条件"
    if peak <= 40:
        return "预计下半年接近平衡"
    return "预计可明显收窄亏损"


def measures(item: dict[str, object]) -> str:
    direction = str(item["direction"])
    labels = [str(x["label"]) for x in item.get("top_adverse", [])]
    if direction == "撤场收口":
        return "冻结新增支出，逐笔清收尾款与押金，合同、人资、物资同步收口，按周更新收尾清单。"
    if direction == "清欠减值":
        return "建立大额欠费台账，按账龄推进谈判、函告和司法清收，新增减值按月审核。"
    if direction == "收入恢复":
        if any("停车场" in label for label in labels):
            return "围绕管理费、停车费和多经收入修复缺口，新增欠费按周督办，低效合同及时补签。"
        return "围绕管理费确认、收费率提升和多经回收补足收入，异常欠费逐项闭环。"
    if direction == "成本压降":
        if any("人工成本" in label or "辞退福利" in label for label in labels):
            return "压缩编制和加班，优化排班，非刚性办公支出冻结，人工和外包按周复盘。"
        if any("秩序" in label or "保洁" in label or "维保" in label for label in labels):
            return "重谈三保和维保单价，减少临修和零星工程，能耗和外包费用按月核差。"
        return "按科目压降可控成本，异常支出逐笔审批，月度复盘执行偏差。"
    if direction == "回款止血":
        return "优先回款和清款，控制当月现金流出，对存量应付和采购排期重新梳理。"
    return "收入恢复、费用压降和回款清收同步推进，未达标项纳入城区督办。"


def annual_goal(item: dict[str, object]) -> str:
    q2_cf = q2_target(float(item["cashflow_202603_wan"]), "cashflow", str(item["remark"]))
    q2_profit = q2_target(float(item["profit_202603_wan"]), "profit", str(item["remark"]))
    if "撤场" in str(item["remark"]):
        return f"6月末新增现金流流出压降不少于{q2_cf}万元，年内完成尾款清收和收尾支出关闭。"
    return f"6月末现金流改善不少于{q2_cf}万元、减亏不少于{q2_profit}万元，三季度继续滚动复盘。"


def monthly_action(item: dict[str, object], month: str) -> str:
    direction = str(item["direction"])
    if month.endswith("-04"):
        return "完成原因拆解、实名责任人落位和台账建账。"
    if month.endswith("-05"):
        if direction == "收入恢复":
            return "推动收费率、多经回款和未确认管理费核销。"
        if direction == "清欠减值":
            return "推进大额欠费谈判和函告，锁定减值增量。"
        if direction == "撤场收口":
            return "清理收尾支出、推进尾款清收和合同收口。"
        if direction == "成本压降":
            return "执行人工、三保、维保和办公费用压降。"
        return "执行回款和费用压降动作，滚动更新差额。"
    return "复盘Q2达成情况，未达标项升级到城区和大区督办。"


def task_progress(item: dict[str, object]) -> str:
    value = str(item.get("progress", "")).strip()
    if value:
        return value
    if "撤场" in str(item["remark"]):
        return "4月建账，按撤场清收推进"
    return "4月建账，按月跟踪推进"


def build_benchmark_projects(
    benchmark_rows: list[dict[str, object]],
    auto_rows: list[dict[str, object]],
    subject_analysis: dict[str, dict[str, object]],
) -> tuple[list[dict[str, object]], list[dict[str, object]]]:
    auto_map = {str(row["code"]): row for row in auto_rows}
    projects: list[dict[str, object]] = []
    missing_rows: list[dict[str, object]] = []
    for bench in benchmark_rows:
        code = str(bench["code"])
        auto = auto_map.get(code)
        if not auto:
            missing_rows.append(dict(bench))
            continue
        project_subjects = subject_analysis["projects"].get(code, {})
        merged = dict(auto)
        merged.update(bench)
        merged["top_adverse"] = project_subjects.get("top_adverse", [])
        merged["top_favorable"] = project_subjects.get("top_favorable", [])
        merged["direction"] = issue_direction(merged)
        merged["main_drag"] = combine_subject_labels(merged["top_adverse"])
        merged["turnaround"] = bench["turnaround"] or turnaround_assessment(merged)
        merged["measures"] = bench["measures"] or measures(merged)
        merged["goal"] = bench["goal"] or annual_goal(merged)
        merged["owner"] = owner_placeholder(str(bench["area"]), str(bench["remark"]), str(bench["owner"]))
        merged["support"] = support_placeholder(str(bench["area"]), str(bench["support"]))
        merged["progress"] = task_progress(merged)
        merged["q2_cashflow_target_wan"] = q2_target(float(merged["cashflow_202603_wan"]), "cashflow", str(merged["remark"]))
        merged["q2_profit_target_wan"] = q2_target(float(merged["profit_202603_wan"]), "profit", str(merged["remark"]))
        projects.append(merged)
    projects.sort(key=lambda item: (str(item["priority"]), float(item["cashflow_202603_wan"]), float(item["profit_202603_wan"])))
    return projects, missing_rows


def build_area_summary(projects: list[dict[str, object]], subject_analysis: dict[str, dict[str, object]]) -> list[dict[str, object]]:
    bucket: dict[str, dict[str, object]] = defaultdict(
        lambda: {
            "project_count": 0,
            "profit_202603_wan": 0.0,
            "cashflow_202603_wan": 0.0,
            "stock_count": 0,
            "exit_count": 0,
            "a_count": 0,
            "b_count": 0,
            "c_count": 0,
        }
    )
    for item in projects:
        area = str(item["area"])
        target = bucket[area]
        target["project_count"] += 1
        target["profit_202603_wan"] += float(item["profit_202603_wan"])
        target["cashflow_202603_wan"] += float(item["cashflow_202603_wan"])
        if "撤场" in str(item["remark"]):
            target["exit_count"] += 1
        else:
            target["stock_count"] += 1
        target[f"{str(item['priority']).lower()}_count"] += 1
    rows: list[dict[str, object]] = []
    for area, values in bucket.items():
        rows.append(
            {
                "area": area,
                "project_count": values["project_count"],
                "profit_202603_wan": round(float(values["profit_202603_wan"]), 2),
                "cashflow_202603_wan": round(float(values["cashflow_202603_wan"]), 2),
                "stock_count": values["stock_count"],
                "exit_count": values["exit_count"],
                "a_count": values["a_count"],
                "b_count": values["b_count"],
                "c_count": values["c_count"],
                "top_subjects": combine_subject_labels(subject_analysis["areas"].get(area, {}).get("top_subject_impacts", [])),
            }
        )
    rows.sort(key=lambda item: float(item["cashflow_202603_wan"]))
    return rows


def build_review_summary(
    benchmark_rows: list[dict[str, object]],
    auto_rows: list[dict[str, object]],
    extra_rows: list[dict[str, object]],
    missing_rows: list[dict[str, object]],
) -> dict[str, object]:
    return {
        "benchmark_count": len(benchmark_rows),
        "auto_count": len(auto_rows),
        "overlap_count": len(benchmark_rows) - len(missing_rows),
        "extra_count": len(extra_rows),
        "missing_count": len(missing_rows),
        "benchmark_profit_202603_wan": round(sum(float(x["profit_202603_wan"]) for x in benchmark_rows), 2),
        "benchmark_cashflow_202603_wan": round(sum(float(x["cashflow_202603_wan"]) for x in benchmark_rows), 2),
        "extra_profit_202603_wan": round(sum(float(x["profit_2026_wan"]) for x in extra_rows), 2),
        "extra_cashflow_202603_wan": round(sum(float(x["cashflow_202603_wan"]) for x in extra_rows), 2),
    }


def number_format() -> str:
    return "#,##0;[Red](#,##0);-"


def set_style(cell, *, fill: PatternFill | None = None, bold: bool = False, align: str = "center") -> None:
    cell.font = Font(name="Microsoft YaHei", size=10, bold=bold, color="FFFFFF" if fill == HEADER_FILL else "000000")
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
    if fill is not None:
        cell.fill = fill


def write_title(sheet, title: str, cols: int) -> None:
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    cell = sheet.cell(row=1, column=1, value=title)
    cell.font = Font(name="Microsoft YaHei", size=12, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = TITLE_FILL
    cell.border = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)


def set_column_widths(sheet, widths: list[int]) -> None:
    for idx, width in enumerate(widths, start=1):
        column = ""
        value = idx
        while value:
            value, remainder = divmod(value - 1, 26)
            column = chr(65 + remainder) + column
        sheet.column_dimensions[column].width = width


def apply_priority_fill(sheet, row_idx: int, priority: str, cols: int) -> None:
    fill = HIGH_FILL if priority == "A" else MEDIUM_FILL if priority == "B" else LOW_FILL
    for col_idx in range(1, cols + 1):
        sheet.cell(row_idx, col_idx).fill = fill


def add_review_sheet(workbook: Workbook, summary: dict[str, object], extra_rows: list[dict[str, object]], missing_rows: list[dict[str, object]]) -> None:
    sheet = workbook.active
    sheet.title = "复核结论"
    headers = ["指标", "结果"]
    write_title(sheet, "2026年3月双亏项目复核与督导口径", len(headers))
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)
    set_style(sheet.cell(row=2, column=1, value="本次发布口径按项目级双亏清单执行；大区月度督导同步保留组织级盘点和晾晒结果。"), fill=SUB_HEADER_FILL, align="left")
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)

    metrics = [
        ("基准清单项目数", int(summary["benchmark_count"])),
        ("原自动识别条数", int(summary["auto_count"])),
        ("与基准重合条数", int(summary["overlap_count"])),
        ("需剔除非基准条数", int(summary["extra_count"])),
        ("基准清单利润合计", float(summary["benchmark_profit_202603_wan"])),
        ("基准清单现金流合计", float(summary["benchmark_cashflow_202603_wan"])),
        ("剔除条目利润合计", float(summary["extra_profit_202603_wan"])),
        ("剔除条目现金流合计", float(summary["extra_cashflow_202603_wan"])),
        ("基准未匹配条数", int(summary["missing_count"])),
    ]
    for row_idx, (label, value) in enumerate(metrics, start=4):
        set_style(sheet.cell(row=row_idx, column=1, value=label))
        cell = sheet.cell(row=row_idx, column=2, value=value)
        set_style(cell)
        cell.number_format = number_format()

    start = 15
    extra_headers = ["剔除代码", "城区", "组织", "类别", "利润", "现金流"]
    for idx, header in enumerate(extra_headers, start=1):
        set_style(sheet.cell(row=start, column=idx, value=header), fill=HEADER_FILL, bold=True)
    for row_idx, item in enumerate(extra_rows, start=start + 1):
        values = [item["code"], item["area"], item["org"], item["org_kind"], item["profit_2026_wan"], item["cashflow_202603_wan"]]
        for col_idx, value in enumerate(values, start=1):
            align = "left" if col_idx == 3 else "center"
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            set_style(cell, align=align)
            if col_idx >= 5:
                cell.number_format = number_format()

    if missing_rows:
        missing_start = start + len(extra_rows) + 3
        missing_headers = ["基准未匹配代码", "城区", "项目", "利润", "现金流"]
        for idx, header in enumerate(missing_headers, start=1):
            set_style(sheet.cell(row=missing_start, column=idx, value=header), fill=HEADER_FILL, bold=True)
        for row_idx, item in enumerate(missing_rows, start=missing_start + 1):
            values = [item["code"], item["area_raw"], item["project"], item["profit_202603_wan"], item["cashflow_202603_wan"]]
            for col_idx, value in enumerate(values, start=1):
                align = "left" if col_idx == 3 else "center"
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                set_style(cell, align=align)
                if col_idx >= 4:
                    cell.number_format = number_format()
    set_column_widths(sheet, [18, 14, 46, 12, 12, 12])


def add_area_sheet(workbook: Workbook, area_rows: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("城区汇总")
    headers = ["城区", "项目数", "利润", "现金流", "存量", "撤场", "A类", "B类", "C类", "主要拖累科目"]
    write_title(sheet, "双亏项目城区汇总", len(headers))
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_style(sheet.cell(row=2, column=1, value="城区判断同时结合项目数量、现金流压力和管报主要拖累科目。"), fill=SUB_HEADER_FILL, align="left")
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)
    for row_idx, item in enumerate(area_rows, start=4):
        values = [
            item["area"],
            item["project_count"],
            item["profit_202603_wan"],
            item["cashflow_202603_wan"],
            item["stock_count"],
            item["exit_count"],
            item["a_count"],
            item["b_count"],
            item["c_count"],
            item["top_subjects"],
        ]
        for col_idx, value in enumerate(values, start=1):
            align = "left" if col_idx == 10 else "center"
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            set_style(cell, align=align)
            if 2 <= col_idx <= 9:
                cell.number_format = number_format()
    set_column_widths(sheet, [12, 10, 12, 12, 10, 10, 8, 8, 8, 48])


def add_plan_sheet(workbook: Workbook, projects: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("项目止损清单")
    headers = [
        "优先级",
        "账套代码",
        "城区",
        "项目",
        "备注",
        "2603利润总额",
        "现金流2603",
        "利润同比",
        "现金流同比",
        "主要亏损原因",
        "止损方向",
        "预计26是否扭亏",
        "扭亏措施",
        "2026年改善目标",
        "Q2现金流改善目标",
        "Q2减亏目标",
        "负责人（项目经理）",
        "协助人（城区责任人）",
        "任务进度",
    ]
    write_title(sheet, "双亏项目年度止损台账（基准版）", len(headers))
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_style(sheet.cell(row=2, column=1, value="金额单位为万元；主清单仅保留项目级双亏项目，年度目标按月滚动复盘，责任人先按岗位占位。"), fill=CAUTION_FILL, align="left")
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)
    for row_idx, item in enumerate(projects, start=4):
        values = [
            item["priority"],
            item["code"],
            item["area"],
            item["project"],
            item["remark"],
            item["profit_202603_wan"],
            item["cashflow_202603_wan"],
            item["profit_diff_wan"],
            item["cashflow_diff_wan"],
            item["main_drag"],
            item["direction"],
            item["turnaround"],
            item["measures"],
            item["goal"],
            item["q2_cashflow_target_wan"],
            item["q2_profit_target_wan"],
            item["owner"],
            item["support"],
            item["progress"],
        ]
        for col_idx, value in enumerate(values, start=1):
            align = "left" if col_idx in {10, 12, 13, 14, 19} else "center"
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            set_style(cell, align=align)
            if col_idx in {6, 7, 8, 9, 15, 16}:
                cell.number_format = number_format()
        apply_priority_fill(sheet, row_idx, str(item["priority"]), len(headers))
    set_column_widths(sheet, [8, 12, 10, 40, 12, 12, 12, 12, 12, 44, 12, 18, 42, 42, 14, 12, 18, 20, 18])


def add_tracking_sheet(workbook: Workbook, projects: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("月度跟踪")
    headers = ["月份", "优先级", "账套代码", "城区", "项目", "责任人", "当月现金流改善目标", "当月减亏目标", "当月动作", "实际现金流改善", "实际减亏", "偏差说明", "下月动作"]
    write_title(sheet, "双亏项目月度滚动跟踪模板", len(headers))
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_style(sheet.cell(row=2, column=1, value="建议节奏：按全年目标月度滚动跟踪，每月3日前项目反馈，5日前城区复核，8日前大区通报。"), fill=CAUTION_FILL, align="left")
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)
    row_idx = 4
    month_factors = [("2026-04", 0.30), ("2026-05", 0.30), ("2026-06", 0.40)]
    for item in projects:
        for month, factor in month_factors:
            values = [
                month,
                item["priority"],
                item["code"],
                item["area"],
                item["project"],
                item["owner"],
                int(round(float(item["q2_cashflow_target_wan"]) * factor)),
                int(round(float(item["q2_profit_target_wan"]) * factor)),
                monthly_action(item, month),
                None,
                None,
                "",
                "",
            ]
            for col_idx, value in enumerate(values, start=1):
                align = "left" if col_idx in {9, 12, 13} else "center"
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                set_style(cell, align=align)
                if col_idx in {7, 8, 10, 11}:
                    cell.number_format = number_format()
            row_idx += 1
    set_column_widths(sheet, [12, 8, 12, 10, 40, 18, 14, 12, 34, 14, 12, 18, 18])


def build_workbook(path: Path, summary: dict[str, object], extra_rows: list[dict[str, object]], missing_rows: list[dict[str, object]], area_rows: list[dict[str, object]], projects: list[dict[str, object]]) -> None:
    workbook = Workbook()
    add_review_sheet(workbook, summary, extra_rows, missing_rows)
    add_area_sheet(workbook, area_rows)
    add_plan_sheet(workbook, projects)
    add_tracking_sheet(workbook, projects)
    workbook.save(path)


def top_projects_text(projects: list[dict[str, object]], limit: int = 3) -> str:
    rows = sorted(projects, key=lambda item: float(item["cashflow_202603_wan"]))[:limit]
    return "；".join(
        f"{item['project']}，现金流{float(item['cashflow_202603_wan']):.2f}万元，利润{float(item['profit_202603_wan']):.2f}万元"
        for item in rows
    )


def area_value(area_rows: list[dict[str, object]], area: str, field: str) -> float:
    for row in area_rows:
        if row["area"] == area:
            return float(row[field])
    return 0.0


def focus_area_rows(area_rows: list[dict[str, object]], limit: int = 3) -> list[dict[str, object]]:
    return sorted(
        area_rows,
        key=lambda item: (float(item["cashflow_202603_wan"]), float(item["profit_202603_wan"])),
    )[:limit]


def focus_area_text(area_rows: list[dict[str, object]], limit: int = 3) -> str:
    return "；".join(
        f"{row['area']}（{int(row['project_count'])}个，现金流{float(row['cashflow_202603_wan']):.2f}万元，利润{float(row['profit_202603_wan']):.2f}万元）"
        for row in focus_area_rows(area_rows, limit)
    )


def build_report(path: Path, summary: dict[str, object], area_rows: list[dict[str, object]], projects: list[dict[str, object]], extra_rows: list[dict[str, object]], missing_rows: list[dict[str, object]]) -> None:
    priority_counts = Counter(str(item["priority"]) for item in projects)
    lines = [
        "# 2026年3月双亏组织年度管控及月度督导方案",
        "",
        "## 一、管控口径与总体判断",
        "",
        "双亏组织按全年经营目标和年度收口口径滚动识别。凡滚动预计全年利润和经营性现金流仍承压的组织或项目，纳入月度双亏清单持续跟踪；单月波动由城区说明原因，年度趋势修复前保持在册管理。",
        "",
        f"本次发布层面分两张表执行：项目级主台账按《26年3月双亏项目清单》口径保留 **{int(summary['benchmark_count'])}** 个项目；大区督导层面同步保留组织级盘点结果，用于每月盘点、晾晒和举措跟进。原自动识别结果共 **{int(summary['auto_count'])}** 条，其中非基准管理单元和分公司条目 **{int(summary['extra_count'])}** 条，转入辅助监控，不进入本次发布主清单。",
        "",
        f"当前主台账利润合计 **{float(summary['benchmark_profit_202603_wan']):.2f}万元**，经营性净现金流合计 **{float(summary['benchmark_cashflow_202603_wan']):.2f}万元**；优先级分布为 A类 **{priority_counts.get('A', 0)}** 个、B类 **{priority_counts.get('B', 0)}** 个、C类 **{priority_counts.get('C', 0)}** 个。组织级压力主要集中在：{focus_area_text(area_rows)}。",
        "",
        "## 二、大区月度督导工作",
        "",
        "- 盘点：每月结合管理报表、现金流底稿和双亏台账，复核双亏清单，识别新增、退出、升级和降级项目。",
        "- 晾晒：按城区通报项目数、利润、现金流、A类项目和连续未达标项目，形成月度晾晒清单，面向城区负责人和财务BP反馈。",
        "- 跟进：逐项检查年度改善目标、当月现金流改善、减亏、清欠和撤场收口动作，重点盯收入恢复、清欠减值、成本压降、撤场收口四类举措。",
        "- 督导：连续两月未达标、压力扩大、责任人未落位或措施未闭环的项目，升级到城区负责人和相关条线专题督办。",
        "",
        "## 三、本期督导重点",
        "",
        f"- 山东：2个项目，现金流 {area_value(area_rows, '山东', 'cashflow_202603_wan'):.2f} 万元，A类项目 1 个，重点盯 JN60 的减值、项目办公和保洁成本压降。",
        f"- 上海睿家：7个项目，利润 {area_value(area_rows, '上海睿家', 'profit_202603_wan'):.2f} 万元，重点盯 SH55、上海世纪尚城售楼处和中铁尚都管理处的回款、收口和尾盘安排。",
        f"- 安徽：6个项目，利润 {area_value(area_rows, '安徽', 'profit_202603_wan'):.2f} 万元，重点放在管理费收入恢复、物流港项目减值压降和 HF58、HF86、HF84 三个项目的动作兑现。",
        f"- 苏州、浙锡：合计 6 个项目，当前以未确认管理费收入、减值和收口进度为主线，项目体量不大，但需要保持月度销项节奏，防止小额项目持续滞留。",
        "",
        f"现金流压力最大的项目集中在：{top_projects_text(projects)}。",
        "",
        "## 四、对城区的执行要求",
        "",
        "- 收到清单后 2 个工作日内，补全实名责任人、年度改善目标和首轮措施。",
        "- 每月 3 日前项目反馈，5 日前城区复核，8 日前大区通报；清单增减项和口径变化需同步附说明。",
        "- A类项目逐项复盘，B类项目纳入城区月度专题，C类项目按清单滚动销项。",
        "- 年度目标未修复前保持在册管理；撤场类项目同步跟进尾款清收、费用清理和合同收口。",
    ]
    if extra_rows:
        lines.extend(
            [
                "",
                "## 五、口径说明",
                "",
                f"- 非基准管理单元和分公司条目共 {int(summary['extra_count'])} 条，利润 {float(summary['extra_profit_202603_wan']):.2f} 万元，现金流 {float(summary['extra_cashflow_202603_wan']):.2f} 万元，保留在辅助监控页，不进入本次主台账。",
            ]
        )
    if missing_rows:
        lines.append(f"- 基准未匹配条目共 {int(summary['missing_count'])} 条，需由城区补核口径后纳入后续滚动盘点。")
    path.write_text("\n".join(lines), encoding="utf-8")


def build_notice(path: Path, period: str, summary: dict[str, object], workbook_name: str, report_name: str) -> None:
    lines = [
        f"# 关于开展{period}双亏项目年度止损和月度滚动跟踪的通知",
        "",
        "各城区、各相关条线：",
        "",
        f"根据{period}管理报表、经营现金流底稿及已复核双亏项目清单，现启动双亏项目年度止损和月度滚动跟踪。本次按项目级口径发布主清单，共纳入 {int(summary['benchmark_count'])} 个项目；组织级结果同步纳入大区月度盘点和晾晒。",
        "",
        "## 一、双亏定义",
        "",
        "- 双亏项目按全年经营目标和年度收口口径滚动识别，凡滚动预计全年利润和经营性现金流仍承压的项目，纳入双亏跟踪清单。",
        "- 单月波动需结合全年趋势判断，单月好转但年度目标仍未修复的项目继续跟踪。",
        "- 本次发布主清单按项目级基准清单执行，组织级穿透结果用于大区月度盘点、晾晒和督导。",
        "",
        "## 二、责任分工",
        "",
        "- 大区经营与财务：负责每月盘点、晾晒通报、重点项目督导和升级事项协调。",
        "- 城区负责人：负责目标审核、资源协调、过程复盘和城区内项目推进。",
        "- 项目经理或清收负责人：负责项目止损措施落地、节点推进和结果反馈。",
        "- 财务BP：负责利润、现金流、减值和回款数据复核。",
        "",
        "## 三、工作举措",
        "",
        "- 每个项目要明确年度改善目标、当月改善目标、关键措施、责任人和完成时点。",
        "- 措施围绕收入恢复、清欠减值、成本压降、撤场收口四类主线展开，避免只报现象不落动作。",
        "- A类项目逐项专题督导，B类项目纳入城区重点跟进，C类项目按月销项并复核退出条件。",
        "",
        "## 四、报送安排",
        "",
        "- 收到台账后 2 个工作日内：补全实名责任人并确认首轮措施。",
        "- 每月 3 日前：项目更新当月进展、差额原因和下月动作。",
        "- 每月 5 日前：城区完成汇总复核并提交意见。",
        "- 每月 8 日前：大区完成统一通报并明确督办事项；连续两月未达标项目升级督办。",
        "",
        "## 五、附件",
        "",
        f"- 台账表格：{workbook_name}",
        f"- 年度管控及月度督导方案：{report_name}",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")


def main() -> None:
    args = parse_args()
    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    benchmark_path = Path(args.benchmark_workbook).resolve()
    cashflow_path = Path(args.cashflow_workbook).resolve()
    current_path = Path(args.current_workbook).resolve()
    prior_path = Path(args.prior_workbook).resolve()

    benchmark_rows = load_benchmark_rows(benchmark_path)
    current_map = load_mgmt_rows(current_path, MGMT_PROJECT_SHEET_INDEX)
    prior_map = load_mgmt_rows(prior_path, MGMT_PROJECT_SHEET_INDEX)
    cashflow_rows = load_cashflow_rows(cashflow_path)
    auto_rows = build_all_double_loss_rows(current_map, prior_map, cashflow_rows)

    benchmark_codes = {str(item["code"]) for item in benchmark_rows}
    benchmark_auto_rows = [item for item in auto_rows if str(item["code"]) in benchmark_codes]
    extra_rows = [item for item in auto_rows if str(item["code"]) not in benchmark_codes]

    subject_analysis = load_subject_analysis(benchmark_auto_rows, current_path, prior_path)
    projects, missing_rows = build_benchmark_projects(benchmark_rows, benchmark_auto_rows, subject_analysis)
    area_rows = build_area_summary(projects, subject_analysis)
    summary = build_review_summary(benchmark_rows, auto_rows, extra_rows, missing_rows)

    review_json = output_dir / f"double_loss_review_{args.report_period}.json"
    benchmark_csv = output_dir / f"double_loss_benchmark_detail_{args.report_period}.csv"
    extra_csv = output_dir / f"double_loss_benchmark_extra_{args.report_period}.csv"
    area_csv = output_dir / f"double_loss_benchmark_area_{args.report_period}.csv"
    workbook_path = output_dir / f"双亏项目止损台账_{args.report_period}_基准版.xlsx"
    report_path = output_dir / f"双亏项目复核及止损方案_{args.report_period}_基准版.md"
    notice_path = output_dir / f"双亏项目止损推进通知_{args.report_period}_基准版.md"

    review_json.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    write_csv(benchmark_csv, projects)
    write_csv(extra_csv, extra_rows)
    write_csv(area_csv, area_rows)
    build_workbook(workbook_path, summary, extra_rows, missing_rows, area_rows, projects)
    build_report(report_path, summary, area_rows, projects, extra_rows, missing_rows)
    build_notice(notice_path, args.report_period, summary, workbook_path.name, report_path.name)

    print(
        json.dumps(
            {
                "review_json": str(review_json),
                "benchmark_csv": str(benchmark_csv),
                "extra_csv": str(extra_csv),
                "area_csv": str(area_csv),
                "workbook": str(workbook_path),
                "report": str(report_path),
                "notice": str(notice_path),
                "benchmark_count": summary["benchmark_count"],
                "extra_count": summary["extra_count"],
                "missing_count": summary["missing_count"],
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
