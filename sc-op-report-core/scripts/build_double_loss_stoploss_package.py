from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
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


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成双亏组织止损方案台账、汇报稿和推进通知。")
    parser.add_argument("--cashflow-workbook", required=True, help="经营现金流底稿路径。")
    parser.add_argument("--current-workbook", required=True, help="当前期管理报表路径。")
    parser.add_argument("--prior-workbook", required=True, help="对比期管理报表路径。")
    parser.add_argument("--report-period", default="202603", help="报告期，如 202603。")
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
        "上海睿家": "上海睿家",
        "上海睿商": "上海睿商",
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
        "华东大区职能部门": "职能部门",
        "华西大区职能部门": "职能部门",
        "楼宇无城区": "楼宇",
        "中和长城": "中和",
        "中和长城业务组": "中和",
        "上海浦原": "中和",
        "IFM事业部": "IFM",
    }
    text = normalize_text(area)
    if any(keyword in text for keyword in ("金融", "科技", "医疗")):
        return "IFM"
    if "浦原" in text:
        return "中和"
    return mapping.get(text, text.replace("城区", "") if text.endswith("城区") else text or "其他协同")


def sheet_rows(path: Path, sheet_index: int) -> dict[str, dict[str, object]]:
    ws = load_workbook(path, data_only=True, read_only=True).worksheets[sheet_index]
    rows: dict[str, dict[str, object]] = {}
    for raw in ws.iter_rows(min_row=4, values_only=True):
        code = normalize_text(raw[0])
        company = normalize_text(raw[1])
        if not code or not company:
            continue
        rows[code] = {
            "code": code,
            "company": company,
            "raw_area": normalize_text(raw[6]),
            "area": normalize_area(normalize_text(raw[6])),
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
        rows.append(
            {
                "org": org,
                "code": code,
                "raw_area": normalize_text(raw[1]),
                "area": normalize_area(normalize_text(raw[1])),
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
    severity = abs(profit_wan) + abs(cashflow_wan)
    peak = max(abs(profit_wan), abs(cashflow_wan))
    if peak >= 100 or severity >= 150:
        return "A"
    if peak >= 20 or severity >= 40:
        return "B"
    return "C"


def build_double_loss_rows(
    current_map: dict[str, dict[str, object]],
    prior_map: dict[str, dict[str, object]],
    cashflow_rows: list[dict[str, object]],
) -> tuple[list[dict[str, object]], list[dict[str, object]], dict[str, object]]:
    detail_rows: list[dict[str, object]] = []
    unmatched_negative_cashflow: list[dict[str, object]] = []
    matched_negative_cashflow = 0
    negative_cashflow_rows = 0
    for item in cashflow_rows:
        current_cf = float(item["cashflow_202603_wan"])
        if current_cf >= 0:
            continue
        negative_cashflow_rows += 1
        code = str(item["code"])
        current = current_map.get(code)
        if not current:
            unmatched_negative_cashflow.append(item)
            continue
        matched_negative_cashflow += 1
        if float(current["profit_wan"]) >= 0:
            continue
        prior = prior_map.get(code, {})
        detail_rows.append(
            {
                "priority": priority_level(float(current["profit_wan"]), current_cf),
                "area": item["area"],
                "raw_area": item["raw_area"],
                "org": item["org"],
                "mgmt_org": current["company"],
                "code": code,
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
    detail_rows.sort(key=lambda item: (item["priority"], float(item["cashflow_202603_wan"]), float(item["profit_2026_wan"])))
    summary = {
        "negative_cashflow_rows": negative_cashflow_rows,
        "matched_negative_cashflow_rows": matched_negative_cashflow,
        "match_rate": round(matched_negative_cashflow / negative_cashflow_rows, 4) if negative_cashflow_rows else None,
        "double_loss_count": len(detail_rows),
        "unmatched_negative_cashflow_count": len(unmatched_negative_cashflow),
        "total_profit_2026_wan": round(sum(float(row["profit_2026_wan"]) for row in detail_rows), 2),
        "total_cashflow_202603_wan": round(sum(float(row["cashflow_202603_wan"]) for row in detail_rows), 2),
    }
    return detail_rows, unmatched_negative_cashflow, summary


def write_csv(path: Path, rows: list[dict[str, object]]) -> None:
    if not rows:
        path.write_text("", encoding="utf-8-sig")
        return
    with path.open("w", encoding="utf-8-sig", newline="") as fp:
        writer = csv.DictWriter(fp, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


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
            "a_count": 0,
            "b_count": 0,
            "c_count": 0,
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
        if "撤场" in str(row["status"]):
            target["exit_project_count"] += 1
        else:
            target["stock_project_count"] += 1
        target[f"{str(row['priority']).lower()}_count"] += 1
    results = []
    for area, values in bucket.items():
        results.append(
            {
                "area": area,
                "double_loss_org_count": values["double_loss_org_count"],
                "profit_2026_wan": round(float(values["profit_2026_wan"]), 2),
                "cashflow_202603_wan": round(float(values["cashflow_202603_wan"]), 2),
                "cash_in_202603_wan": round(float(values["cash_in_202603_wan"]), 2),
                "cash_out_202603_wan": round(float(values["cash_out_202603_wan"]), 2),
                "stock_project_count": values["stock_project_count"],
                "exit_project_count": values["exit_project_count"],
                "a_count": values["a_count"],
                "b_count": values["b_count"],
                "c_count": values["c_count"],
            }
        )
    results.sort(key=lambda item: float(item["cashflow_202603_wan"]))
    return results


def load_subject_analysis(detail_rows: list[dict[str, object]], current_workbook: Path, prior_workbook: Path) -> dict[str, dict[str, object]]:
    prior_rows, _, _ = compare_mgmt_subjects.load_sheet_rows(prior_workbook, sheet_index=MGMT_PROJECT_SHEET_INDEX, sheet_name=None, role="prior")
    current_rows, company_to_code, _ = compare_mgmt_subjects.load_sheet_rows(current_workbook, sheet_index=MGMT_PROJECT_SHEET_INDEX, sheet_name=None, role="current")
    projects, skipped = compare_mgmt_subjects.build_project_analysis(detail_rows, prior_rows, current_rows, company_to_code, max_subjects=4)
    areas = compare_mgmt_subjects.build_area_summary(projects, max_subjects=4)
    return {
        "projects": {str(item["code"]): item for item in projects},
        "areas": {str(item["area"]): item for item in areas},
        "skipped": {"rows": skipped},
    }


def combine_subject_labels(items: list[dict[str, object]]) -> str:
    if not items:
        return "当前期未识别到显著科目波动"
    return "、".join(f"{item['label']}{float(item['impact_wan']):.2f}万元" for item in items[:3])


def issue_direction(project: dict[str, object]) -> str:
    top_adverse = list(project.get("top_adverse", []))
    if "撤场" in str(project.get("status", "")):
        return "撤场尾盘"
    impairment_impact = sum(float(item["impact_wan"]) for item in top_adverse if item["label"] == "资产减值损失")
    revenue_impact = sum(float(item["impact_wan"]) for item in top_adverse if "收入" in str(item["label"]))
    cost_impact = sum(float(item["impact_wan"]) for item in top_adverse if "收入" not in str(item["label"]) and item["label"] != "资产减值损失")
    if impairment_impact >= max(revenue_impact, cost_impact) and impairment_impact >= 5:
        return "清欠减值"
    if revenue_impact >= cost_impact and revenue_impact >= 5:
        return "收入恢复"
    if cost_impact >= 5:
        return "成本压降"
    if float(project["cashflow_202603_wan"]) < float(project["profit_2026_wan"]):
        return "回款止血"
    return "综合止损"


def q2_target(value: float, kind: str, status: str) -> int:
    base = abs(value)
    ratio = 0.4 if kind == "cashflow" else 0.3
    if "撤场" in status:
        ratio = 0.7 if kind == "cashflow" else 0.5
    if base < 1:
        return 0
    target = base * ratio
    if base >= 20 and target < 5:
        target = 5
    return int(round(target))


def owner_role(project: dict[str, object]) -> str:
    area = str(project["area"])
    if area == "职能部门":
        return "职能负责人/财务BP"
    if "撤场" in str(project["status"]):
        return "城区负责人/清收责任人/财务BP"
    if str(project["org_kind"]) == "管理单元":
        return "城区负责人/财务BP"
    return "城区负责人/项目经理/财务BP"


def support_role(project: dict[str, object], direction: str) -> str:
    if direction == "清欠减值":
        return "法务/客服/财务"
    if direction == "收入恢复":
        return "招商主管/项目运营"
    if direction == "成本压降":
        return "运营/采购/人力"
    if direction == "撤场尾盘":
        return "法务/运营/客服"
    return "运营/财务"


def measures(project: dict[str, object], direction: str) -> str:
    top_adverse = list(project.get("top_adverse", []))
    labels = [str(item["label"]) for item in top_adverse]
    if direction == "撤场尾盘":
        return "封住新增支出和临时采购；逐笔清收尾款、押金和未结算款；完成人员、物资和合同收尾，每月清单销项。"
    if direction == "清欠减值":
        return "建立一户一策清欠清单，压降账龄和减值增量；暂停新增赊欠和非必要支出；对大额欠费项目同步推进谈判、函告和司法清收。"
    if direction == "收入恢复":
        extra = "补收管理费和停车费" if any("停车" in label for label in labels) else "补签补收管理费和多经收入"
        return f"围绕收费率和空置去化提升收入；{extra}；对当月新增欠费执行周清单督办。"
    if direction == "成本压降":
        if any("人工成本" in label or "辞退福利" in label for label in labels):
            return "压缩编制和加班，优化排班；冻结非刚性办公和外包支出；按周复盘人工、三保和维保费用。"
        if any("维保" in label or "秩序" in label or "保洁" in label for label in labels):
            return "重谈三保和维保单价，合并低效岗位；严控临修和零星工程；能耗、三保、维修三张表按月对账。"
        return "冻结非经营支出和后台费用；按科目压减可控成本；异常支出逐笔审批并在月度会上复盘。"
    if direction == "回款止血":
        return "优先回款和清欠，减少当月现金流出；对存量应付和采购重新排期；每周复盘现金流入、流出和余额变化。"
    return "围绕收入恢复、费用压降和回款清收同步推进；每月复盘目标差额；未达标项目纳入专班督办。"


def annual_goal(project: dict[str, object], direction: str) -> str:
    q2_cf = q2_target(float(project["cashflow_202603_wan"]), "cashflow", str(project["status"]))
    q2_profit = q2_target(float(project["profit_2026_wan"]), "profit", str(project["status"]))
    if direction == "撤场尾盘":
        return f"6月末新增现金流流出基本归零，年内完成尾盘清收和收尾支出关闭，至少改善现金流{q2_cf}万元、减亏{q2_profit}万元。"
    return f"6月末现金流改善不少于{q2_cf}万元、减亏不少于{q2_profit}万元，三季度继续滚动复盘，年内推动月度现金流转正或明显收窄亏损。"


def monthly_action(project: dict[str, object], month: str) -> str:
    direction = str(project["direction"])
    if month.endswith("-04"):
        return "完成原因拆解、责任分工和行动项下发"
    if month.endswith("-05"):
        if direction == "收入恢复":
            return "重点推进收费率和多经回款，核销异常欠费"
        if direction == "清欠减值":
            return "推进大额欠费谈判和函告，锁定减值增量"
        if direction == "撤场尾盘":
            return "清理尾盘支出和未结事项，落实回款清单"
        return "执行编制、三保、维保和办公费用压降"
    return "复盘Q2目标达成情况，未达标项纳入大区督办"


def enrich_projects(detail_rows: list[dict[str, object]], subject_analysis: dict[str, dict[str, object]]) -> list[dict[str, object]]:
    projects = []
    project_map = subject_analysis["projects"]
    for row in detail_rows:
        project_subjects = project_map.get(str(row["code"]), {})
        enriched = dict(row)
        enriched["top_adverse"] = project_subjects.get("top_adverse", [])
        enriched["top_favorable"] = project_subjects.get("top_favorable", [])
        enriched["revenue_delta_wan"] = float(project_subjects.get("revenue_delta_wan", 0.0))
        enriched["cost_delta_wan"] = float(project_subjects.get("cost_delta_wan", 0.0))
        enriched["profit_delta_from_mgmt_wan"] = float(project_subjects.get("profit_delta_from_mgmt_wan", 0.0))
        enriched["direction"] = issue_direction(enriched)
        enriched["main_drag"] = combine_subject_labels(enriched["top_adverse"])
        enriched["responsible_role"] = owner_role(enriched)
        enriched["support_role"] = support_role(enriched, str(enriched["direction"]))
        enriched["key_measures"] = measures(enriched, str(enriched["direction"]))
        enriched["q2_cashflow_target_wan"] = q2_target(float(enriched["cashflow_202603_wan"]), "cashflow", str(enriched["status"]))
        enriched["q2_profit_target_wan"] = q2_target(float(enriched["profit_2026_wan"]), "profit", str(enriched["status"]))
        enriched["annual_goal"] = annual_goal(enriched, str(enriched["direction"]))
        projects.append(enriched)
    projects.sort(key=lambda item: (str(item["priority"]), float(item["cashflow_202603_wan"]), float(item["profit_2026_wan"])))
    return projects


def number_format() -> str:
    return '#,##0;[Red](#,##0);-'


def percent_format() -> str:
    return '0.00%;[Red](0.00%);-'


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


def add_overview_sheet(workbook: Workbook, summary: dict[str, object], area_rows: list[dict[str, object]], projects: list[dict[str, object]]) -> None:
    sheet = workbook.active
    sheet.title = "整体盘点"
    headers = ["指标", "值"]
    write_title(sheet, "2026年3月双亏组织止损整体盘点", len(headers))
    set_style(sheet.cell(row=2, column=1, value="单位：万元；双亏定义为当前利润和经营性净现金流同时为负。"), fill=SUB_HEADER_FILL, align="left")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)

    metrics = [
        ("双亏组织数", int(summary["double_loss_count"])),
        ("利润合计", int(round(float(summary["total_profit_2026_wan"])))),
        ("经营性净现金流合计", int(round(float(summary["total_cashflow_202603_wan"])))),
        ("负现金流组织匹配率", float(summary["match_rate"] or 0)),
        ("未匹配负现金流组织数", int(summary["unmatched_negative_cashflow_count"])),
        ("A类重点组织数", sum(1 for row in projects if row["priority"] == "A")),
    ]
    for offset, (label, value) in enumerate(metrics, start=4):
        set_style(sheet.cell(row=offset, column=1, value=label))
        cell = sheet.cell(row=offset, column=2, value=value)
        set_style(cell)
        cell.number_format = percent_format() if label == "负现金流组织匹配率" else number_format()

    start = 11
    area_headers = ["城区", "双亏组织数", "利润", "经营性净现金流", "存量", "撤场", "A类", "B类", "C类"]
    for idx, header in enumerate(area_headers, start=1):
        set_style(sheet.cell(row=start, column=idx, value=header), fill=HEADER_FILL, bold=True)
    for row_idx, item in enumerate(area_rows, start=start + 1):
        values = [item["area"], item["double_loss_org_count"], item["profit_2026_wan"], item["cashflow_202603_wan"], item["stock_project_count"], item["exit_project_count"], item["a_count"], item["b_count"], item["c_count"]]
        for col_idx, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            set_style(cell)
            if col_idx >= 2:
                cell.number_format = number_format()


def area_focus(area: str, top_adverse: list[dict[str, object]]) -> str:
    labels = [str(item["label"]) for item in top_adverse]
    if area == "上海睿家":
        return "先处理售楼处和商业项目的收入缺口、减值和空置去化。"
    if area == "安徽":
        return "聚焦物流港、公建项目和低效分公司，推进回款和费用压降。"
    if area == "山东":
        return "优先止住公建大项目现金流失血，区分经营问题和应收减值。"
    if area == "苏州":
        return "围绕城区平台和存量住宅项目推进收费修复、费用压降和清欠。"
    if area == "浙锡":
        return "对商用物业和分公司平台压减费用，收缩低效支出。"
    if area == "职能部门":
        return "先厘清费用归集口径，再压降后台和非经营支出。"
    if any(label == "资产减值损失" for label in labels):
        return "重点盯减值对应的应收清欠和账龄压降。"
    if any("收入" in label for label in labels):
        return "重点修复收费、停车和多经收入。"
    return "围绕人工、三保、维保和办公费用推进降本。"


def add_area_sheet(workbook: Workbook, area_rows: list[dict[str, object]], subject_analysis: dict[str, dict[str, object]]) -> None:
    sheet = workbook.create_sheet("城区汇总")
    headers = ["城区", "双亏组织数", "利润", "经营性净现金流", "主拖累科目", "代表组织", "止损重点"]
    write_title(sheet, "双亏组织城区汇总", len(headers))
    set_style(sheet.cell(row=2, column=1, value="城区判断同时结合双亏数量、现金流压力和管报主要拖累科目。"), fill=SUB_HEADER_FILL, align="left")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)

    area_subjects = subject_analysis["areas"]
    project_by_area: dict[str, list[dict[str, object]]] = defaultdict(list)
    for item in subject_analysis["projects"].values():
        project_by_area[str(item["area"])].append(item)

    for row_idx, area_row in enumerate(area_rows, start=4):
        area = str(area_row["area"])
        area_analysis = area_subjects.get(area, {})
        top_adverse = area_analysis.get("top_subject_impacts", [])
        reps = sorted(project_by_area.get(area, []), key=lambda item: float(item["cashflow_202603_wan"]))[:3]
        representative = "；".join(f"{item['org']}({float(item['cashflow_202603_wan']):.2f})" for item in reps) or "无"
        values = [area, area_row["double_loss_org_count"], area_row["profit_2026_wan"], area_row["cashflow_202603_wan"], combine_subject_labels(top_adverse), representative, area_focus(area, top_adverse)]
        for col_idx, value in enumerate(values, start=1):
            align = "left" if col_idx in {5, 6, 7} else "center"
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            set_style(cell, align=align)
            if col_idx in {2, 3, 4}:
                cell.number_format = number_format()


def apply_priority_fill(sheet, row_idx: int, priority: str) -> None:
    fill = HIGH_FILL if priority == "A" else MEDIUM_FILL if priority == "B" else LOW_FILL
    for col_idx in range(1, 21):
        if col_idx in {1, 2, 3, 4, 13, 14, 17, 18, 19, 20}:
            sheet.cell(row_idx, col_idx).fill = fill


def add_plan_sheet(workbook: Workbook, projects: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("止损清单")
    headers = ["优先级", "城区", "代码", "组织/项目", "类别", "状态", "物业属性", "利润", "经营性净现金流", "收入", "经营成本", "资产减值", "主要拖累科目", "止损方向", "Q2现金流改善目标", "Q2减亏目标", "年度目标", "关键措施", "责任人", "协同责任"]
    write_title(sheet, "双亏组织止损清单", len(headers))
    set_style(sheet.cell(row=2, column=1, value="责任人字段先按责任岗位落位；发布时可直接替换为实名。"), fill=CAUTION_FILL, align="left")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)

    for row_idx, project in enumerate(projects, start=4):
        values = [project["priority"], project["area"], project["code"], project["org"], project["org_kind"], project["status"], project["property"], project["profit_2026_wan"], project["cashflow_202603_wan"], project["revenue_202603_wan"], project["cost_202603_wan"], project["impairment_202603_wan"], project["main_drag"], project["direction"], project["q2_cashflow_target_wan"], project["q2_profit_target_wan"], project["annual_goal"], project["key_measures"], project["responsible_role"], project["support_role"]]
        for col_idx, value in enumerate(values, start=1):
            align = "left" if col_idx in {13, 17, 18} else "center"
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            set_style(cell, align=align)
            if col_idx in {8, 9, 10, 11, 12, 15, 16}:
                cell.number_format = number_format()
        apply_priority_fill(sheet, row_idx, str(project["priority"]))


def add_tracking_sheet(workbook: Workbook, projects: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("月度跟踪模板")
    headers = ["月份", "优先级", "城区", "代码", "组织/项目", "责任人", "当月现金流改善目标", "当月减亏目标", "当月动作", "实际现金流改善", "实际减亏", "偏差说明", "下月动作"]
    write_title(sheet, "双亏组织月度跟踪模板", len(headers))
    note = "建议节奏：每月3日前项目报送，5日前城区复核，8日前大区汇总通报，连续两月未达标项目升级督办。"
    set_style(sheet.cell(row=2, column=1, value=note), fill=CAUTION_FILL, align="left")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    for idx, header in enumerate(headers, start=1):
        set_style(sheet.cell(row=3, column=idx, value=header), fill=HEADER_FILL, bold=True)

    month_factors = [("2026-04", 0.3), ("2026-05", 0.3), ("2026-06", 0.4)]
    row_idx = 4
    for project in projects:
        for month, factor in month_factors:
            values = [month, project["priority"], project["area"], project["code"], project["org"], project["responsible_role"], int(round(float(project["q2_cashflow_target_wan"]) * factor)), int(round(float(project["q2_profit_target_wan"]) * factor)), monthly_action(project, month), None, None, "", ""]
            for col_idx, value in enumerate(values, start=1):
                align = "left" if col_idx in {9, 12, 13} else "center"
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                set_style(cell, align=align)
                if col_idx in {7, 8, 10, 11}:
                    cell.number_format = number_format()
            row_idx += 1


def build_workbook(path: Path, summary: dict[str, object], area_rows: list[dict[str, object]], projects: list[dict[str, object]], subject_analysis: dict[str, dict[str, object]]) -> None:
    workbook = Workbook()
    add_overview_sheet(workbook, summary, area_rows, projects)
    add_area_sheet(workbook, area_rows, subject_analysis)
    add_plan_sheet(workbook, projects)
    add_tracking_sheet(workbook, projects)
    workbook.save(path)


def top_projects_text(projects: list[dict[str, object]], limit: int = 3) -> str:
    rows = sorted(projects, key=lambda item: float(item["cashflow_202603_wan"]))[:limit]
    return "；".join(f"{item['org']}，经营性净现金流{float(item['cashflow_202603_wan']):.2f}万元、利润{float(item['profit_2026_wan']):.2f}万元" for item in rows)


def build_report(path: Path, summary: dict[str, object], area_rows: list[dict[str, object]], projects: list[dict[str, object]], subject_analysis: dict[str, dict[str, object]], unmatched_rows: list[dict[str, object]]) -> None:
    projects_by_area: dict[str, list[dict[str, object]]] = defaultdict(list)
    for item in projects:
        projects_by_area[str(item["area"])].append(item)

    lines = [
        "# 2026年3月双亏组织止损方案",
        "",
        "## 一、整体盘点",
        "",
        f"当前纳入止损台账的双亏组织共 **{int(summary['double_loss_count'])}** 个，利润合计 **{float(summary['total_profit_2026_wan']):.2f}万元**，经营性净现金流合计 **{float(summary['total_cashflow_202603_wan']):.2f}万元**。负现金流组织与管报利润匹配率 **{float(summary['match_rate'] or 0):.2%}**，另有 **{int(summary['unmatched_negative_cashflow_count'])}** 个负现金流组织暂未在202603管报项目表匹配到利润行，需由城区复核。",
        "",
        "整体压力主要集中在 **山东、华东职能、上海睿家、安徽、苏州** 五类对象。",
        f"按现金流压力看，前三位分别为：{top_projects_text(projects)}。",
        "",
        "## 二、城区汇总",
        "",
        "| 城区 | 双亏组织数 | 利润(万元) | 经营性净现金流(万元) | 存量 | 撤场 | 止损重点 |",
        "| --- | ---: | ---: | ---: | ---: | ---: | --- |",
    ]
    area_subjects = subject_analysis["areas"]
    for area_row in area_rows:
        area = str(area_row["area"])
        lines.append(f"| {area} | {int(area_row['double_loss_org_count'])} | {float(area_row['profit_2026_wan']):.2f} | {float(area_row['cashflow_202603_wan']):.2f} | {int(area_row['stock_project_count'])} | {int(area_row['exit_project_count'])} | {area_focus(area, area_subjects.get(area, {}).get('top_subject_impacts', []))} |")
    lines.extend(["", "## 三、按城区细分科目盘点", ""])
    for area_row in area_rows:
        area = str(area_row["area"])
        top_adverse = area_subjects.get(area, {}).get("top_subject_impacts", [])
        lines.append(f"### {area}")
        lines.append(f"{area} 当前双亏组织 {int(area_row['double_loss_org_count'])} 个，利润 **{float(area_row['profit_2026_wan']):.2f}万元**，经营性净现金流 **{float(area_row['cashflow_202603_wan']):.2f}万元**。按管报细分科目分析，主要拖累科目为：{combine_subject_labels(top_adverse)}。")
        reps = sorted(projects_by_area.get(area, []), key=lambda item: float(item["cashflow_202603_wan"]))[:3]
        for item in reps:
            lines.append(f"- {item['org']}：利润 {float(item['profit_2026_wan']):.2f}万元，经营性净现金流 {float(item['cashflow_202603_wan']):.2f}万元；主要拖累科目为 {item['main_drag']}。止损动作：{item['key_measures']}")
        lines.append("")
    lines.extend([
        "## 四、双亏组织明细",
        "",
        "| 优先级 | 城区 | 组织/项目 | 利润(万元) | 经营性净现金流(万元) | 止损方向 | Q2现金流改善目标 | Q2减亏目标 | 责任人 |",
        "| --- | --- | --- | ---: | ---: | --- | ---: | ---: | --- |",
    ])
    for item in projects:
        lines.append(f"| {item['priority']} | {item['area']} | {item['org']} | {float(item['profit_2026_wan']):.2f} | {float(item['cashflow_202603_wan']):.2f} | {item['direction']} | {int(item['q2_cashflow_target_wan'])} | {int(item['q2_profit_target_wan'])} | {item['responsible_role']} |")
    lines.extend([
        "",
        "## 五、推进机制",
        "",
        "- 责任人按“城区负责人/项目经理/财务BP”或对应职能岗位落位，A类组织逐项建账，B类组织纳入城区重点跟踪，C类组织按清单闭环。",
        "- 每月3日前项目报送当月进度，5日前城区复核，8日前大区经营与财务联合通报。",
        "- 连续两月未达目标的组织，升级为大区督办事项，重新校准目标、资源和责任。",
        "- 对未匹配利润行的负现金流组织，先由城区在4月内补齐利润口径，再决定是否纳入下一轮双亏清单。",
    ])
    if unmatched_rows:
        lines.extend(["", "未匹配利润行的负现金流组织包括："])
        for row in unmatched_rows:
            lines.append(f"- {row['org']}（{row['code']}），当前经营性净现金流 {float(row['cashflow_202603_wan']):.2f}万元。")
    path.write_text("\n".join(lines), encoding="utf-8")


def build_notice(path: Path, period: str, workbook_path: Path, report_path: Path, projects: list[dict[str, object]]) -> None:
    lines = [
        f"# 关于发布{period}双亏组织止损台账并开展月度督办的通知",
        "",
        "各城区、各职能条线：",
        "",
        f"根据{period}管理报表和经营现金流底稿，现启动双亏组织止损专项跟踪。本次纳入范围共 {len(projects)} 个双亏对象，按台账推进落实。",
        "",
        "## 一、工作目标",
        "",
        "- 对照台账逐项明确止损目标、关键措施、责任人和完成时点。",
        "- 聚焦现金流改善、减亏、清欠和撤场收口四类结果，按月复盘达成情况。",
        "- 连续两月未达标项目纳入专项督办。",
        "",
        "## 二、责任分工",
        "",
        "- 城区负责人：负责目标审核、资源协调和进度复核。",
        "- 项目经理或对应管理单元负责人：负责止损动作落地和结果反馈。",
        "- 财务BP：负责利润、现金流、减值和回款数据复核。",
        "- 大区经营与财务：负责月度汇总通报和异常项目督办。",
        "",
        "## 三、报送安排",
        "",
        "- 每月3日前：责任人更新当月进展、差额原因和下月动作。",
        "- 每月5日前：城区完成汇总复核并提交意见。",
        "- 每月8日前：大区完成统一通报并明确督办事项。",
        "- 收到台账后2个工作日内：补全实名责任人并确认首轮措施。",
        "",
        "## 四、附件",
        "",
        f"- 止损台账：{workbook_path}",
        f"- 止损方案：{report_path}",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")


def main() -> None:
    args = parse_args()
    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    current_workbook = Path(args.current_workbook).resolve()
    prior_workbook = Path(args.prior_workbook).resolve()
    cashflow_workbook = Path(args.cashflow_workbook).resolve()

    current_map = sheet_rows(current_workbook, MGMT_PROJECT_SHEET_INDEX)
    prior_map = sheet_rows(prior_workbook, MGMT_PROJECT_SHEET_INDEX)
    cashflow_rows = load_cashflow_rows(cashflow_workbook)
    detail_rows, unmatched_rows, summary = build_double_loss_rows(current_map, prior_map, cashflow_rows)
    area_rows = build_area_summary(detail_rows)

    detail_csv = output_dir / f"double_loss_detail_{args.report_period}.csv"
    area_csv = output_dir / f"double_loss_area_summary_{args.report_period}.csv"
    unmatched_csv = output_dir / f"double_loss_unmatched_negative_cashflow_{args.report_period}.csv"
    summary_json = output_dir / f"double_loss_summary_{args.report_period}.json"
    write_csv(detail_csv, detail_rows)
    write_csv(area_csv, area_rows)
    write_csv(unmatched_csv, unmatched_rows)
    summary_json.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    subject_analysis = load_subject_analysis(detail_rows, current_workbook, prior_workbook)
    analysis_json = output_dir / f"double_loss_mgmt_analysis_{args.report_period}.json"
    analysis_json.write_text(json.dumps(subject_analysis, ensure_ascii=False, indent=2), encoding="utf-8")

    projects = enrich_projects(detail_rows, subject_analysis)
    workbook_path = output_dir / f"双亏组织止损台账_{args.report_period}.xlsx"
    report_path = output_dir / f"双亏组织止损方案_{args.report_period}.md"
    notice_path = output_dir / f"双亏组织止损推进通知_{args.report_period}.md"
    build_workbook(workbook_path, summary, area_rows, projects, subject_analysis)
    build_report(report_path, summary, area_rows, projects, subject_analysis, unmatched_rows)
    build_notice(notice_path, args.report_period, workbook_path, report_path, projects)

    print(json.dumps({"detail_csv": str(detail_csv), "area_csv": str(area_csv), "unmatched_csv": str(unmatched_csv), "summary_json": str(summary_json), "analysis_json": str(analysis_json), "workbook": str(workbook_path), "report": str(report_path), "notice": str(notice_path), "double_loss_count": summary["double_loss_count"], "match_rate": summary["match_rate"]}, ensure_ascii=False))


if __name__ == "__main__":
    main()
