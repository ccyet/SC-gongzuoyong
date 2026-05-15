from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


COMPARE_SCRIPT = Path(__file__).with_name("compare_area_mgmt_reports.py")
OUTPUT_DIR = Path(__file__).resolve().parents[3] / "output" / "spreadsheet"

SUMMARY_METRICS = [
    ("收入", "revenue"),
    ("利润总额", "profit_total"),
    ("资产减值损失", "impairment_loss"),
    ("经营成本", "operating_cost_total"),
]

COST_BUCKETS = [
    ("人工成本", "labor_cost"),
    ("三保成本", "security_cleaning_greening"),
    ("维保成本", "maintenance_cost"),
    ("公共能耗成本", "energy_cost"),
    ("办公折摊及分摊成本", "office_and_allocated_cost"),
    ("增值服务成本", "value_added_cost"),
]

FOCUS_AREAS = [
    "苏州",
    "上海睿商",
    "上海睿家",
    "山东",
    "安徽",
    "楼宇",
    "中和",
    "IFM",
    "职能部门",
    "其他协同",
]

THIN_GRAY = Side(style="thin", color="D9D9D9")
TITLE_FILL = PatternFill("solid", fgColor="DDEBF7")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_HEADER_FILL = PatternFill("solid", fgColor="D9E2F3")
CAUTION_FILL = PatternFill("solid", fgColor="FFF2CC")
GOOD_FILL = PatternFill("solid", fgColor="E2F0D9")
BAD_FILL = PatternFill("solid", fgColor="FCE4D6")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成可导入飞书的城区管报同比分析工作簿。")
    parser.add_argument("--current-workbook", required=True, help="当前期管报路径。")
    parser.add_argument("--prior-workbook", required=True, help="去年同期管报路径。")
    parser.add_argument("--current-label", default="2026年3月累计", help="当前期显示名称。")
    parser.add_argument("--prior-label", default="2025年3月累计", help="去年同期显示名称。")
    parser.add_argument(
        "--output",
        default=str(OUTPUT_DIR / "华东大区管报同比分析_202603_vs_202503.xlsx"),
        help="输出工作簿路径。",
    )
    return parser.parse_args()


def run_compare(current_workbook: Path, prior_workbook: Path) -> list[dict[str, object]]:
    command = [
        sys.executable,
        "-X",
        "utf8",
        str(COMPARE_SCRIPT),
        "--current-workbook",
        str(current_workbook),
        "--prior-workbook",
        str(prior_workbook),
        "--format",
        "json",
        "--unit",
        "wan",
    ]
    result = subprocess.run(
        command,
        check=True,
        capture_output=True,
        text=True,
        encoding="utf-8",
        cwd=str(COMPARE_SCRIPT.parent),
    )
    payload = json.loads(result.stdout)
    if isinstance(payload, dict) and "rows" in payload:
        return payload["rows"]
    if isinstance(payload, list):
        return payload
    raise ValueError("对比脚本输出格式异常。")


def build_row_map(rows: list[dict[str, object]]) -> dict[str, dict[str, float]]:
    row_map: dict[str, dict[str, float]] = {}
    for row in rows:
        row_map[str(row["area"])] = {key: float(value) for key, value in row.items() if key != "area"}
    return row_map


def workbook_number_format() -> str:
    return '#,##0;[Red](#,##0);-'


def percent_format() -> str:
    return '0.00%;[Red](0.00%);-'


def set_cell_style(cell, *, bold: bool = False, fill: PatternFill | None = None, align: str = "center") -> None:
    cell.font = Font(name="Microsoft YaHei", size=10, bold=bold, color="FFFFFF" if fill == HEADER_FILL else "000000")
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
    if fill is not None:
        cell.fill = fill


def write_title(sheet, title: str, max_col: int) -> None:
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    cell = sheet.cell(row=1, column=1, value=title)
    cell.font = Font(name="Microsoft YaHei", size=12, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = TITLE_FILL
    cell.border = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
    sheet.row_dimensions[1].height = 24


def add_overview_sheet(workbook: Workbook, areas: list[str], current_label: str, prior_label: str) -> dict[str, int]:
    sheet = workbook.active
    sheet.title = "城区总览"
    headers = [
        "城区",
        f"收入({current_label})",
        f"收入({prior_label})",
        "收入同比额",
        "收入同比率",
        f"利润总额({current_label})",
        f"利润总额({prior_label})",
        "利润同比额",
        "利润同比率",
        f"资产减值损失({current_label})",
        f"资产减值损失({prior_label})",
        "资产减值损失同比额",
        f"经营成本({current_label})",
        f"经营成本({prior_label})",
        "经营成本同比额",
    ]
    write_title(sheet, "华东大区管理报表同比分析总览", len(headers))
    sheet.cell(row=2, column=1, value="单位：万元；取社商拆分至区域报表中核算项目为空的汇总行。")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_cell_style(sheet.cell(row=2, column=1), fill=SUB_HEADER_FILL, align="left")
    for index, header in enumerate(headers, start=1):
        cell = sheet.cell(row=3, column=index, value=header)
        set_cell_style(cell, bold=True, fill=HEADER_FILL, align="center")
    sheet.freeze_panes = "A4"

    total_row = 4
    sheet.cell(row=total_row, column=1, value="合计")
    set_cell_style(sheet.cell(row=total_row, column=1), bold=True, fill=SUB_HEADER_FILL, align="center")

    start_area_row = 5
    area_row_map: dict[str, int] = {}
    for offset, area in enumerate(areas):
        row_idx = start_area_row + offset
        area_row_map[area] = row_idx
        set_cell_style(sheet.cell(row=row_idx, column=1, value=area), align="center")

    end_area_row = start_area_row + len(areas) - 1
    value_columns = [2, 3, 6, 7, 10, 11, 13, 14]
    diff_columns = [4, 8, 12, 15]
    rate_columns = [5, 9]

    for col_idx in value_columns:
        col_letter = get_column_letter(col_idx)
        cell = sheet.cell(row=total_row, column=col_idx, value=f"=SUM({col_letter}{start_area_row}:{col_letter}{end_area_row})")
        set_cell_style(cell, bold=True, fill=SUB_HEADER_FILL)
        cell.number_format = workbook_number_format()

    diff_formulas = {
        4: "=B4-C4",
        8: "=F4-G4",
        12: "=J4-K4",
        15: "=M4-N4",
    }
    for col_idx, formula in diff_formulas.items():
        cell = sheet.cell(row=total_row, column=col_idx, value=formula)
        set_cell_style(cell, bold=True, fill=SUB_HEADER_FILL)
        cell.number_format = workbook_number_format()

    rate_formulas = {
        5: "=IFERROR(D4/C4,0)",
        9: "=IFERROR(H4/G4,0)",
    }
    for col_idx, formula in rate_formulas.items():
        cell = sheet.cell(row=total_row, column=col_idx, value=formula)
        set_cell_style(cell, bold=True, fill=SUB_HEADER_FILL)
        cell.number_format = percent_format()

    for row_idx in range(start_area_row, end_area_row + 1):
        for col_idx in value_columns + diff_columns + rate_columns:
            cell = sheet.cell(row=row_idx, column=col_idx)
            cell.border = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if col_idx in rate_columns:
                cell.number_format = percent_format()
            else:
                cell.number_format = workbook_number_format()

    sheet.column_dimensions["A"].width = 18
    for col in "BCDFGHJKLMNO":
        sheet.column_dimensions[col].width = 14
    sheet.column_dimensions["E"].width = 11
    sheet.column_dimensions["I"].width = 11
    return area_row_map


def populate_overview(sheet, area_row_map: dict[str, int], row_map: dict[str, dict[str, float]]) -> None:
    for area, metrics in row_map.items():
        row_idx = area_row_map[area]
        sheet.cell(row=row_idx, column=2, value=metrics["revenue_current"])
        sheet.cell(row=row_idx, column=3, value=metrics["revenue_prior"])
        sheet.cell(row=row_idx, column=4, value=f"=B{row_idx}-C{row_idx}")
        sheet.cell(row=row_idx, column=5, value=f"=IFERROR(D{row_idx}/C{row_idx},0)")
        sheet.cell(row=row_idx, column=6, value=metrics["profit_total_current"])
        sheet.cell(row=row_idx, column=7, value=metrics["profit_total_prior"])
        sheet.cell(row=row_idx, column=8, value=f"=F{row_idx}-G{row_idx}")
        sheet.cell(row=row_idx, column=9, value=f"=IFERROR(H{row_idx}/G{row_idx},0)")
        sheet.cell(row=row_idx, column=10, value=metrics["impairment_loss_current"])
        sheet.cell(row=row_idx, column=11, value=metrics["impairment_loss_prior"])
        sheet.cell(row=row_idx, column=12, value=f"=J{row_idx}-K{row_idx}")
        sheet.cell(row=row_idx, column=13, value=metrics["operating_cost_total_current"])
        sheet.cell(row=row_idx, column=14, value=metrics["operating_cost_total_prior"])
        sheet.cell(row=row_idx, column=15, value=f"=M{row_idx}-N{row_idx}")


def add_profit_bridge_sheet(workbook: Workbook, rows: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("利润桥归因")
    headers = [
        "城区",
        "收入同比额",
        "经营成本同比额",
        "减值同比额",
        "利润同比额",
        "收入变化对利润影响",
        "成本变化对利润影响",
        "减值变化对利润影响",
        "其他影响",
        "利润校验",
        "核心判断",
    ]
    write_title(sheet, "利润变化归因桥", len(headers))
    sheet.cell(row=2, column=1, value="收入减少为负贡献；成本和减值下降为正贡献。")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_cell_style(sheet.cell(row=2, column=1), fill=SUB_HEADER_FILL, align="left")
    for index, header in enumerate(headers, start=1):
        set_cell_style(sheet.cell(row=3, column=index, value=header), bold=True, fill=HEADER_FILL, align="center")

    sorted_rows = sorted(rows, key=lambda item: float(item["profit_total_diff"]))
    for offset, row in enumerate(sorted_rows, start=4):
        area = str(row["area"])
        revenue_diff = float(row["revenue_diff"])
        cost_diff = float(row["operating_cost_total_diff"])
        impairment_diff = float(row["impairment_loss_diff"])
        profit_diff = float(row["profit_total_diff"])
        set_cell_style(sheet.cell(row=offset, column=1, value=area), align="center")
        for col_idx, value in enumerate([revenue_diff, cost_diff, impairment_diff, profit_diff], start=2):
            cell = sheet.cell(row=offset, column=col_idx, value=value)
            set_cell_style(cell)
            cell.number_format = workbook_number_format()
        formula_map = {
            6: f"=B{offset}",
            7: f"=-C{offset}",
            8: f"=-D{offset}",
            9: f"=E{offset}-F{offset}-G{offset}-H{offset}",
            10: f"=SUM(F{offset}:I{offset})",
        }
        for col_idx, formula in formula_map.items():
            cell = sheet.cell(row=offset, column=col_idx, value=formula)
            set_cell_style(cell)
            cell.number_format = workbook_number_format()
        judgment = build_profit_bridge_judgment(revenue_diff, cost_diff, impairment_diff)
        set_cell_style(sheet.cell(row=offset, column=11, value=judgment), align="left")

    sheet.freeze_panes = "A4"
    for col, width in {"A": 18, "B": 12, "C": 14, "D": 12, "E": 12, "F": 16, "G": 16, "H": 16, "I": 12, "J": 12, "K": 36}.items():
        sheet.column_dimensions[col].width = width


def build_profit_bridge_judgment(revenue_diff: float, cost_diff: float, impairment_diff: float) -> str:
    parts: list[str] = []
    if revenue_diff < 0:
        parts.append(f"收入减少{abs(revenue_diff):.2f}")
    elif revenue_diff > 0:
        parts.append(f"收入增加{revenue_diff:.2f}")
    if cost_diff > 0:
        parts.append(f"成本增加{cost_diff:.2f}")
    elif cost_diff < 0:
        parts.append(f"成本压降{abs(cost_diff):.2f}")
    if impairment_diff > 0:
        parts.append(f"减值增加{impairment_diff:.2f}")
    elif impairment_diff < 0:
        parts.append(f"减值减少{abs(impairment_diff):.2f}")
    return "，".join(parts[:3])


def add_cost_sheet(workbook: Workbook, areas: list[str], row_map: dict[str, dict[str, float]], current_label: str, prior_label: str) -> None:
    sheet = workbook.create_sheet("成本结构")
    headers = ["城区"]
    for label, _ in COST_BUCKETS:
        headers.extend([f"{label}({current_label})", f"{label}({prior_label})", f"{label}同比额"])
    write_title(sheet, "主要经营成本结构", len(headers))
    sheet.cell(row=2, column=1, value="单位：万元；成本科目为归拢口径，用于管理分析。")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_cell_style(sheet.cell(row=2, column=1), fill=SUB_HEADER_FILL, align="left")
    for index, header in enumerate(headers, start=1):
        set_cell_style(sheet.cell(row=3, column=index, value=header), bold=True, fill=HEADER_FILL, align="center")

    total_row = 4
    set_cell_style(sheet.cell(row=total_row, column=1, value="合计"), bold=True, fill=SUB_HEADER_FILL, align="center")
    start_area_row = 5
    end_area_row = start_area_row + len(areas) - 1

    for offset, area in enumerate(areas, start=start_area_row):
        set_cell_style(sheet.cell(row=offset, column=1, value=area), align="center")
        metrics = row_map[area]
        col_idx = 2
        for _, key in COST_BUCKETS:
            current_value = metrics[f"{key}_current"]
            prior_value = metrics[f"{key}_prior"]
            sheet.cell(row=offset, column=col_idx, value=current_value)
            sheet.cell(row=offset, column=col_idx + 1, value=prior_value)
            sheet.cell(row=offset, column=col_idx + 2, value=f"={get_column_letter(col_idx)}{offset}-{get_column_letter(col_idx + 1)}{offset}")
            for current_col in range(col_idx, col_idx + 3):
                cell = sheet.cell(row=offset, column=current_col)
                set_cell_style(cell)
                cell.number_format = workbook_number_format()
            col_idx += 3

    for col_idx in range(2, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        formula = f"=SUM({col_letter}{start_area_row}:{col_letter}{end_area_row})"
        if (col_idx - 2) % 3 == 2:
            base_col = col_idx - 2
            formula = f"={get_column_letter(base_col)}{total_row}-{get_column_letter(base_col + 1)}{total_row}"
        cell = sheet.cell(row=total_row, column=col_idx, value=formula)
        set_cell_style(cell, bold=True, fill=SUB_HEADER_FILL)
        cell.number_format = workbook_number_format()

    sheet.freeze_panes = "A4"
    sheet.column_dimensions["A"].width = 18
    for col_idx in range(2, len(headers) + 1):
        sheet.column_dimensions[get_column_letter(col_idx)].width = 13


def add_focus_sheet(workbook: Workbook, rows: list[dict[str, object]]) -> None:
    sheet = workbook.create_sheet("重点下钻")
    headers = [
        "优先级",
        "城区",
        "关注类型",
        "利润同比额",
        "收入同比额",
        "经营成本同比额",
        "减值同比额",
        "成本驱动1",
        "成本驱动2",
        "成本驱动3",
        "关键结论",
        "建议动作",
    ]
    write_title(sheet, "重点下钻清单", len(headers))
    sheet.cell(row=2, column=1, value="优先级按影响程度和管理价值综合排序。")
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    set_cell_style(sheet.cell(row=2, column=1), fill=SUB_HEADER_FILL, align="left")
    for index, header in enumerate(headers, start=1):
        set_cell_style(sheet.cell(row=3, column=index, value=header), bold=True, fill=HEADER_FILL, align="center")

    row_map = {str(row["area"]): row for row in rows}
    output_rows = [area for area in FOCUS_AREAS if area in row_map]
    for offset, area in enumerate(output_rows, start=4):
        row = row_map[area]
        profit_diff = float(row["profit_total_diff"])
        revenue_diff = float(row["revenue_diff"])
        cost_diff = float(row["operating_cost_total_diff"])
        impairment_diff = float(row["impairment_loss_diff"])
        drivers = top_cost_drivers(row)
        values = [
            offset - 3,
            area,
            focus_type(area, profit_diff),
            profit_diff,
            revenue_diff,
            cost_diff,
            impairment_diff,
            drivers[0],
            drivers[1],
            drivers[2],
            focus_conclusion(area, row),
            focus_action(area),
        ]
        for col_idx, value in enumerate(values, start=1):
            align = "left" if col_idx in {11, 12} else "center"
            cell = sheet.cell(row=offset, column=col_idx, value=value)
            if col_idx == 1:
                align = "center"
            set_cell_style(cell, align=align)
            if col_idx in {4, 5, 6, 7}:
                cell.number_format = workbook_number_format()
        style_focus_row(sheet, offset, profit_diff)

    notes_row = 4 + len(output_rows) + 2
    sheet.merge_cells(start_row=notes_row, start_column=1, end_row=notes_row, end_column=len(headers))
    note = (
        "提示：南京城区、苏州胜城、苏州长旅漕并入苏州；南京朗城作为独立合资公司列示；"
        "协同拆分为楼宇、中和、IFM、职能部门、其他协同。"
        "若办公折摊及分摊成本出现负值，先拆出内部结算和冲销项后再看经营变化。"
    )
    set_cell_style(sheet.cell(row=notes_row, column=1, value=note), fill=CAUTION_FILL, align="left")
    sheet.freeze_panes = "A4"
    widths = {"A": 8, "B": 14, "C": 12, "D": 12, "E": 12, "F": 14, "G": 12, "H": 18, "I": 18, "J": 18, "K": 42, "L": 32}
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width


def top_cost_drivers(row: dict[str, object]) -> list[str]:
    pairs: list[tuple[str, float]] = []
    for label, key in COST_BUCKETS:
        diff = float(row[f"{key}_diff"])
        if abs(diff) < 0.01:
            continue
        pairs.append((label, diff))
    pairs.sort(key=lambda item: abs(item[1]), reverse=True)
    result = []
    for label, diff in pairs[:3]:
        direction = "+" if diff > 0 else ""
        result.append(f"{label}{direction}{diff:.2f}")
    while len(result) < 3:
        result.append("")
    return result


def focus_type(area: str, profit_diff: float) -> str:
    if area in {"楼宇", "中和", "IFM", "职能部门", "其他协同"}:
        return "协同拆分"
    if profit_diff >= 0:
        return "改善样本"
    return "业绩承压"


def focus_conclusion(area: str, row: dict[str, object]) -> str:
    revenue_diff = float(row["revenue_diff"])
    cost_diff = float(row["operating_cost_total_diff"])
    impairment_diff = float(row["impairment_loss_diff"])
    profit_diff = float(row["profit_total_diff"])
    if area == "苏州":
        return (
            f"收入减少{abs(revenue_diff):.2f}，三保和维保合计增加"
            f"{float(row['security_cleaning_greening_diff']) + float(row['maintenance_cost_diff']):.2f}，"
            f"减值增加{impairment_diff:.2f}，利润减少{abs(profit_diff):.2f}。"
        )
    if area == "上海睿商":
        return f"收入减少{abs(revenue_diff):.2f}，人工、维保和减值合计拖累{float(row['labor_cost_diff']) + float(row['maintenance_cost_diff']) + impairment_diff:.2f}，利润减少{abs(profit_diff):.2f}。"
    if area == "上海睿家":
        return f"收入减少{abs(revenue_diff):.2f}，增值服务成本增加{float(row['value_added_cost_diff']):.2f}、减值增加{impairment_diff:.2f}，利润转为亏损{abs(float(row['profit_total_current'])):.2f}。"
    if area == "山东":
        return f"收入减少{abs(revenue_diff):.2f}，成本压降{abs(cost_diff):.2f}仍未覆盖减值增加{impairment_diff:.2f}，利润减少{abs(profit_diff):.2f}。"
    if area == "安徽":
        return f"收入减少{abs(revenue_diff):.2f}，但成本压降{abs(cost_diff):.2f}、减值减少{abs(impairment_diff):.2f}，利润改善{profit_diff:.2f}。"
    if area == "楼宇":
        return f"收入同比{revenue_diff:.2f}，成本同比{cost_diff:.2f}，减值同比{impairment_diff:.2f}，重点核查运维条线与内部抵消后利润变化{profit_diff:.2f}。"
    if area == "中和":
        return f"收入同比{revenue_diff:.2f}，成本同比{cost_diff:.2f}，减值同比{impairment_diff:.2f}，需拆分中和长城本部和业务组看利润变化{profit_diff:.2f}。"
    if area == "职能部门":
        return f"收入同比{revenue_diff:.2f}，成本同比{cost_diff:.2f}，减值同比{impairment_diff:.2f}，重点看本部和分公司费用归集对利润{profit_diff:.2f}的影响。"
    if area == "IFM":
        return f"收入同比{revenue_diff:.2f}，成本同比{cost_diff:.2f}，减值同比{impairment_diff:.2f}，拆分金融、科技、医疗主体看利润变化{profit_diff:.2f}。"
    if area == "其他协同":
        return f"收入同比{revenue_diff:.2f}，成本同比{cost_diff:.2f}，减值同比{impairment_diff:.2f}，拆分一格智慧、金地长城、兴化长城等主体看利润变化{profit_diff:.2f}。"
    return f"收入同比{revenue_diff:.2f}，成本同比{cost_diff:.2f}，减值同比{impairment_diff:.2f}，利润同比{profit_diff:.2f}。"


def focus_action(area: str) -> str:
    action_map = {
        "苏州": "按项目拆分三保、维保增量，核查单价、面积变动和一次性维修事项。",
        "上海睿商": "分项目核查人工编制、维保支出和新增减值计提，追清利润回落来源。",
        "上海睿家": "下钻到项目看增值服务投放回收和减值计提明细，确认亏损项目清单。",
        "山东": "核对减值增加对应项目及回款状态，区分一次性计提和持续经营压力。",
        "安徽": "复盘降本动作的可复制项，同时核查维保和能耗回升的可控性。",
        "楼宇": "拆分运维、工程、内部抵消和一应楼宇数据拆分，复核真实经营利润。",
        "中和": "分开看中和长城本部、项目群和业务组，识别利润改善或承压的具体项目。",
        "职能部门": "复核区域本部、分公司和管理平台的费用归集及分摊口径。",
        "IFM": "拆分金融、科技、医疗主体，识别高波动组织。",
        "其他协同": "拆分一格智慧、金地长城、兴化长城等主体，识别高波动组织。",
    }
    return action_map.get(area, "")


def style_focus_row(sheet, row_idx: int, profit_diff: float) -> None:
    fill = BAD_FILL if profit_diff < 0 else GOOD_FILL
    for col_idx in range(1, 13):
        cell = sheet.cell(row=row_idx, column=col_idx)
        if col_idx in {1, 2, 3, 8, 9, 10, 11, 12}:
            cell.fill = fill


def verify_workbook(output_path: Path) -> None:
    from openpyxl import load_workbook

    workbook = load_workbook(output_path, data_only=False)
    expected = {"城区总览", "利润桥归因", "成本结构", "重点下钻"}
    missing = expected - set(workbook.sheetnames)
    if missing:
        raise RuntimeError(f"工作簿缺少工作表: {sorted(missing)}")


def main() -> None:
    args = parse_args()
    current_workbook = Path(args.current_workbook).resolve()
    prior_workbook = Path(args.prior_workbook).resolve()
    output_path = Path(args.output).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    rows = run_compare(current_workbook, prior_workbook)
    row_map = build_row_map(rows)
    areas = [str(row["area"]) for row in rows]

    workbook = Workbook()
    overview_map = add_overview_sheet(workbook, areas, args.current_label, args.prior_label)
    populate_overview(workbook["城区总览"], overview_map, row_map)
    add_profit_bridge_sheet(workbook, rows)
    add_cost_sheet(workbook, areas, row_map, args.current_label, args.prior_label)
    add_focus_sheet(workbook, rows)

    workbook.save(output_path)
    verify_workbook(output_path)
    print(output_path)


if __name__ == "__main__":
    main()
