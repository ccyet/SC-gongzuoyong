from __future__ import annotations

import argparse
import csv
import json
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook


METRIC_ALIASES = {
    "收入": {"收入", "营业收入"},
    "净利润": {"净利润", "利润", "利润总额"},
    "净现金流": {"净现金流", "经营性净现金流", "现金流量净额"},
}

HEADER_ALIASES = {
    "metric": {"指标", "科目", "项目", "名称"},
    "current": {"本年累计", "累计", "实际累计", "本期累计", "累计完成"},
    "target": {"累计目标", "目标", "预算目标", "累计预算"},
    "last_year": {"去年同期", "上年同期", "同期"},
    "unit": {"单位"},
}


@dataclass
class MetricRow:
    metric: str
    current: float
    target: float
    last_year: float
    unit: str = "万元"

    @property
    def target_gap(self) -> float:
        return round(self.current - self.target, 2)

    @property
    def yoy_gap(self) -> float:
        return round(self.current - self.last_year, 2)

    @property
    def achievement_rate(self) -> float | None:
        if self.target == 0:
            return None
        return self.current / self.target


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="从本地指标表生成收入、净利润、净现金流概括段和摘要表。"
    )
    parser.add_argument("source", help="输入文件，支持 xlsx、csv、json")
    parser.add_argument("--sheet", help="xlsx 的工作表名称；不传时取第一个工作表")
    parser.add_argument(
        "--format",
        choices=("markdown", "json"),
        default="markdown",
        help="输出格式，默认 markdown",
    )
    return parser.parse_args()


def to_float(value: object) -> float:
    if value in (None, ""):
        return 0.0
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    text = str(value).replace(",", "").strip()
    if text.endswith("%"):
        return round(float(text[:-1]) / 100, 6)
    return round(float(text), 2)


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_header(name: str) -> str:
    return normalize_text(name).replace("（", "(").replace("）", ")")


def find_header_index(headers: list[str], alias_group: Iterable[str]) -> int:
    for idx, header in enumerate(headers):
        if header in alias_group:
            return idx
    raise ValueError(f"缺少必要列，候选列名：{', '.join(alias_group)}")


def canonical_metric_name(name: str) -> str | None:
    clean = normalize_text(name)
    for canonical, aliases in METRIC_ALIASES.items():
        if clean in aliases:
            return canonical
    return None


def load_from_xlsx(path: Path, sheet_name: str | None) -> list[MetricRow]:
    workbook = load_workbook(path, data_only=True, read_only=False)
    sheet = workbook[sheet_name] if sheet_name else workbook.worksheets[0]
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        raise SystemExit("指标表为空。")
    headers = [normalize_header(value) for value in rows[0]]
    metric_idx = find_header_index(headers, HEADER_ALIASES["metric"])
    current_idx = find_header_index(headers, HEADER_ALIASES["current"])
    target_idx = find_header_index(headers, HEADER_ALIASES["target"])
    last_year_idx = find_header_index(headers, HEADER_ALIASES["last_year"])
    unit_idx = next((idx for idx, header in enumerate(headers) if header in HEADER_ALIASES["unit"]), None)

    items: list[MetricRow] = []
    for raw in rows[1:]:
        metric_name = canonical_metric_name(raw[metric_idx] if metric_idx < len(raw) else "")
        if metric_name is None:
            continue
        unit = normalize_text(raw[unit_idx]) if unit_idx is not None and unit_idx < len(raw) else "万元"
        items.append(
            MetricRow(
                metric=metric_name,
                current=to_float(raw[current_idx] if current_idx < len(raw) else 0),
                target=to_float(raw[target_idx] if target_idx < len(raw) else 0),
                last_year=to_float(raw[last_year_idx] if last_year_idx < len(raw) else 0),
                unit=unit or "万元",
            )
        )
    return items


def load_from_csv(path: Path) -> list[MetricRow]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        headers = [normalize_header(name) for name in reader.fieldnames or []]
        metric_key = reader.fieldnames[find_header_index(headers, HEADER_ALIASES["metric"])]
        current_key = reader.fieldnames[find_header_index(headers, HEADER_ALIASES["current"])]
        target_key = reader.fieldnames[find_header_index(headers, HEADER_ALIASES["target"])]
        last_year_key = reader.fieldnames[find_header_index(headers, HEADER_ALIASES["last_year"])]
        unit_key = None
        unit_index = next((idx for idx, header in enumerate(headers) if header in HEADER_ALIASES["unit"]), None)
        if unit_index is not None:
            unit_key = reader.fieldnames[unit_index]

        items: list[MetricRow] = []
        for row in reader:
            metric_name = canonical_metric_name(row.get(metric_key, ""))
            if metric_name is None:
                continue
            items.append(
                MetricRow(
                    metric=metric_name,
                    current=to_float(row.get(current_key)),
                    target=to_float(row.get(target_key)),
                    last_year=to_float(row.get(last_year_key)),
                    unit=normalize_text(row.get(unit_key)) if unit_key else "万元",
                )
            )
        return items


def load_from_json(path: Path) -> list[MetricRow]:
    payload = json.loads(path.read_text(encoding="utf-8-sig"))
    if isinstance(payload, dict):
        payload = payload.get("items", [])
    items: list[MetricRow] = []
    for row in payload:
        metric_name = canonical_metric_name(row.get("metric") or row.get("指标") or row.get("项目") or "")
        if metric_name is None:
            continue
        items.append(
            MetricRow(
                metric=metric_name,
                current=to_float(row.get("current") if "current" in row else row.get("本年累计")),
                target=to_float(row.get("target") if "target" in row else row.get("累计目标")),
                last_year=to_float(row.get("last_year") if "last_year" in row else row.get("去年同期")),
                unit=normalize_text(row.get("unit") if "unit" in row else row.get("单位")) or "万元",
            )
        )
    return items


def load_rows(path: Path, sheet_name: str | None) -> list[MetricRow]:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        rows = load_from_xlsx(path, sheet_name)
    elif suffix == ".csv":
        rows = load_from_csv(path)
    elif suffix == ".json":
        rows = load_from_json(path)
    else:
        raise SystemExit("只支持 xlsx、csv、json。")

    by_metric = {row.metric: row for row in rows}
    missing = [name for name in METRIC_ALIASES if name not in by_metric]
    if missing:
        raise SystemExit(f"缺少必要指标：{', '.join(missing)}")
    return [by_metric["收入"], by_metric["净利润"], by_metric["净现金流"]]


def format_amount(value: float, unit: str) -> str:
    return f"{abs(value):,.2f}{unit}"


def format_rate(value: float | None) -> str:
    if value is None:
        return "-"
    return f"{value * 100:.2f}%"


def describe_gap(value: float, unit: str, less_word: str = "少", more_word: str = "多") -> str:
    if value < 0:
        return f"{less_word}{format_amount(value, unit)}"
    if value > 0:
        return f"{more_word}{format_amount(value, unit)}"
    return "持平"


def build_sentence(row: MetricRow) -> str:
    label = row.metric
    current = format_amount(row.current, row.unit)
    target_gap = describe_gap(row.target_gap, row.unit)
    yoy_gap = describe_gap(row.yoy_gap, row.unit, less_word="减少", more_word="增加")
    rate = format_rate(row.achievement_rate)
    if label == "收入":
        return f"- **收入端**：累计{label} **{current}**，较累计目标{target_gap}，达成率 **{rate}**；同比{yoy_gap}。"
    if label == "净利润":
        return f"- **利润端**：累计{label} **{current}**，较累计目标{target_gap}，达成率 **{rate}**；同比{yoy_gap}。"
    return f"- **现金流端**：累计{label} **{current}**，较累计目标{target_gap}，达成率 **{rate}**；同比{yoy_gap}。"


def render_markdown(rows: list[MetricRow]) -> str:
    lines = [
        "## 核心概括",
        "",
        *(build_sentence(row) for row in rows),
        "",
        "## 指标摘要表",
        "",
        "| 指标 | 本年累计 | 累计目标 | 去年同期 | 较目标 | 同比 | 达成率 |",
        "| --- | ---: | ---: | ---: | ---: | ---: | ---: |",
    ]
    for row in rows:
        lines.append(
            "| {metric} | {current:.2f} | {target:.2f} | {last_year:.2f} | {target_gap:.2f} | {yoy_gap:.2f} | {rate} |".format(
                metric=row.metric,
                current=row.current,
                target=row.target,
                last_year=row.last_year,
                target_gap=row.target_gap,
                yoy_gap=row.yoy_gap,
                rate=format_rate(row.achievement_rate),
            )
        )
    return "\n".join(lines)


def render_json(rows: list[MetricRow]) -> str:
    return json.dumps(
        [
            asdict(row)
            | {
                "target_gap": row.target_gap,
                "yoy_gap": row.yoy_gap,
                "achievement_rate": row.achievement_rate,
            }
            for row in rows
        ],
        ensure_ascii=False,
        indent=2,
    )


def main() -> None:
    args = parse_args()
    rows = load_rows(Path(args.source), args.sheet)
    if args.format == "json":
        print(render_json(rows))
        return
    print(render_markdown(rows))


if __name__ == "__main__":
    main()
