from __future__ import annotations

import argparse
import json
import re
from dataclasses import dataclass
from pathlib import Path


HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*$")
TABLE_LINE_RE = re.compile(r"^\|.*\|\s*$")


@dataclass
class Section:
    heading_line: str
    heading_text: str
    start: int
    end: int


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="对月度经营分析模板的本地 Markdown 快照做局部填充和结构校验。"
    )
    parser.add_argument("template_markdown", help="模板的本地 Markdown 快照")
    parser.add_argument("fill_spec", help="填充规则 JSON 文件")
    parser.add_argument("--output", help="输出 Markdown 路径；不传则打印到 stdout")
    parser.add_argument("--report", help="输出结构校验报告 JSON 路径")
    parser.add_argument(
        "--allow-minimal-append",
        action="store_true",
        help="允许在目标段落末尾追加正文。默认不允许新增结构。",
    )
    return parser.parse_args()


def load_spec(path: Path) -> dict:
    spec = json.loads(path.read_text(encoding="utf-8-sig"))
    if not spec.get("preserve_template_structure", True):
        raise SystemExit("月报模板默认必须保护结构，不支持 preserve_template_structure=false。")
    spec.setdefault("text_updates", [])
    spec.setdefault("table_updates", [])
    return spec


def parse_sections(lines: list[str]) -> list[Section]:
    heading_lines: list[tuple[int, str, str]] = []
    for index, line in enumerate(lines):
        match = HEADING_RE.match(line)
        if match:
            heading_lines.append((index, line, match.group(2)))

    sections: list[Section] = []
    for idx, (start, heading_line, heading_text) in enumerate(heading_lines):
        end = heading_lines[idx + 1][0] if idx + 1 < len(heading_lines) else len(lines)
        sections.append(Section(heading_line=heading_line, heading_text=heading_text, start=start, end=end))
    return sections


def get_heading_order(sections: list[Section]) -> list[str]:
    return [section.heading_text for section in sections]


def find_section(sections: list[Section], heading: str) -> Section:
    for section in sections:
        if section.heading_text == heading:
            return section
    raise SystemExit(f"模板中不存在标题：{heading}")


def find_table_blocks(body_lines: list[str]) -> list[tuple[int, int]]:
    blocks: list[tuple[int, int]] = []
    start: int | None = None
    for idx, line in enumerate(body_lines):
        if TABLE_LINE_RE.match(line):
            if start is None:
                start = idx
            continue
        if start is not None:
            blocks.append((start, idx))
            start = None
    if start is not None:
        blocks.append((start, len(body_lines)))
    return blocks


def replace_body(lines: list[str], section: Section, new_body: str, allow_minimal_append: bool) -> None:
    body_start = section.start + 1
    body_end = section.end
    current_body = lines[body_start:body_end]
    if find_table_blocks(current_body):
        raise SystemExit(f"标题“{section.heading_text}”下存在表格，不能用文本替换覆盖。")

    rendered = [line.rstrip() for line in new_body.strip().splitlines()]
    if allow_minimal_append and current_body and current_body[-1].strip():
        rendered = current_body + [""] + rendered
    elif rendered:
        rendered = [""] + rendered + [""]
    else:
        rendered = []
    lines[body_start:body_end] = rendered


def replace_table(lines: list[str], section: Section, table_index: int, new_table: str) -> None:
    body_start = section.start + 1
    body_end = section.end
    body = lines[body_start:body_end]
    tables = find_table_blocks(body)
    if table_index >= len(tables):
        raise SystemExit(f"标题“{section.heading_text}”下不存在第 {table_index + 1} 个表格。")
    start, end = tables[table_index]
    rendered = [line.rstrip() for line in new_table.strip().splitlines()]
    body[start:end] = rendered
    lines[body_start:body_end] = body


def count_tables(lines: list[str]) -> int:
    count = 0
    in_table = False
    for line in lines:
        if TABLE_LINE_RE.match(line):
            if not in_table:
                count += 1
                in_table = True
            continue
        in_table = False
    return count


def build_report(before_lines: list[str], after_lines: list[str], applied_updates: list[dict]) -> dict:
    before_sections = parse_sections(before_lines)
    after_sections = parse_sections(after_lines)
    return {
        "heading_order_before": get_heading_order(before_sections),
        "heading_order_after": get_heading_order(after_sections),
        "table_count_before": count_tables(before_lines),
        "table_count_after": count_tables(after_lines),
        "applied_updates": applied_updates,
    }


def ensure_structure_preserved(report: dict) -> None:
    if report["heading_order_before"] != report["heading_order_after"]:
        raise SystemExit("模板标题顺序发生变化，已中止。")
    if report["table_count_before"] != report["table_count_after"]:
        raise SystemExit("模板表格数量发生变化，已中止。")


def main() -> None:
    args = parse_args()
    template_path = Path(args.template_markdown)
    spec = load_spec(Path(args.fill_spec))
    before_lines = template_path.read_text(encoding="utf-8-sig").splitlines()
    working_lines = before_lines[:]

    applied_updates: list[dict] = []

    for item in spec["text_updates"]:
        sections = parse_sections(working_lines)
        section = find_section(sections, item["heading"])
        replace_body(
            working_lines,
            section,
            item["new_text"],
            allow_minimal_append=args.allow_minimal_append or item.get("append", False),
        )
        applied_updates.append({"type": "text", "heading": item["heading"]})

    for item in spec["table_updates"]:
        sections = parse_sections(working_lines)
        section = find_section(sections, item["heading"])
        replace_table(
            working_lines,
            section,
            table_index=int(item.get("table_index", 0)),
            new_table=item["new_table"],
        )
        applied_updates.append(
            {"type": "table", "heading": item["heading"], "table_index": int(item.get("table_index", 0))}
        )

    report = build_report(before_lines, working_lines, applied_updates)
    ensure_structure_preserved(report)

    rendered = "\n".join(working_lines) + "\n"
    if args.output:
        Path(args.output).write_text(rendered, encoding="utf-8")
    else:
        print(rendered)

    if args.report:
        Path(args.report).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
