from __future__ import annotations

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


DATE_RE = re.compile(r"(\d{4}年\d{2}月\d{2}日)")


def set_run_font(run, name: str, size: float, bold: bool = False) -> None:
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = False


def clear(container) -> None:
    element = container._element
    for child in list(element):
        element.remove(child)


def find_meeting_date(doc: Document) -> str:
    for para in doc.paragraphs[:12]:
        if "时间：" not in para.text:
            continue
        match = DATE_RE.search(para.text)
        if match:
            return match.group(1)
    raise ValueError("未找到会议日期，正文需包含形如“时间：2026年04月27日”的会议要素。")


def apply_layout(path: Path) -> None:
    doc = Document(path)
    meeting_date = find_meeting_date(doc)

    for section in doc.sections:
        section.header_distance = Cm(1.27)
        section.footer_distance = Cm(3.0)
        section.bottom_margin = Cm(4.2)

        clear(section.header)
        header = section.header.add_paragraph()
        header.paragraph_format.space_before = Pt(0)
        header.paragraph_format.space_after = Pt(0)
        run = header.add_run(f"时间：{meeting_date}")
        set_run_font(run, "仿宋", 12)

        clear(section.footer)
        divider = section.footer.add_paragraph()
        divider.alignment = WD_ALIGN_PARAGRAPH.CENTER
        divider.paragraph_format.space_before = Pt(0)
        divider.paragraph_format.space_after = Pt(0)
        run = divider.add_run("_" * 78)
        set_run_font(run, "宋体", 10.5)

        sign = section.footer.add_paragraph()
        sign.paragraph_format.space_before = Pt(2)
        sign.paragraph_format.space_after = Pt(0)
        run = sign.add_run("签字区：")
        set_run_font(run, "宋体", 10.5, bold=True)

    doc.save(path)


def main() -> int:
    if len(sys.argv) != 2:
        print("Usage: python apply_sc_minutes_layout.py <docx_path>", file=sys.stderr)
        return 2
    path = Path(sys.argv[1]).expanduser().resolve()
    if not path.exists():
        print(f"File not found: {path}", file=sys.stderr)
        return 2
    apply_layout(path)
    print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
