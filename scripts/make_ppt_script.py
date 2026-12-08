from __future__ import annotations

import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from pptx import Presentation

from src.docx_utils import (
    _set_run_font,
    add_heading,
    add_para,
    add_table,
    new_document,
)
from src.utils import ROOT

MD = ROOT / "report" / "课堂展示_逐字稿.md"
DOCX = ROOT / "report" / "课堂展示_逐字稿.docx"
PPTX = ROOT / "report" / "课堂展示_QEvasion论文介绍.pptx"


def parse_markdown(text: str):
    lines = text.splitlines()
    sections = []
    current = None
    for raw in lines:
        line = raw.rstrip()
        if line.startswith("## "):
            if current:
                sections.append(current)
            current = {"title": line[3:].strip(), "lines": []}
        elif current is not None:
            current["lines"].append(line)
    if current:
        sections.append(current)
    return sections


def clean_inline(text: str) -> str:
    return text.replace("**", "").replace("`", "").strip()


def build_docx(sections) -> None:
    doc = new_document()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("课堂展示逐字稿")
    _set_run_font(run, name_cn="黑体", size=20, bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("QEvasion 论文介绍  ·  约 11–12 分钟")
    _set_run_font(run, size=12, color=(0x59, 0x59, 0x59))

    add_para(
        doc,
        "使用说明：方括号里是动作提示，不要念；加粗的页码标题对应 PPT。总时长约 11–12 分钟，"
        "如果时间紧，优先删第 3 页的“方法”部分和第 9 页的“潜在改进”，不要删第 2、6、8 页。",
        size=10.5,
        indent=False,
    )

    for sec in sections:
        title = sec["title"]
        if title == "时间分配":
            add_heading(doc, title, 2)
            rows = []
            for line in sec["lines"]:
                if line.startswith("|") and "---" not in line:
                    cells = [c.strip() for c in line.strip("|").split("|")]
                    if cells and cells[0] not in ("页码",):
                        rows.append(cells)
            add_table(
                doc,
                ["页码", "内容", "建议时长"],
                rows,
                widths=[1.6, 7.0, 3.0],
                font_size=9,
            )
            continue

        add_heading(doc, title, 2 if title.startswith("第") else 1)
        for line in sec["lines"]:
            line = line.strip()
            if not line or line == "---":
                continue
            if line.startswith("|"):
                continue
            if line.startswith(">"):
                add_para(doc, clean_inline(line[1:]), size=10, indent=False)
                continue
            # Stage directions are rendered in gray italics.
            if line.startswith("[") and line.endswith("]"):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.6)
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                run = p.add_run(line)
                _set_run_font(run, size=10, color=(0x80, 0x80, 0x80))
                run.italic = True
                continue
            add_para(doc, clean_inline(line), size=12, indent=False)

    doc.save(str(DOCX))
    print(f"saved {DOCX}")


def update_notes(sections) -> None:
    prs = Presentation(str(PPTX))
    by_page = {}
    for sec in sections:
        m = re.match(r"第\s*(\d+)\s*页", sec["title"])
        if m:
            page = int(m.group(1))
            lines = []
            for line in sec["lines"]:
                line = line.strip()
                if not line or line == "---" or line.startswith("|"):
                    continue
                lines.append(clean_inline(line))
            by_page[page] = "\n".join(lines)

    for i, slide in enumerate(prs.slides, 1):
        if i in by_page:
            slide.notes_slide.notes_text_frame.text = by_page[i]
    prs.save(str(PPTX))
    print(f"updated notes in {PPTX}, slides={len(prs.slides)}")


def main() -> None:
    sections = parse_markdown(MD.read_text(encoding="utf-8"))
    build_docx(sections)
    update_notes(sections)


if __name__ == "__main__":
    main()
