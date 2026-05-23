#!/usr/bin/env python3
"""Build a TYUT-style Chinese course paper DOCX from structured JSON."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def set_run_font(run, east: str = "宋体", latin: str = "Times New Roman", size: float = 10.5, bold: bool = False) -> None:
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), east)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    run.font.size = Pt(size)
    run.bold = bold


def set_page(section) -> None:
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.18)
    section.right_margin = Cm(3.18)


def add_page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def append_run_with(element):
        run = paragraph.add_run()
        run._r.append(element)
        set_run_font(run, "宋体", "Times New Roman", 10.5)

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    append_run_with(begin)

    instr_run = paragraph.add_run()
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = "PAGE   \\* MERGEFORMAT"
    instr_run._r.append(instr)
    set_run_font(instr_run, "宋体", "Times New Roman", 10.5)

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    append_run_with(separate)

    display_run = paragraph.add_run("1")
    set_run_font(display_run, "宋体", "Times New Roman", 10.5)

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    append_run_with(end)


def set_section_page_start(section, start: int = 1) -> None:
    sect_pr = section._sectPr
    pg_num_type = sect_pr.find(qn("w:pgNumType"))
    if pg_num_type is None:
        pg_num_type = OxmlElement("w:pgNumType")
        sect_pr.append(pg_num_type)
    pg_num_type.set(qn("w:start"), str(start))


def create_default_document(type_label: str) -> Document:
    doc = Document()
    for section in doc.sections:
        set_page(section)

    table = doc.add_table(rows=2, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    labels = [["类  型", "成  绩", "年  月  日"], [type_label, "成  绩", "年  月  日"]]
    for row_idx, row in enumerate(table.rows):
        for col_idx, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.add_run(labels[row_idx][col_idx])
            set_run_font(run, "宋体", "Times New Roman", 10.5)

    section = doc.add_section(WD_SECTION.NEW_PAGE)
    set_page(section)
    set_section_page_start(section, 1)
    footer = section.footer
    paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    paragraph.clear()
    add_page_number(paragraph)
    return doc


def load_template(template_path: Path, type_label: str) -> Document:
    doc = Document(str(template_path))
    body = doc.element.body
    children = list(body)
    if children and children[0].tag.endswith("tbl") and len(children) >= 2:
        for child in children[2:-1]:
            body.remove(child)
    else:
        doc = create_default_document(type_label)

    for section in doc.sections:
        set_page(section)
    if doc.sections:
        section = doc.sections[-1]
        set_section_page_start(section, 1)
        footer = section.footer
        paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        paragraph.clear()
        add_page_number(paragraph)

    if doc.tables:
        table = doc.tables[0]
        try:
            cell = table.cell(1, 0)
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(type_label)
            set_run_font(r, "宋体", "Times New Roman", 10.5)
        except Exception:
            pass
    return doc


def add_para(
    doc: Document,
    text: str = "",
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    east: str = "宋体",
    latin: str = "Times New Roman",
    size: float = 10.5,
    bold: bool = False,
    first_indent: float | None = None,
    line: float = 1.5,
    space_before: float = 0,
    space_after: float = 0,
):
    p = doc.add_paragraph()
    p.alignment = align
    fmt = p.paragraph_format
    fmt.line_spacing = line
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    if first_indent is not None:
        fmt.first_line_indent = Pt(first_indent)
    r = p.add_run(text)
    set_run_font(r, east, latin, size, bold)
    return p


def as_list(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, list):
        return [str(item) for item in value if str(item).strip()]
    text = str(value).strip()
    return [text] if text else []


def add_paper_content(doc: Document, data: dict[str, Any]) -> None:
    title = data.get("title", "论文题目")
    subtitle = data.get("subtitle", "")
    author = data.get("author", "作者：姓名  学院  专业班级  学号")
    abstract = str(data.get("abstract", "")).strip()
    keywords = data.get("keywords", [])

    add_para(doc, title, WD_ALIGN_PARAGRAPH.CENTER, "黑体", "Arial", 14)
    if subtitle:
        add_para(doc, subtitle, WD_ALIGN_PARAGRAPH.CENTER, "宋体", "Times New Roman", 12)
    add_para(doc, author, WD_ALIGN_PARAGRAPH.CENTER, "楷体", "Times New Roman", 10.5)
    add_para(doc, "", WD_ALIGN_PARAGRAPH.CENTER)

    if abstract:
        prefix = "" if abstract.startswith("摘要") else "摘要："
        add_para(doc, prefix + abstract, WD_ALIGN_PARAGRAPH.JUSTIFY, "宋体", "Times New Roman", 9, first_indent=18)
    keyword_items = as_list(keywords)
    if keyword_items:
        add_para(
            doc,
            "关键词：" + "；".join(keyword_items),
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            "宋体",
            "Times New Roman",
            9,
            first_indent=18,
        )
    add_para(doc, "", WD_ALIGN_PARAGRAPH.CENTER)

    for section in data.get("sections", []):
        heading = section.get("heading", "")
        if heading:
            add_para(doc, heading, WD_ALIGN_PARAGRAPH.CENTER, "黑体", "Arial", 10.5, space_after=6)
        for paragraph in as_list(section.get("paragraphs")):
            add_para(doc, paragraph, WD_ALIGN_PARAGRAPH.JUSTIFY, "宋体", "Times New Roman", 10.5, first_indent=21)
        for subsection in section.get("subsections", []):
            subheading = subsection.get("heading", "")
            if subheading:
                add_para(doc, subheading, WD_ALIGN_PARAGRAPH.LEFT, "黑体", "Arial", 10.5, space_after=3)
            for paragraph in as_list(subsection.get("paragraphs")):
                add_para(doc, paragraph, WD_ALIGN_PARAGRAPH.JUSTIFY, "宋体", "Times New Roman", 10.5, first_indent=21)

    references = as_list(data.get("references"))
    if references:
        add_para(doc, "参考文献", WD_ALIGN_PARAGRAPH.CENTER, "黑体", "Arial", 10.5, space_after=6)
        for ref in references:
            add_para(doc, ref, WD_ALIGN_PARAGRAPH.LEFT, "宋体", "Times New Roman", 10.5)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--content", required=True, type=Path, help="UTF-8 JSON content file.")
    parser.add_argument("--out", required=True, type=Path, help="Output DOCX path.")
    parser.add_argument("--template", type=Path, help="Optional DOCX template to preserve.")
    args = parser.parse_args()

    data = json.loads(args.content.read_text(encoding="utf-8"))
    type_label = str(data.get("type_label", "大论文")).strip() or "大论文"

    bundled_template = Path(__file__).resolve().parents[1] / "assets" / "tyut-standard-template.docx"
    template_path = args.template if args.template and args.template.exists() else bundled_template

    if template_path.exists():
        doc = load_template(template_path, type_label)
    else:
        doc = create_default_document(type_label)

    add_paper_content(doc, data)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(args.out))
    print(args.out)


if __name__ == "__main__":
    main()
