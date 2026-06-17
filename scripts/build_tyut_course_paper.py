#!/usr/bin/env python3
"""Build a TYUT-style Chinese course paper DOCX from structured JSON."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
FOOTNOTE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
FOOTNOTE_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"

ET.register_namespace("w", W_NS)
ET.register_namespace("r", R_NS)
ET.register_namespace("", REL_NS)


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


def reset_footer_with_page_number(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    for child in list(footer._element):
        footer._element.remove(child)
    add_page_number(footer.add_paragraph())


def set_section_page_start(section, start: int = 1) -> None:
    sect_pr = section._sectPr
    pg_num_type = sect_pr.find(qn("w:pgNumType"))
    if pg_num_type is None:
        pg_num_type = OxmlElement("w:pgNumType")
        sect_pr.append(pg_num_type)
    pg_num_type.set(qn("w:start"), str(start))


def set_section_footnote_properties(section) -> None:
    sect_pr = section._sectPr
    footnote_pr = sect_pr.find(qn("w:footnotePr"))
    if footnote_pr is None:
        footnote_pr = OxmlElement("w:footnotePr")
        sect_pr.insert(0, footnote_pr)

    num_fmt = footnote_pr.find(qn("w:numFmt"))
    if num_fmt is None:
        num_fmt = OxmlElement("w:numFmt")
        footnote_pr.insert(0, num_fmt)
    num_fmt.set(qn("w:val"), "decimalEnclosedCircleChinese")

    num_restart = footnote_pr.find(qn("w:numRestart"))
    if num_restart is None:
        num_restart = OxmlElement("w:numRestart")
        footnote_pr.insert(1, num_restart)
    num_restart.set(qn("w:val"), "eachPage")


def create_default_document(type_label: str) -> Document:
    doc = Document()
    for section in doc.sections:
        set_page(section)
        set_section_footnote_properties(section)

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

    if doc.sections:
        section = doc.sections[0]
        set_page(section)
        set_section_page_start(section, 1)
        set_section_footnote_properties(section)
        reset_footer_with_page_number(section)
    return doc


def load_template(template_path: Path, type_label: str) -> Document:
    doc = Document(str(template_path))
    body = doc.element.body
    children = list(body)
    if children and children[0].tag.endswith("tbl") and len(children) >= 2:
        for child in children[1:-1]:
            body.remove(child)
    else:
        doc = create_default_document(type_label)

    for section in doc.sections:
        set_page(section)
        set_section_footnote_properties(section)
    if doc.sections:
        section = doc.sections[-1]
        set_section_page_start(section, 1)
        reset_footer_with_page_number(section)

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


def add_footnote_reference(run, note_id: int) -> None:
    rpr = run._element.get_or_add_rPr()
    rstyle = OxmlElement("w:rStyle")
    rstyle.set(qn("w:val"), "a5")
    rpr.append(rstyle)
    vert = OxmlElement("w:vertAlign")
    vert.set(qn("w:val"), "superscript")
    rpr.append(vert)
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), str(note_id))
    run._r.append(ref)


def add_text_with_notes(paragraph, text: str, footnotes: dict[str, str], footnote_ids: dict[str, int], collected: list[tuple[int, str]], east: str, latin: str, size: float, bold: bool) -> None:
    marker_re = re.compile(r"\[\[fn:([A-Za-z0-9_.-]+)\]\]")
    pos = 0
    for match in marker_re.finditer(text):
        if match.start() > pos:
            run = paragraph.add_run(text[pos : match.start()])
            set_run_font(run, east, latin, size, bold)
        key = match.group(1)
        if key not in footnotes:
            raise ValueError(f"Footnote marker [[fn:{key}]] has no matching footnotes entry.")
        if key not in footnote_ids:
            note_id = len(footnote_ids) + 1
            footnote_ids[key] = note_id
            collected.append((note_id, str(footnotes[key]).strip()))
        ref_run = paragraph.add_run()
        add_footnote_reference(ref_run, footnote_ids[key])
        pos = match.end()
    if pos < len(text):
        run = paragraph.add_run(text[pos:])
        set_run_font(run, east, latin, size, bold)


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
    footnotes: dict[str, str] | None = None,
    footnote_ids: dict[str, int] | None = None,
    collected_footnotes: list[tuple[int, str]] | None = None,
):
    p = doc.add_paragraph()
    p.alignment = align
    fmt = p.paragraph_format
    fmt.line_spacing = line
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    if first_indent is not None:
        fmt.first_line_indent = Pt(first_indent)
    if footnotes is not None and footnote_ids is not None and collected_footnotes is not None:
        add_text_with_notes(p, text, footnotes, footnote_ids, collected_footnotes, east, latin, size, bold)
    else:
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


def add_body_para(doc: Document, text: str, data_notes: dict[str, str], note_ids: dict[str, int], collected: list[tuple[int, str]]) -> None:
    add_para(
        doc,
        text,
        WD_ALIGN_PARAGRAPH.JUSTIFY,
        "宋体",
        "Times New Roman",
        10.5,
        first_indent=21,
        footnotes=data_notes,
        footnote_ids=note_ids,
        collected_footnotes=collected,
    )


def add_paper_content(doc: Document, data: dict[str, Any]) -> list[tuple[int, str]]:
    title = data.get("title", "论文题目")
    subtitle = data.get("subtitle", "")
    author = data.get("author", "作者：姓名  学院  专业班级  学号")
    abstract = str(data.get("abstract", "")).strip()
    keywords = data.get("keywords", [])
    data_notes = {str(k): str(v) for k, v in dict(data.get("footnotes", {})).items()}
    note_ids: dict[str, int] = {}
    collected_footnotes: list[tuple[int, str]] = []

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
            add_body_para(doc, paragraph, data_notes, note_ids, collected_footnotes)
        for subsection in section.get("subsections", []):
            subheading = subsection.get("heading", "")
            if subheading:
                add_para(doc, subheading, WD_ALIGN_PARAGRAPH.LEFT, "黑体", "Arial", 10.5, space_after=3)
            for paragraph in as_list(subsection.get("paragraphs")):
                add_body_para(doc, paragraph, data_notes, note_ids, collected_footnotes)

    references = as_list(data.get("references"))
    if references:
        add_para(doc, "参考文献", WD_ALIGN_PARAGRAPH.CENTER, "黑体", "Arial", 10.5, space_after=6)
        for ref in references:
            add_para(doc, ref, WD_ALIGN_PARAGRAPH.LEFT, "宋体", "Times New Roman", 10.5)

    return collected_footnotes


def w_tag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def footnote_paragraph(note_id: int, text: str) -> ET.Element:
    footnote = ET.Element(w_tag("footnote"), {w_tag("id"): str(note_id)})
    p = ET.SubElement(footnote, w_tag("p"))
    p_pr = ET.SubElement(p, w_tag("pPr"))
    ET.SubElement(p_pr, w_tag("pStyle"), {w_tag("val"): "a3"})
    ET.SubElement(p_pr, w_tag("jc"), {w_tag("val"): "left"})
    p_rpr = ET.SubElement(p_pr, w_tag("rPr"))
    ET.SubElement(
        p_rpr,
        w_tag("rFonts"),
        {w_tag("ascii"): "Times New Roman", w_tag("hAnsi"): "Times New Roman", w_tag("eastAsia"): "宋体", w_tag("cs"): "Times New Roman"},
    )
    ET.SubElement(p_rpr, w_tag("sz"), {w_tag("val"): "18"})
    ET.SubElement(p_rpr, w_tag("szCs"), {w_tag("val"): "18"})

    ref_run = ET.SubElement(p, w_tag("r"))
    ref_rpr = ET.SubElement(ref_run, w_tag("rPr"))
    ET.SubElement(ref_rpr, w_tag("rStyle"), {w_tag("val"): "a5"})
    ET.SubElement(ref_run, w_tag("footnoteRef"))

    text_run = ET.SubElement(p, w_tag("r"))
    text_rpr = ET.SubElement(text_run, w_tag("rPr"))
    ET.SubElement(
        text_rpr,
        w_tag("rFonts"),
        {w_tag("ascii"): "Times New Roman", w_tag("hAnsi"): "Times New Roman", w_tag("eastAsia"): "宋体", w_tag("cs"): "Times New Roman"},
    )
    ET.SubElement(text_rpr, w_tag("sz"), {w_tag("val"): "18"})
    ET.SubElement(text_rpr, w_tag("szCs"), {w_tag("val"): "18"})
    t = ET.SubElement(text_run, w_tag("t"))
    if text[:1].isspace() or text[-1:].isspace():
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return footnote


def build_footnotes_xml(footnotes: list[tuple[int, str]]) -> bytes:
    root = ET.Element(w_tag("footnotes"))
    sep = ET.SubElement(root, w_tag("footnote"), {w_tag("type"): "separator", w_tag("id"): "-1"})
    sep_p = ET.SubElement(sep, w_tag("p"))
    sep_r = ET.SubElement(sep_p, w_tag("r"))
    ET.SubElement(sep_r, w_tag("separator"))
    cont = ET.SubElement(root, w_tag("footnote"), {w_tag("type"): "continuationSeparator", w_tag("id"): "0"})
    cont_p = ET.SubElement(cont, w_tag("p"))
    cont_r = ET.SubElement(cont_p, w_tag("r"))
    ET.SubElement(cont_r, w_tag("continuationSeparator"))
    for note_id, text in footnotes:
        root.append(footnote_paragraph(note_id, text))
    return ET.tostring(root, encoding="utf-8", xml_declaration=True, short_empty_elements=True)


def ensure_settings_footnotes(xml: bytes) -> bytes:
    root = ET.fromstring(xml)
    footnote_pr = root.find(w_tag("footnotePr"))
    if footnote_pr is None:
        footnote_pr = ET.Element(w_tag("footnotePr"))
        root.insert(0, footnote_pr)
    num_fmt = footnote_pr.find(w_tag("numFmt"))
    if num_fmt is None:
        num_fmt = ET.Element(w_tag("numFmt"))
        footnote_pr.insert(0, num_fmt)
    num_fmt.set(w_tag("val"), "decimalEnclosedCircleChinese")
    num_restart = footnote_pr.find(w_tag("numRestart"))
    if num_restart is None:
        num_restart = ET.Element(w_tag("numRestart"))
        footnote_pr.insert(1, num_restart)
    num_restart.set(w_tag("val"), "eachPage")
    if footnote_pr.find(f"{w_tag('footnote')}[@{w_tag('id')}='-1']") is None:
        ET.SubElement(footnote_pr, w_tag("footnote"), {w_tag("id"): "-1"})
    if footnote_pr.find(f"{w_tag('footnote')}[@{w_tag('id')}='0']") is None:
        ET.SubElement(footnote_pr, w_tag("footnote"), {w_tag("id"): "0"})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True, short_empty_elements=True)


def ensure_relationships(xml: bytes) -> bytes:
    ET.register_namespace("", REL_NS)
    root = ET.fromstring(xml)
    for rel in root:
        if rel.attrib.get("Type") == FOOTNOTE_REL_TYPE:
            rel.set("Target", "footnotes.xml")
            return ET.tostring(root, encoding="utf-8", xml_declaration=True, short_empty_elements=True)
    rel_ids = []
    for rel in root:
        rid = rel.attrib.get("Id", "")
        if rid.startswith("rId"):
            try:
                rel_ids.append(int(rid[3:]))
            except ValueError:
                pass
    next_id = max(rel_ids or [0]) + 1
    ET.SubElement(root, f"{{{REL_NS}}}Relationship", {"Id": f"rId{next_id}", "Type": FOOTNOTE_REL_TYPE, "Target": "footnotes.xml"})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True, short_empty_elements=True)


def ensure_content_type(xml: bytes) -> bytes:
    ET.register_namespace("", CT_NS)
    root = ET.fromstring(xml)
    for override in root:
        if override.attrib.get("PartName") == "/word/footnotes.xml":
            override.set("ContentType", FOOTNOTE_CONTENT_TYPE)
            return ET.tostring(root, encoding="utf-8", xml_declaration=True, short_empty_elements=True)
    ET.SubElement(root, f"{{{CT_NS}}}Override", {"PartName": "/word/footnotes.xml", "ContentType": FOOTNOTE_CONTENT_TYPE})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True, short_empty_elements=True)


def patch_footnotes(docx_path: Path, footnotes: list[tuple[int, str]]) -> None:
    if not footnotes:
        return
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp_path = Path(tmp.name)

    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            names = set(zin.namelist())
            for item in zin.infolist():
                if item.filename == "word/footnotes.xml":
                    data = build_footnotes_xml(footnotes)
                elif item.filename == "word/settings.xml":
                    data = ensure_settings_footnotes(zin.read(item.filename))
                elif item.filename == "word/_rels/document.xml.rels":
                    data = ensure_relationships(zin.read(item.filename))
                elif item.filename == "[Content_Types].xml":
                    data = ensure_content_type(zin.read(item.filename))
                else:
                    data = zin.read(item.filename)
                zout.writestr(item, data)
            if "word/footnotes.xml" not in names:
                zout.writestr("word/footnotes.xml", build_footnotes_xml(footnotes))
            if "word/settings.xml" not in names:
                raise RuntimeError("DOCX missing word/settings.xml")
            if "word/_rels/document.xml.rels" not in names:
                raise RuntimeError("DOCX missing word/_rels/document.xml.rels")
            if "[Content_Types].xml" not in names:
                raise RuntimeError("DOCX missing [Content_Types].xml")
        shutil.move(str(tmp_path), str(docx_path))
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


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

    footnotes = add_paper_content(doc, data)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(args.out))
    patch_footnotes(args.out, footnotes)
    print(args.out)


if __name__ == "__main__":
    main()
