---
name: tyut-course-paper
description: Generate Taiyuan University of Technology (太原理工大学) Chinese course-final paper DOCX files from a topic, assignment brief, optional draft DOCX/text, or optional paper template. Use when Codex is asked to write, polish, restructure, or produce a 结课论文/课程论文/大论文/小论文 in the TYUT-style template with title, subtitle, author line, abstract, keywords, body sections, references, page margins, fonts, line spacing, and Documents-skill validation.
---

# TYUT Course Paper

Use this skill to produce a polished Chinese course-final paper in the Taiyuan University of Technology classroom-paper style. Keep this skill independent: do not edit or fork the original Documents skill. Use Documents as a downstream DOCX QA/rendering workflow when available.

## Workflow

1. Gather inputs:
   - Topic or assignment brief.
   - Optional draft DOCX/text; if present, extract its main claims and rewrite rather than mechanically paraphrase.
   - Optional author info: name, college, major/class, student ID. If absent, use `作者：姓名  学院  专业班级  学号`.
   - Optional template DOCX. If absent, use `assets/tyut-standard-template.docx`; if that asset is unavailable, fall back to the built-in format implemented by `scripts/build_tyut_course_paper.py`.
2. Draft content:
   - If a draft is provided, preserve the research direction and useful examples, then improve structure, transitions, and wording.
   - If no draft is provided, infer a focused paper direction from the topic and build a coherent argument from scratch.
   - Read `references/writing_workflow.md` before drafting substantial content.
3. Build a content JSON object matching the script schema.
4. Run the builder script with the bundled Codex Python runtime when available:

```bash
python scripts/build_tyut_course_paper.py --content content.json --out output.docx
```

The script automatically uses the bundled standard template at `assets/tyut-standard-template.docx`. Use `--template path/to/template.docx` only when the user supplies a newer official template.

5. Validate like a Documents task:
   - Run ZIP/XML integrity checks.
   - Run the Documents skill Windows Word compatibility audit when that helper is present; otherwise run the available Documents structural audits plus ZIP/XML checks.
   - Run `render_docx.py` and inspect page PNGs. If LibreOffice/`soffice` is missing, state that full render QA could not be completed and do not imply it passed visual QA.

## Content JSON Schema

Create a UTF-8 JSON file like this:

```json
{
  "type_label": "大论文",
  "title": "数字人文视域下经典文学IP的沉浸式活化机制研究",
  "subtitle": "——基于媒介融合与青年认同的双重视角",
  "author": "作者：姓名  学院  专业班级  学号",
  "abstract": "摘要正文，不要另写“摘要：”。",
  "keywords": ["经典文学", "数字人文", "沉浸式传播"],
  "sections": [
    {
      "heading": "一、引言",
      "paragraphs": ["正文段落。"],
      "subsections": [
        {
          "heading": "（一）研究背景",
          "paragraphs": ["正文段落。"]
        }
      ]
    }
  ],
  "references": [
    "[1] 作者. 书名[M]. 出版地：出版社，年份."
  ]
}
```

## Formatting Contract

The builder encodes the default TYUT classroom-paper template:

- Default asset template: `assets/tyut-standard-template.docx`.
- A4 paper; margins: top/bottom `2.54cm`, left/right `3.18cm`.
- First page: grading table with `类 型 / 成 绩 / 年 月 日`; type label defaults to `大论文`.
- Body starts in a new section with centered page numbers in the footer.
- Title: centered, 黑体/Arial, 四号, 1.5 line spacing.
- Subtitle: centered, 宋体/Times New Roman, 小四, 1.5 line spacing.
- Author line: centered, 楷体/Times New Roman, 五号, 1.5 line spacing.
- Abstract and keywords: 宋体/Times New Roman, 小五, justified, first-line indent 2 characters, 1.5 line spacing.
- Section headings: centered, 黑体/Arial, 五号, 1.5 line spacing.
- Subsection headings: left aligned, 黑体/Arial, 五号, 1.5 line spacing.
- Body: 宋体/Times New Roman, 五号, justified, first-line indent 2 characters, 1.5 line spacing.

## Delivery

Return only the final `.docx` link unless the user asks for intermediate files. Mention placeholder author info when used. Mention any skipped visual QA caused by missing LibreOffice.
