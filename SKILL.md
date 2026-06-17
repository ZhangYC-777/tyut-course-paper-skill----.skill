---
name: tyut-course-paper
description: Generate Taiyuan University of Technology (太原理工大学) Chinese course-final paper DOCX files from a topic, assignment brief, optional draft DOCX/text, or optional paper template. Use when Codex is asked to write, polish, restructure, or produce a 结课论文/课程论文/大论文/小论文 in the TYUT-style template with title, subtitle, author line, abstract, keywords, body sections, footnote-style literature notes, references when requested, page margins, fonts, line spacing, and Documents-skill validation.
---

# TYUT Course Paper

Use this skill to produce a polished Chinese course-final paper in the Taiyuan University of Technology classroom-paper style. Keep this skill independent: do not edit or fork the original Documents skill. Use Documents as a downstream DOCX QA/rendering workflow when available.

## Workflow

1. Gather inputs:
   - Topic or assignment brief.
   - Optional draft DOCX/text; if present, extract its main claims and rewrite rather than mechanically paraphrase.
   - Optional author info: name, college, major/class, student ID. If absent, use `作者：姓名  学院  专业班级  学号`.
   - Optional template DOCX. If absent, use `assets/tyut-standard-template.docx`; if that asset is unavailable, fall back to the built-in format implemented by `scripts/build_tyut_course_paper.py`.
   - Optional citation/annotation standard. If the user supplies a document like `文献注释规范`, read it first and follow it over any generic reference-list habit.
2. Draft content:
   - If a draft is provided, preserve the research direction and useful examples, then improve structure, transitions, and wording.
   - If no draft is provided, infer a focused paper direction from the topic and build a coherent argument from scratch.
   - Read `references/writing_workflow.md` before drafting substantial content.
   - For this course style, literature citation should normally be handled as footnote-style notes, not as GB/T-style in-text `[1]` references plus a final reference list.
3. Build a content JSON object matching the script schema.
4. Run the builder script with the bundled Codex Python runtime when available:

```bash
python scripts/build_tyut_course_paper.py --content content.json --out output.docx
```

The script automatically uses the bundled standard template at `assets/tyut-standard-template.docx`. Use `--template path/to/template.docx` only when the user supplies a newer official template.

5. Validate like a Documents task:
   - Run ZIP/XML integrity checks.
   - Confirm footnote references in `word/document.xml` match footnotes in `word/footnotes.xml` when notes are used.
   - Confirm footer page numbers are not duplicated.
   - Run the Documents skill Windows Word compatibility audit when that helper is present; otherwise run the available Documents structural audits plus ZIP/XML checks.
   - Run `render_docx.py` and inspect page PNGs. If LibreOffice/`soffice` is missing, state that full render QA could not be completed and do not imply it passed visual QA.

## Literature Note Contract

The bundled template follows the course requirement: `文献注释方法，以脚注形式引出，编号使用带圈字符，每页重新编号。`

For this course, use the supplied `文献注释规范` when available. The default note style is based on the note format excerpted from 《清华大学学报（哲学社会科学版）》:

- Use real Word footnotes, not plain superscript characters typed by hand.
- The footnote reference mark belongs after the punctuation of the sentence or paragraph containing the direct or indirect citation, except when annotating a specific term.
- Footnote numbering uses circled Chinese decimal numbers and restarts each page.
- Footnote text: left aligned, 宋体/Times New Roman, 小五, single line spacing.
- Every footnote is one paragraph; do not split one note into multiple paragraphs.
- For indirect citations, lead with `参见` / `参阅` / `详见`; do not add a colon after the lead word.
- For repeated citation of the same source, shorten the note to author, title, and page/chapter where possible.
- Do not add a final `参考文献` section unless the assignment explicitly asks for both notes and a bibliography.
- Do not use bracketed in-text markers such as `[1]` for this course style.

Common note examples:

- Chinese book: `参见作者： 《书名》 ，出版地：出版社，年份，第x页。`
- Chinese journal article: `参见作者： 《文章名》 ， 《期刊名》年份第x期，第x页。`
- English book: `See Author, Book Title, Place: Publisher, year, p. x.`
- English article: `See Author, "Article Title", Journal Title, vol. x, no. x (year), pp. x-x.`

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
  "footnotes": {
    "example_source": "参见作者： 《书名》 ，出版地：出版社，年份，第x页。"
  },
  "sections": [
    {
      "heading": "一、引言",
      "paragraphs": ["正文段落。需要引注的句子结束后。[[fn:example_source]]"],
      "subsections": [
        {
          "heading": "（一）研究背景",
          "paragraphs": ["正文段落。"]
        }
      ]
    }
  ],
  "references": []
}
```

Use `[[fn:key]]` markers inside body paragraphs to insert real Word footnotes. Each key must exist in `footnotes`. Put the marker immediately after the punctuation that closes the cited sentence or paragraph. Keep `references` empty unless a separate bibliography is explicitly required.

## Formatting Contract

The builder encodes the default TYUT classroom-paper template:

- Default asset template: `assets/tyut-standard-template.docx`.
- A4 paper; margins: top/bottom `2.54cm`, left/right `3.18cm`.
- Opening area: grading/type table with `类 型 / 成 绩 / 年 月 日` sits above the paper body on the same first page; type label defaults to `大论文`.
- Body starts below the grading/type table, not on a separate blank cover page. Centered page numbers are inserted in the footer, and the builder clears the template footer before inserting one page-number field to prevent duplicated page numbers.
- Title: centered, 黑体/Arial, 四号, 1.5 line spacing.
- Subtitle: centered, 宋体/Times New Roman, 小四, 1.5 line spacing.
- Author line: centered, 楷体/Times New Roman, 五号, 1.5 line spacing.
- Abstract and keywords: 宋体/Times New Roman, 小五, justified, first-line indent 2 characters, 1.5 line spacing.
- Section headings: centered, 黑体/Arial, 五号, 1.5 line spacing.
- Subsection headings: left aligned, 黑体/Arial, 五号, 1.5 line spacing.
- Body: 宋体/Times New Roman, 五号, justified, first-line indent 2 characters, 1.5 line spacing.
- Footnotes: real Word footnotes, circled Chinese decimal numbering, each-page restart, 宋体/Times New Roman, 小五, single line spacing.

## Delivery

Return only the final `.docx` link unless the user asks for intermediate files. Mention placeholder author info when used. Mention any skipped visual QA caused by missing LibreOffice.
