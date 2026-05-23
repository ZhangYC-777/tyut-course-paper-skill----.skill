# Agent Guide

This repository is a tool-neutral guide and script package for generating Taiyuan University of Technology-style Chinese course-final paper DOCX files.

It is usable by Codex, Claude Code, Cursor, Windsurf, ChatGPT Agent, and other agents. Codex may additionally load `SKILL.md` as a skill, but other agents should treat this file as the primary operating guide.

## Goal

Given a user topic, assignment brief, optional draft, and optional author information, produce a polished Chinese course-final paper DOCX using the bundled TYUT classroom-paper template.

The final output should be a `.docx` file unless the user asks for another format.

## Files To Read

Read these files before acting:

1. `README.md` for installation and usage.
2. `SKILL.md` for formatting contract and content JSON schema.
3. `references/writing_workflow.md` for writing and rewriting guidance.
4. `examples/sample-content.json` for a valid input example.

Use `assets/tyut-standard-template.docx` as the default template. Do not modify it unless the user explicitly asks to update the template.

## Workflow

1. Understand the user request:
   - Paper topic or assignment brief.
   - Target length, if provided.
   - Whether it is a `大论文`, `小论文`, or another label.
   - Author line: name, college, major/class, student ID. If absent, use `作者：姓名  学院  专业班级  学号`.
   - Optional draft document or notes.
2. Draft or rewrite the paper:
   - If a draft is provided, preserve the useful direction and examples, but improve structure, transitions, and wording.
   - If no draft is provided, create a focused research question and a complete course-paper structure.
   - Avoid generic, over-polished, or obviously AI-like phrasing. Follow `references/writing_workflow.md`.
3. Create a UTF-8 JSON content file matching the schema in `SKILL.md`.
4. Run the builder:

```bash
python scripts/build_tyut_course_paper.py --content content.json --out output.docx
```

If Python lacks `python-docx`, install or ask the user to install:

```bash
pip install python-docx
```

5. Validate the output:
   - Open or inspect the generated DOCX when possible.
   - Run `unzip -t output.docx` if shell access is available.
   - If a document rendering tool is available, render the DOCX and inspect pages for layout issues.
   - If render QA is not available, disclose that limitation.

## Content Requirements

The generated paper should normally include:

- Title and optional subtitle.
- Author line.
- Abstract.
- Keywords.
- Main body with numbered Chinese section headings.
- Optional subsections.
- References when appropriate.

For a no-draft request, use a course-paper scale unless the user says otherwise:

- Short paper: about 1800-2500 Chinese characters.
- Large course-final paper: about 3000-4500 Chinese characters.

## JSON Schema

Use this shape:

```json
{
  "type_label": "大论文",
  "title": "论文题目",
  "subtitle": "——副标题",
  "author": "作者：姓名  学院  专业班级  学号",
  "abstract": "摘要正文，不要另写“摘要：”。",
  "keywords": ["关键词一", "关键词二"],
  "sections": [
    {
      "heading": "一、引言",
      "paragraphs": ["正文段落。"],
      "subsections": [
        {
          "heading": "（一）小节标题",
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

The Python builder handles formatting. Do not manually format a DOCX unless the builder cannot run.

Default formatting:

- A4 paper.
- Margins: top/bottom `2.54cm`, left/right `3.18cm`.
- First page grading table.
- Body begins in a new section.
- Centered page number in footer.
- Chinese academic paper structure: title, subtitle, author, abstract, keywords, body, references.

## Safety And Integrity

- Do not claim the repository is an official university tool.
- Do not invent exact bibliographic references unless the user supplied them or they are verified.
- If author information is missing, keep placeholders instead of guessing.
- Do not overwrite the template asset unless explicitly asked.
- When editing this repository, keep `SKILL.md` at the root so Codex can discover it as a skill.

## Useful Prompts For Other Agents

From topic only:

```text
Read AGENTS.md in this repository. Generate a TYUT-style course-final paper DOCX from this topic: “数字人文视域下经典文学 IP 的沉浸式活化”. Use the bundled template, about 3000 Chinese characters, with natural undergraduate academic prose.
```

From a draft:

```text
Read AGENTS.md in this repository. Use my draft as source material, rewrite it into a TYUT-style course-final paper, reduce generic AI-like phrasing, create content.json, then run scripts/build_tyut_course_paper.py to output a DOCX.
```
