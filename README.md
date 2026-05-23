# TYUT Course Paper Skill

一个用于生成太原理工大学课程论文/结课论文 DOCX 文稿的通用 agent 资源包。它可以作为 Codex skill 使用，也可以被 Claude Code、Cursor、Windsurf、ChatGPT Agent 等其他 agent 读取并调用脚本使用。

它适合这些场景：

- 只有论文主题，希望自动生成结构完整的结课论文。
- 已有底稿，希望按课程论文模板润色、重写、降 AI 味。
- 需要保留标准模板中的成绩表、A4 页面、页边距、标题、摘要、关键词、正文、参考文献和页码格式。

> This is a community-made helper skill, not an official Taiyuan University of Technology template or tool.

## Features

- Uses the bundled standard template: `assets/tyut-standard-template.docx`.
- Generates a DOCX with:
  - 首页成绩表
  - 标题、副标题、作者行
  - 摘要、关键词
  - 正文章节与小节
  - 参考文献
  - A4 页面、2.54cm 上下页边距、3.18cm 左右页边距
  - 正文页脚居中页码
- Includes writing guidance for:
  - working from a draft
  - writing from only a topic
  - making prose less generic and less “AI-like”

## Ways To Use

You can use this repository in three ways:

- **Codex skill**: install it under `~/.codex/skills/tyut-course-paper`, then invoke `$tyut-course-paper`.
- **Other agents**: ask the agent to read `AGENTS.md`, then generate a content JSON and run the builder script.
- **Plain Python script**: write a JSON file yourself and run `scripts/build_tyut_course_paper.py`.

## Install For Codex

Clone or download this repository, then place the folder under your Codex skills directory.

Recommended location on macOS:

```bash
mkdir -p ~/.codex/skills
git clone https://github.com/ZhangYC-777/tyut-course-paper-skill----.skill.git ~/.codex/skills/tyut-course-paper
```

If you download the ZIP from GitHub, unzip it and make sure the folder layout looks like this:

```text
~/.codex/skills/tyut-course-paper/
├── SKILL.md
├── agents/
├── assets/
├── references/
└── scripts/
```

Restart Codex or open a new conversation if the skill does not appear immediately.

## Use With Codex

You can invoke the skill directly:

```text
用 $tyut-course-paper 写一篇太原理工大学结课论文，主题是“短视频语境下经典文学传播”，字数 3000 左右，要求不要太像 AI。
```

With a draft:

```text
用 $tyut-course-paper，根据我上传的底稿和模板，润色成一篇结课论文并输出 docx。
```

Without a draft:

```text
用 $tyut-course-paper，主题是“数字人文视域下经典文学 IP 的沉浸式活化”，帮我生成一篇大一课程论文 docx。
```

## Use With Other Agents

This repository includes [AGENTS.md](AGENTS.md), a tool-neutral instruction file for coding agents and desktop agents.

For Claude Code, Cursor, Windsurf, ChatGPT Agent, or other agents, use a prompt like:

```text
请阅读这个仓库的 AGENTS.md、README.md 和 SKILL.md。
根据我的主题生成 content.json，然后运行 scripts/build_tyut_course_paper.py 输出 docx。
主题：短视频语境下经典文学传播
要求：3000 字左右，不要太像 AI，保留课程论文格式。
```

If the agent cannot execute commands, ask it to produce the `content.json` first. You can then run the script manually.

## Use The Builder Script Directly

The script can generate a DOCX from a structured JSON file:

```bash
python scripts/build_tyut_course_paper.py \
  --content examples/sample-content.json \
  --out output.docx
```

The script automatically uses `assets/tyut-standard-template.docx`. You can pass a newer template manually:

```bash
python scripts/build_tyut_course_paper.py \
  --content examples/sample-content.json \
  --template path/to/new-template.docx \
  --out output.docx
```

Dependencies:

```bash
pip install python-docx
```

## Content JSON

See [examples/sample-content.json](examples/sample-content.json).

Minimal shape:

```json
{
  "type_label": "大论文",
  "title": "论文题目",
  "subtitle": "——副标题",
  "author": "作者：姓名  学院  专业班级  学号",
  "abstract": "摘要正文。",
  "keywords": ["关键词一", "关键词二"],
  "sections": [
    {
      "heading": "一、引言",
      "paragraphs": ["正文段落。"]
    }
  ],
  "references": [
    "[1] 作者. 书名[M]. 出版地：出版社，年份."
  ]
}
```

## Repository Layout

```text
.
├── SKILL.md
├── AGENTS.md
├── README.md
├── LICENSE
├── agents/
│   └── openai.yaml
├── assets/
│   └── tyut-standard-template.docx
├── examples/
│   └── sample-content.json
├── references/
│   └── writing_workflow.md
└── scripts/
    └── build_tyut_course_paper.py
```

## Notes

- The bundled `.docx` template is included so users can generate papers even when they do not have a local template.
- The skill asks Codex to validate DOCX output using ZIP/XML checks and Documents-skill rendering when available.
- If LibreOffice/`soffice` is not installed, full visual render QA may be skipped by Codex and should be disclosed in the final response.

## License

MIT License. See [LICENSE](LICENSE).
