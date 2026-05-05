# Answer Embedding Skill

Codex skill for Chinese exam-paper workflows:

- match district question papers with a combined answer document
- create one folder per district
- embed answers into the original Word answer areas in blue
- preserve tables, images, floating text boxes, underlines, and emphasis marks
- remove the original reference-answer tail
- generate large-font interactive HTML with per-answer "解析" buttons

## Install

Copy or clone this folder into your Codex skills directory:

```bash
mkdir -p ~/.agents/skills
git clone https://github.com/YOUR_NAME/answer-embedding-skill.git ~/.agents/skills/answer-embedding
```

Restart Codex or start a new session after installing.

## Use

Ask Codex:

> 用 answer-embedding skill，把这个文件夹里的各区试卷和总答案匹配，生成答案嵌入版 Word 和互动 HTML。

## Scripts

- `scripts/embed_answers.py`: generate district folders and embedded-answer Word files
- `scripts/docx_to_interactive_html.py`: generate large-font interactive HTML from embedded Word files

The scripts are intentionally project-adaptable. For a new dataset, check the district names, answer-document filename, and file-matching rules before running.
# answer-embedding-skill
