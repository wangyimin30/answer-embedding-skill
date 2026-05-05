---
name: answer-embedding
description: Use this skill whenever the user asks to整理试卷、匹配题目和参考答案、把答案嵌入 Word 作答区、保留原卷表格/图片/文本框/下划线格式、删除卷末参考答案，或把答案嵌入版 Word 做成大字号 HTML 并用“解析”按钮逐题显示/隐藏答案。特别适用于各区一模二模卷、语文试卷、题目卷和总答案文档批量配对处理。
---

# Answer Embedding

This skill turns a folder of district exam papers plus answer document(s) into:

1. One folder per district.
2. `1 源文件 - ...` preserving the original source paper.
3. `2 答案嵌入版word - ...docx`, with answers embedded in the original answer areas and colored blue.
4. `3 答案嵌入互动版 - ...html`, with large 一号-style text and per-answer `解析` buttons.

Use the bundled scripts in `scripts/` whenever the source layout resembles the Shanghai district exam papers handled in this workflow.

## Core Principles

- Preserve the source file. Copy it into each district folder before producing edited versions.
- Do not assume questions and answers live in the same document. They may be:
  - one question file plus one answer file,
  - many district question files plus one combined answer file,
  - many district question files plus many separate district answer files,
  - or PDF question papers paired with Word/PDF answer documents.
- Always infer and verify pairing from district names, filenames, titles, question counts, and answer headings. When filenames are ambiguous, inspect document text before matching.
- Do not use low-fidelity `.doc` conversion tools such as `textutil` for the final Word output. They can destroy fonts, underlines, tables, and floating text boxes.
- Prefer LibreOffice `soffice --headless --convert-to docx` for converting legacy `.doc` papers to `.docx`. If LibreOffice crashes inside the sandbox, request approval to run it outside the sandbox.
- If the source question paper is PDF, first preserve it as the source file, then extract/convert it into an editable working document while preserving text, underlined sentences, emphasis dots/加点字, tables, images, diagrams, and page order as much as possible. Prefer structure-aware PDF tools/OCR over plain text extraction. If exact editing inside the PDF-derived layout is unsafe, keep diagrams/images intact and place blue answers directly below the relevant visual or answer area.
- Treat the combined answer document as the source of truth for answer text.
- In the generated Word embedded-answer file, no visible text should be smaller than 小四, i.e. 12 pt. Preserve larger source sizes, but raise any smaller or unspecified runs to at least 12 pt.
- Embed answers into the original answer area whenever possible:
  - Fill blanks and long spaces inline.
  - Fill choice letters into the original parentheses.
  - For subquestions like `（1）...（2）...`, split the answer by real subquestion markers and place each part separately.
  - For table cells containing placeholders like `（1）`, replace the cell content with the matching blue answer.
  - For slash segmentation questions, keep the original sentence and add only the missing `/` marks in blue.
  - When a poetry/couplet answer has more whitespace-separated pieces than blanks, keep the early blanks as-is and merge the remaining tail into the final blank. This prevents answers such as `会当凌绝顶 一 览众山小` from becoming incomplete.
  - For images, diagrams, and floating text boxes that cannot be safely edited, keep the graphic untouched and place the blue answer directly below the graphic.
  - If a floating text box covers the inserted answer, insert after the visual block and its following blank layout paragraphs.
- Remove the original reference-answer tail after embedding. Avoid removing normal body text that merely contains words like `答案` in a title.
- Clean recognizable conversion artifacts, for example stray text like `（ OI （代己E）...`, when it appears after normal writing-rubric text.

## Word Embedding Workflow

1. Inspect filenames and identify district source papers and answer document(s). Accept Word or PDF sources.
2. Convert answer document(s) to plain text for parsing. If answers are split across files, parse each file separately and match by district/title.
3. Split answer sections by district headings such as `松江区...参考答案`, or use each separate answer file as its own section.
4. Parse numbered answers, preserving subquestion markers.
5. For each district:
   - Create the district folder.
   - Copy the original `.doc` into it as `1 源文件 - ...`.
   - Convert the source paper to `.docx` with LibreOffice.
   - Embed blue answers into blanks, parentheses, tables, diagrams, and answer lines.
   - Delete the reference-answer tail.
   - Save as `2 答案嵌入版word - ...docx`.
6. Write a processing report listing parsed answers and unmatched question numbers.

Use:

```bash
python3 scripts/embed_answers.py
```

The script expects to run from the paper folder. If using it outside this project, adapt the `DISTRICTS`, answer-document filename, and filename matching rules.

## Interactive HTML Workflow

After the embedded Word files are correct:

1. Read each `2 答案嵌入版word - ...docx`.
2. Convert paragraphs, tables, images, and text boxes to HTML.
3. Detect blue answer runs (`0000FF`) and wrap them in hidden spans.
4. Add a `解析` button before each answer span; clicking toggles that answer only.
5. Set body font size to `26pt`, matching Chinese 一号 font size.
6. Use 思源黑体-style sans-serif fonts first: `Source Han Sans SC`, then `Noto Sans CJK SC`, `思源黑体`, `PingFang SC`, and `Microsoft YaHei`.
7. Preserve text decorations from Word, especially underlines and emphasis dots/加点. Do not strip marked text when converting to HTML.
8. Collapse repeated blank layout paragraphs so floating text boxes do not create large empty gaps before the answer.
9. Enlarge document images and charts to the content width in HTML, so small text inside screenshots/diagrams is close to the surrounding 一号 text size.
10. For long answers, split display into readable paragraphs. Split on markers like `（1）`, `（2）`, `方向一：`, `内容选择上，`, `语言表达上，`, or sentence boundaries when there are several aspects.
11. Place the HTML beside the Word file as `3 答案嵌入互动版 - ...html`.

Use:

```bash
python3 scripts/docx_to_interactive_html.py
```

## Verification Checklist

After Word generation, check:

- All district folders exist.
- Each folder has source and embedded Word files.
- No unmatched question numbers in the report.
- Tables remain tables, not flattened text.
- Underlined/marked sentences and floating text boxes remain visible.
- Diagram/image questions preserve the graphic.
- Answers are blue.
- Word text size is at least 小四 / 12 pt throughout the generated embedded-answer file.
- Reference-answer sections at the end are removed.
- No conversion garbage remains.

After HTML generation, check:

- Each district folder has an HTML file.
- Text is large, around 一号 size.
- Tables and images render.
- Chart/image text is large enough to read comfortably beside 一号 body text.
- Underlines and 加点/着重号 remain visible in body text.
- Repeated Word layout blanks are compressed in HTML.
- Long multi-aspect answers appear as separate lines/paragraphs, not one crowded run-on span.
- `解析` buttons exist.
- Answers are hidden initially.
- Each button toggles only its nearby answer.

## Common Pitfalls

- `.doc` conversion can silently degrade layout. If a final Word file loses tables or underlines, switch conversion method before doing more answer-placement work.
- Floating text boxes are often anchored near a question but visually cover following paragraphs. Place answers after the visual block, not merely after the anchor paragraph.
- Score labels like `（2分）` are not subquestion markers. Do not split answers on them.
- Some answers contain `答案示例`; keep that content when it is the actual embedded answer, but remove the separate reference-answer tail at the end of the paper.
