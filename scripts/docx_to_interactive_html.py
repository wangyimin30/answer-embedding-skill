from __future__ import annotations

import base64
import html
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


ROOT = Path.cwd()
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "v": "urn:schemas-microsoft-com:vml",
}
W = f"{{{NS['w']}}}"


def qn(prefix: str, tag: str) -> str:
    return f"{{{NS[prefix]}}}{tag}"


def read_relationships(zf: zipfile.ZipFile) -> dict[str, str]:
    rels: dict[str, str] = {}
    try:
        root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
    except KeyError:
        return rels
    for rel in root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            if not target.startswith("/"):
                target = "word/" + target
            rels[rid] = target.lstrip("/")
    return rels


def color_val(run: ET.Element) -> str:
    color = run.find("w:rPr/w:color", NS)
    if color is None:
        return ""
    return (color.attrib.get(qn("w", "val")) or "").upper()


def is_blue_answer(run: ET.Element) -> bool:
    return color_val(run) == "0000FF"


def text_from_run(run: ET.Element) -> str:
    parts: list[str] = []
    for child in run:
        if child.tag == qn("w", "t"):
            parts.append(child.text or "")
        elif child.tag == qn("w", "tab"):
            parts.append("    ")
        elif child.tag == qn("w", "br"):
            parts.append("\n")
    return "".join(parts)


def text_from_paragraph(p: ET.Element) -> str:
    return "".join(t.text or "" for t in p.findall(".//w:t", NS))


def paragraph_contains_blue(p: ET.Element) -> bool:
    return any(is_blue_answer(r) and text_from_run(r).strip() for r in p.findall("w:r", NS))


def render_button(answer_id: int) -> str:
    return (
        f'<button class="answer-btn" type="button" '
        f'onclick="toggleAnswer({answer_id}, this)">解析</button>'
    )


def plain_text_from_html(fragment: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", fragment)).strip()


def split_long_answer(fragment: str) -> list[str]:
    plain = plain_text_from_html(fragment)
    if len(plain) < 45:
        return [fragment]

    split_patterns = [
        r"(?=（\d+）)",
        r"(?=方向[一二三四]：)",
        r"(?=示例\d*[:：])",
        r"(?=内容选择上[，,])",
        r"(?=语言表达上[，,])",
        r"(?=结构上[，,])",
        r"(?=作用[:：])",
        r"(?=观点[一二三四]：)",
    ]
    for pattern in split_patterns:
        parts = [p.strip() for p in re.split(pattern, fragment) if p.strip()]
        if len(parts) > 1:
            return parts

    sentence_parts = re.split(r"(?<=[。；;])", fragment)
    parts = [p.strip() for p in sentence_parts if p.strip()]
    if len(parts) <= 1:
        return [fragment]

    grouped: list[str] = []
    current = ""
    for part in parts:
        if len(plain_text_from_html(current + part)) < 70:
            current += part
        else:
            if current:
                grouped.append(current)
            current = part
    if current:
        grouped.append(current)
    return grouped if len(grouped) > 1 else [fragment]


def render_answer_span(answer_id: int, text: str) -> str:
    parts = split_long_answer(text)
    if len(parts) == 1:
        return f'<span id="answer-{answer_id}" class="answer hidden">{text}</span>'
    lines = "".join(f'<span class="answer-line">{part}</span>' for part in parts)
    return f'<span id="answer-{answer_id}" class="answer answer-block hidden">{lines}</span>'


def run_has_underline(run: ET.Element) -> bool:
    underline = run.find("w:rPr/w:u", NS)
    if underline is None:
        return False
    val = underline.attrib.get(qn("w", "val"))
    return val not in ("none", "0")


def run_has_emphasis(run: ET.Element) -> bool:
    return run.find("w:rPr/w:em", NS) is not None


def decorate_run(run: ET.Element, rendered_text: str) -> str:
    if not rendered_text:
        return rendered_text
    classes: list[str] = []
    if run_has_emphasis(run):
        classes.append("emphasis-dot")
    if classes:
        rendered_text = f'<span class="{" ".join(classes)}">{rendered_text}</span>'
    if run_has_underline(run):
        rendered_text = f"<u>{rendered_text}</u>"
    return rendered_text


def render_runs(p: ET.Element, answer_counter: list[int]) -> str:
    out: list[str] = []
    in_answer = False
    answer_id = -1
    answer_buf: list[str] = []

    def flush_answer() -> None:
        nonlocal in_answer, answer_id, answer_buf
        if not in_answer:
            return
        text = "".join(answer_buf)
        out.append(render_button(answer_id))
        out.append(render_answer_span(answer_id, text))
        in_answer = False
        answer_id = -1
        answer_buf = []

    for child in p:
        if child.tag == qn("w", "r"):
            raw_text = html.escape(text_from_run(child)).replace("\n", "<br>")
            run_text = decorate_run(child, raw_text)
            if is_blue_answer(child) and run_text.strip():
                if not in_answer:
                    answer_counter[0] += 1
                    answer_id = answer_counter[0]
                    answer_buf = []
                    in_answer = True
                answer_buf.append(run_text)
            else:
                flush_answer()
                if run_text:
                    out.append(run_text)
                out.append(render_drawings(child, answer_counter))
        elif child.tag == qn("w", "hyperlink"):
            flush_answer()
            out.append(html.escape("".join(t.text or "" for t in child.findall(".//w:t", NS))))
    flush_answer()
    return "".join(out)


def image_data_uri(path: str) -> str:
    suffix = Path(path).suffix.lower()
    mime = {
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".gif": "image/gif",
        ".bmp": "image/bmp",
        ".emf": "image/x-emf",
        ".wmf": "image/x-wmf",
    }.get(suffix, "application/octet-stream")
    return mime


class DocxHtmlRenderer:
    def __init__(self, docx_path: Path):
        self.docx_path = docx_path
        self.zf = zipfile.ZipFile(docx_path)
        self.rels = read_relationships(self.zf)
        self.answer_counter = [0]

    def close(self) -> None:
        self.zf.close()

    def media_uri(self, rid: str) -> str:
        target = self.rels.get(rid)
        if not target:
            return ""
        try:
            data = self.zf.read(target)
        except KeyError:
            return ""
        mime = image_data_uri(target)
        return f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"

    def render_image_from_rid(self, rid: str) -> str:
        uri = self.media_uri(rid)
        if not uri:
            return ""
        return f'<img class="doc-image" src="{uri}" alt="">'

    def render_drawing(self, node: ET.Element) -> str:
        pieces: list[str] = []
        for blip in node.findall(".//a:blip", NS):
            rid = blip.attrib.get(qn("r", "embed")) or blip.attrib.get(qn("r", "link"))
            if rid:
                pieces.append(self.render_image_from_rid(rid))

        seen_textboxes: set[str] = set()
        for txbx in node.findall(".//w:txbxContent", NS):
            inner: list[str] = []
            for p in txbx.findall("w:p", NS):
                text = render_paragraph_xml(p, self.answer_counter, inside_textbox=True)
                if text:
                    inner.append(text)
            inner_html = "".join(inner)
            plain = re.sub(r"\s+", "", "".join(t.text or "" for t in txbx.findall(".//w:t", NS)))
            if inner and plain not in seen_textboxes:
                seen_textboxes.add(plain)
                pieces.append('<div class="text-box">' + inner_html + "</div>")
        return "".join(pieces)

    def render_paragraph(self, p: ET.Element) -> str:
        return render_paragraph_xml(p, self.answer_counter, renderer=self)

    def render_table(self, tbl: ET.Element) -> str:
        rows: list[str] = []
        for tr in tbl.findall("w:tr", NS):
            cells: list[str] = []
            for tc in tr.findall("w:tc", NS):
                cell_parts: list[str] = []
                for child in tc:
                    if child.tag == qn("w", "p"):
                        cell_parts.append(self.render_paragraph(child))
                    elif child.tag == qn("w", "tbl"):
                        cell_parts.append(self.render_table(child))
                cells.append("<td>" + "".join(cell_parts) + "</td>")
            rows.append("<tr>" + "".join(cells) + "</tr>")
        return '<table class="doc-table">' + "".join(rows) + "</table>"

    def render_body(self) -> str:
        root = ET.fromstring(self.zf.read("word/document.xml"))
        body = root.find("w:body", NS)
        if body is None:
            return ""
        raw_parts: list[str] = []
        for child in body:
            if child.tag == qn("w", "p"):
                raw_parts.append(self.render_paragraph(child))
            elif child.tag == qn("w", "tbl"):
                raw_parts.append(self.render_table(child))

        parts: list[str] = []
        blank_streak = 0
        for part in raw_parts:
            is_blank = 'class="doc-p blank"' in part
            if is_blank:
                blank_streak += 1
                if blank_streak > 1:
                    continue
            else:
                blank_streak = 0
            parts.append(part)
        return "\n".join(parts)


CURRENT_RENDERER: DocxHtmlRenderer | None = None


def render_drawings(run: ET.Element, answer_counter: list[int]) -> str:
    if CURRENT_RENDERER is None:
        return ""
    return CURRENT_RENDERER.render_drawing(run)


def render_paragraph_xml(
    p: ET.Element,
    answer_counter: list[int],
    renderer: DocxHtmlRenderer | None = None,
    inside_textbox: bool = False,
) -> str:
    global CURRENT_RENDERER
    old_renderer = CURRENT_RENDERER
    if renderer is not None:
        CURRENT_RENDERER = renderer
    try:
        content = render_runs(p, answer_counter)
    finally:
        CURRENT_RENDERER = old_renderer
    direct_text = "".join(text_from_run(r) for r in p.findall("w:r", NS)).strip()
    if not direct_text and ('class="text-box"' in content or 'class="doc-image"' in content):
        return content
    if not content.strip():
        if any((child.tag == qn("w", "r") and child.findall(".//a:blip", NS)) for child in p):
            return f'<p class="doc-p">{content}</p>'
        return '<p class="doc-p blank">&nbsp;</p>'
    cls = "doc-p textbox-p" if inside_textbox else "doc-p"
    return f'<p class="{cls}">{content}</p>'


CSS = """
body {
  margin: 0;
  background: #f4f4f1;
  color: #111;
  font-family: "Source Han Sans SC", "Noto Sans CJK SC", "思源黑体", "PingFang SC", "Microsoft YaHei", sans-serif;
  font-size: 26pt;
  line-height: 1.65;
}
.page {
  max-width: 1180px;
  margin: 0 auto;
  padding: 28px 38px 80px;
  background: #fff;
  min-height: 100vh;
}
.doc-p { margin: 0.22em 0; white-space: pre-wrap; }
.blank {
  min-height: 0.25em;
  margin: 0.04em 0;
  line-height: 0.25;
}
.doc-table {
  border-collapse: collapse;
  margin: 0.7em 0;
  width: auto;
  max-width: 100%;
}
.doc-table td {
  border: 1.5px solid #111;
  padding: 0.18em 0.4em;
  vertical-align: top;
}
.doc-image {
  width: 100%;
  max-width: 100%;
  height: auto;
  display: block;
  margin: 0.45em 0;
  image-rendering: auto;
}
.text-box {
  border: 1.5px solid #999;
  padding: 0.45em 0.75em;
  margin: 0.7em 0;
  background: #fff;
}
.textbox-p { margin: 0.15em 0; }
.answer-btn {
  appearance: none;
  border: 1.5px solid #2563eb;
  background: #eff6ff;
  color: #1d4ed8;
  border-radius: 6px;
  padding: 0.08em 0.45em;
  margin: 0 0.25em;
  font-size: 0.72em;
  cursor: pointer;
  vertical-align: baseline;
}
.answer-btn.active {
  background: #1d4ed8;
  color: #fff;
}
.answer {
  color: #0000ff;
}
.answer-block {
  display: block;
  margin: 0.18em 0 0.28em;
}
.answer-line {
  display: block;
  margin: 0.08em 0;
}
.emphasis-dot {
  text-emphasis: filled dot;
  -webkit-text-emphasis: filled dot;
  text-emphasis-position: under;
  -webkit-text-emphasis-position: under;
}
.hidden {
  display: none;
}
@media print {
  body { background: #fff; }
  .page { max-width: none; padding: 0; }
  .answer-btn { display: none; }
  .answer.hidden { display: inline; }
}
"""


JS = """
function toggleAnswer(id, btn) {
  const el = document.getElementById('answer-' + id);
  if (!el) return;
  const hidden = el.classList.toggle('hidden');
  btn.classList.toggle('active', !hidden);
  btn.textContent = hidden ? '解析' : '隐藏';
}
"""


def render_docx_to_html(docx_path: Path, html_path: Path) -> int:
    renderer = DocxHtmlRenderer(docx_path)
    try:
        body = renderer.render_body()
        count = renderer.answer_counter[0]
    finally:
        renderer.close()
    title = html.escape(docx_path.stem)
    html_text = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<style>{CSS}</style>
</head>
<body>
<main class="page">
{body}
</main>
<script>{JS}</script>
</body>
</html>
"""
    html_path.write_text(html_text, encoding="utf-8")
    return count


def main() -> None:
    report: list[str] = []
    for folder in sorted(ROOT.glob("*区")):
        docx_files = sorted(folder.glob("2 答案嵌入版word - *.docx"))
        if not docx_files:
            continue
        docx_path = docx_files[0]
        html_path = folder / f"3 答案嵌入互动版 - {docx_path.stem.replace('2 答案嵌入版word - ', '')}.html"
        count = render_docx_to_html(docx_path, html_path)
        report.append(f"{folder.name}: {html_path.name}，解析按钮 {count} 个")
    (ROOT / "批处理工具" / "html生成报告.txt").write_text("\n".join(report), encoding="utf-8")


if __name__ == "__main__":
    main()
