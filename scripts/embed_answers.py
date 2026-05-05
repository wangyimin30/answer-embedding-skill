from __future__ import annotations

import re
import shutil
import subprocess
from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor, Pt
from docx.text.paragraph import Paragraph
from docx.table import Table


ROOT = Path.cwd()
TMP = ROOT / "批处理工具" / "_converted"
ANSWER_DOCX = ROOT / "2026届初三二模答案（全）.docx"


DISTRICTS = [
    "松江区", "黄浦区", "闵行区", "崇明区", "静安区", "杨浦区", "嘉定区", "宝山区",
    "虹口区", "长宁区", "奉贤区", "浦东区", "徐汇区", "金山区", "普陀区", "青浦区",
]


def convert_to_txt(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        ["textutil", "-convert", dst.suffix.lstrip("."), "-output", str(dst), str(src)],
        check=True,
        cwd=ROOT,
    )


def convert_to_docx(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        dst.unlink()
    if src.suffix.lower() == ".docx":
        shutil.copy2(src, dst)
        return
    subprocess.run(
        [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            "--headless",
            "--convert-to",
            "docx",
            "--outdir",
            str(dst.parent),
            str(src),
        ],
        check=True,
        cwd=ROOT,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    generated = dst.parent / f"{src.stem}.docx"
    if generated != dst:
        if dst.exists():
            dst.unlink()
        generated.replace(dst)


def read_docx_text(path: Path) -> str:
    txt = TMP / f"{path.stem}.txt"
    convert_to_txt(path, txt)
    return txt.read_text(encoding="utf-8", errors="ignore")


def normalize_district(name: str) -> str:
    if name == "浦东区":
        return "浦东新区"
    return name


def split_answer_sections(text: str) -> dict[str, str]:
    headings: list[tuple[str, int]] = []
    for district in DISTRICTS:
        label = normalize_district(district)
        pattern = re.compile(rf"^{re.escape(label)}.*?参考答案\s*$", re.M)
        matches = list(pattern.finditer(text))
        if matches:
            # First occurrence is the table of contents; the later one is the section body.
            headings.append((district, matches[-1].start()))
    headings.sort(key=lambda item: item[1])

    sections: dict[str, str] = {}
    for idx, (district, start) in enumerate(headings):
        end = headings[idx + 1][1] if idx + 1 < len(headings) else len(text)
        sections[district] = text[start:end]
    return sections


def clean_answer_line(line: str) -> str:
    line = re.sub(r"中考语文二模卷.*?第\s*\d+\s*页", "", line)
    line = re.sub(r"\s+", " ", line).strip()
    return line


def parse_numbered_answers(section: str) -> dict[int, str]:
    answers: dict[int, list[str]] = {}
    current: int | None = None
    for raw in section.splitlines():
        line = clean_answer_line(raw)
        if not line:
            continue
        if "参考答案" in line or re.fullmatch(r"[一二三四]、.*", line) or re.fullmatch(r"（[一二三四]）.*", line):
            continue
        matches = list(re.finditer(r"(?<!\d)(\d{1,2})[\.．、]\s*", line))
        if matches and matches[0].start() == 0:
            for idx, match in enumerate(matches):
                current = int(match.group(1))
                answers.setdefault(current, [])
                start = match.end()
                end = matches[idx + 1].start() if idx + 1 < len(matches) else len(line)
                rest = line[start:end].strip()
                if rest:
                    answers[current].append(rest)
            continue
        if current is not None:
            answers[current].append(line)
    return {num: " ".join(parts).strip() for num, parts in answers.items() if " ".join(parts).strip()}


def find_district_source(district: str) -> Path | None:
    candidates = list(ROOT.glob(f"*{district}*.doc")) + list(ROOT.glob(f"*{district.replace('区', '')}*.doc"))
    candidates = [p for p in candidates if "答案（全）" not in p.name and p.parent == ROOT]
    return candidates[0] if candidates else None


def paragraph_text(paragraph) -> str:
    return "".join(run.text for run in paragraph.runs)


def paragraph_has_drawing(paragraph) -> bool:
    xml = paragraph._p.xml
    return "<w:drawing" in xml or "<w:pict" in xml


def iter_paragraphs(parent) -> list[Paragraph]:
    if isinstance(parent, DocxDocument):
        parent_elm = parent.element.body
    else:
        parent_elm = parent._element

    paragraphs: list[Paragraph] = []
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            paragraphs.append(Paragraph(child, parent))
        elif child.tag == qn("w:tbl"):
            table = Table(child, parent)
            for row in table.rows:
                for cell in row.cells:
                    paragraphs.extend(iter_paragraphs(cell))
    return paragraphs


def append_blue_answer(paragraph, answer: str) -> None:
    run = paragraph.add_run(f"  答案：{answer}")
    run.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)


def add_blue(paragraph, text: str) -> None:
    run = paragraph.add_run(text)
    run.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)


def clear_paragraph(paragraph) -> None:
    p = paragraph._p
    for child in list(p):
        if child.tag.endswith("}r"):
            p.remove(child)


def clean_for_embed(answer: str) -> str:
    answer = re.sub(r"^（?\d+分）\s*", "", answer).strip()
    answer = re.sub(r"\s+", " ", answer)
    return answer


def split_answer_parts(answer: str, count: int) -> list[str]:
    answer = clean_for_embed(answer)
    answer = re.sub(r"（\d+分）", "", answer).strip()
    if count <= 1:
        return [answer]
    parts = [p.strip() for p in re.split(r"\s{2,}|[；;]", answer) if p.strip()]
    if len(parts) < count:
        parts = [p.strip() for p in answer.split() if p.strip()]
    if len(parts) > count:
        parts = parts[: count - 1] + ["".join(parts[count - 1 :])]
    if len(parts) < count:
        parts += [""] * (count - len(parts))
    return parts[:count]


def extract_choice_answer(answer: str) -> str | None:
    answer = clean_for_embed(answer)
    match = re.search(r"(?<![A-Z])([A-D](?:、[A-D])*)(?![A-Z])", answer)
    if match:
        return match.group(1)
    return None


def extract_sub_answers(answer: str) -> list[str]:
    answer = clean_for_embed(answer)
    markers = list(re.finditer(r"[（(](\d+)[）)]", answer))
    if not markers:
        return []
    # Keep only sequential sub-question markers. This deliberately ignores score
    # notes like "（2分）", which do not match because of the extra "分".
    expected = 1
    filtered = []
    for marker in markers:
        if int(marker.group(1)) == expected:
            filtered.append(marker)
            expected += 1
    if not filtered:
        return []

    parts: list[str] = []
    for idx, marker in enumerate(filtered):
        start = marker.end()
        end = filtered[idx + 1].start() if idx + 1 < len(filtered) else len(answer)
        part = answer[start:end]
        part = re.sub(r"^[（(]?\d+分[）)]?\s*", "", part).strip()
        part = re.sub(r"[（(]\d+分[）)]", "", part).strip()
        part = re.sub(r"\s+", " ", part)
        if part:
            parts.append(part)
    return parts


def rebuild_with_segments(paragraph, segments: list[tuple[str, bool]]) -> None:
    clear_paragraph(paragraph)
    for text, is_answer in segments:
        if not text:
            continue
        if is_answer:
            add_blue(paragraph, text)
        else:
            paragraph.add_run(text)


def fill_inline_answer(paragraph, answer: str) -> bool:
    text = paragraph_text(paragraph)
    choice = extract_choice_answer(answer)
    if choice and re.search(r"（\s{2,}）", text):
        segments: list[tuple[str, bool]] = []
        cursor = 0
        for blank in re.finditer(r"（\s{2,}）", text):
            segments.append((text[cursor:blank.start()] + "（", False))
            segments.append((choice, True))
            segments.append(("）", False))
            cursor = blank.end()
        segments.append((text[cursor:], False))
        rebuild_with_segments(paragraph, segments)
        return True

    blanks = list(re.finditer(r" {6,}", text))
    if not blanks:
        return False
    parts = split_answer_parts(answer, len(blanks))
    segments: list[tuple[str, bool]] = []
    cursor = 0
    for idx, blank in enumerate(blanks):
        segments.append((text[cursor:blank.start()], False))
        segments.append((parts[idx], True))
        cursor = blank.end()
    segments.append((text[cursor:], False))
    rebuild_with_segments(paragraph, segments)
    return True


def fill_one_choice_blank(paragraph, value: str) -> bool:
    text = paragraph_text(paragraph)
    match = re.search(r"（\s{2,}）", text)
    if not match:
        return False
    value = clean_for_embed(value)
    rebuild_with_segments(
        paragraph,
        [(text[: match.start()] + "（", False), (value, True), ("）" + text[match.end() :], False)],
    )
    return True


def slash_positions(text: str) -> tuple[str, list[int]]:
    chars = []
    positions = []
    count = 0
    for ch in text:
        if ch == "/":
            positions.append(count)
        elif not ch.isspace():
            chars.append(ch)
            count += 1
    return "".join(chars), positions


def fill_slash_segmentation(paragraph, answer: str) -> bool:
    text = paragraph_text(paragraph)
    answer = clean_for_embed(answer)
    if "/" not in answer or "/" not in text:
        return False
    text_chars, existing = slash_positions(text)
    answer_chars, wanted = slash_positions(answer)
    if text_chars != answer_chars or len(wanted) <= len(existing):
        return False

    wanted_set = set(wanted)
    existing_set = set(existing)
    segments: list[tuple[str, bool]] = []
    count = 0
    for ch in text:
        if ch == "/":
            segments.append((ch, False))
            continue
        if not ch.isspace() and count in wanted_set and count not in existing_set:
            segments.append(("/", True))
        segments.append((ch, False))
        if not ch.isspace():
            count += 1
    if count in wanted_set and count not in existing_set:
        segments.append(("/", True))

    rebuild_with_segments(paragraph, segments)
    return True


def fill_subquestion_answers(paragraphs, start_idx: int, answer: str) -> bool:
    parts = extract_sub_answers(answer)
    if not parts:
        return False
    changed = False

    for part_idx, part in enumerate(parts, start=1):
        marker_re = re.compile(rf"[（(]\s*{part_idx}\s*[）)]")
        marker_pos = None
        for pos, later in enumerate(paragraphs[start_idx:], start=start_idx):
            later_text = paragraph_text(later)
            if pos > start_idx and is_question_start(later_text):
                break
            if marker_re.search(later_text.strip()):
                marker_pos = pos
                break
        if marker_pos is None:
            continue

        marker_para = paragraphs[marker_pos]
        marker_text = paragraph_text(marker_para).strip()
        if re.fullmatch(rf"[（(]\s*{part_idx}\s*[）)]", marker_text):
            fill_answer_space(marker_para, part)
            changed = True
            continue
        if fill_slash_segmentation(marker_para, part):
            changed = True
            continue
        if fill_inline_answer(marker_para, part):
            changed = True
            continue

        for target in paragraphs[marker_pos + 1 :]:
            target_text = paragraph_text(target)
            stripped = target_text.strip()
            if is_question_start(target_text) or re.match(r"^[（(]\s*\d+\s*[）)]", stripped):
                break
            if fill_slash_segmentation(target, part):
                changed = True
                break
            if fill_inline_answer(target, part):
                changed = True
                break
            if is_answer_space(target_text):
                fill_answer_space(target, part)
                changed = True
                break
    return changed


def format_sub_answers(answer: str) -> str:
    parts = extract_sub_answers(answer)
    if parts:
        return "  ".join(f"（{idx}）{part}" for idx, part in enumerate(parts, start=1))
    return clean_for_embed(answer)


def find_last_drawing_before_next_question(paragraphs, start_idx: int) -> int | None:
    last = None
    for pos, para in enumerate(paragraphs[start_idx + 1 :], start=start_idx + 1):
        text = paragraph_text(para)
        if is_question_start(text):
            break
        if paragraph_has_drawing(para):
            last = pos
    return last


def visual_insert_idx_after_drawing(paragraphs, drawing_idx: int) -> int:
    pos = drawing_idx
    for next_pos in range(drawing_idx + 1, len(paragraphs)):
        text = paragraph_text(paragraphs[next_pos])
        if is_question_start(text):
            break
        if text.strip() == "":
            pos = next_pos
            continue
        break
    return pos


def is_question_start(text: str) -> bool:
    return bool(re.match(r"^\s*\d{1,2}[\.．、]", text.strip()))


def is_answer_space(text: str) -> bool:
    stripped = text.strip()
    return stripped == "" or bool(re.fullmatch(r"[\s_＿—－-]{4,}", text))


def fill_answer_space(paragraph, answer: str) -> None:
    clear_paragraph(paragraph)
    add_blue(paragraph, clean_for_embed(answer))


def effective_style_size(run, paragraph) -> object | None:
    if run.font.size is not None:
        return run.font.size
    if run.style is not None and run.style.font.size is not None:
        return run.style.font.size
    if paragraph.style is not None and paragraph.style.font.size is not None:
        return paragraph.style.font.size
    return None


def enforce_min_font_size(doc: Document, min_pt: int = 12) -> None:
    minimum = Pt(min_pt)
    for paragraph in iter_paragraphs(doc):
        for run in paragraph.runs:
            size = effective_style_size(run, paragraph)
            if size is None or size < minimum:
                run.font.size = minimum


def is_reference_answer_heading(text: str) -> bool:
    stripped = re.sub(r"\s+", " ", text).strip()
    if not stripped or "答案示例" in stripped:
        return False
    if "参考答案" in stripped:
        return True
    return bool(re.search(r"(初三|中考|语文|测评|练习|质量).*答案\s*[:：]?$", stripped))


def remove_reference_answer_tail(doc: Document) -> int | None:
    paragraphs = iter_paragraphs(doc)
    threshold = int(len(paragraphs) * 0.45)
    start_idx = None
    for idx, paragraph in enumerate(paragraphs):
        if idx < threshold:
            continue
        if is_reference_answer_heading(paragraph_text(paragraph)):
            start_idx = idx
            break
    if start_idx is None:
        return None

    for paragraph in paragraphs[start_idx:]:
        element = paragraph._element
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
    return start_idx


def remove_conversion_garbled_text(doc: Document) -> None:
    # LibreOffice can expose a small legacy numbering artifact in one source doc
    # as visible text after the writing rubric. Trim only that recognizable tail.
    for paragraph in iter_paragraphs(doc):
        text = paragraph_text(paragraph)
        marker = "（ OI"
        if marker not in text:
            continue
        keep = text[: text.index(marker)].rstrip()
        clear_paragraph(paragraph)
        if keep:
            paragraph.add_run(keep)


def insert_paragraph_after(paragraph: Paragraph, text: str) -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    add_blue(new_para, clean_for_embed(text))
    return new_para


def insert_answers(docx_path: Path, answers: dict[int, str], output_path: Path) -> list[int]:
    doc = Document(docx_path)
    inserted: set[int] = set()
    wanted = set(answers)

    question_re = re.compile(r"^\s*(\d{1,2})[\.．、]")
    paragraphs = iter_paragraphs(doc)
    for idx, paragraph in enumerate(paragraphs):
        text = paragraph_text(paragraph).strip()
        match = question_re.match(text)
        if not match:
            continue
        num = int(match.group(1))
        if num not in wanted or num in inserted:
            continue

        if fill_inline_answer(paragraph, answers[num]):
            inserted.add(num)
            continue

        if fill_subquestion_answers(paragraphs, idx, answers[num]):
            inserted.add(num)
            continue

        drawing_idx = find_last_drawing_before_next_question(paragraphs, idx)
        if drawing_idx is not None:
            insert_after_idx = visual_insert_idx_after_drawing(paragraphs, drawing_idx)
            insert_paragraph_after(paragraphs[insert_after_idx], format_sub_answers(answers[num]))
            inserted.add(num)
            continue

        target = None
        for later in paragraphs[idx + 1 :]:
            later_text = paragraph_text(later)
            if is_question_start(later_text):
                break
            if paragraph_has_drawing(later):
                continue
            if is_answer_space(later_text):
                target = later
                break
        if target is not None:
            fill_answer_space(target, answers[num])
        else:
            insert_paragraph_after(paragraph, answers[num])
        inserted.add(num)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    remove_reference_answer_tail(doc)
    remove_conversion_garbled_text(doc)
    enforce_min_font_size(doc, 12)
    doc.save(output_path)
    return sorted(wanted - inserted)


def main() -> None:
    TMP.mkdir(parents=True, exist_ok=True)
    answer_text = read_docx_text(ANSWER_DOCX)
    sections = split_answer_sections(answer_text)

    report_lines: list[str] = []
    for district in DISTRICTS:
        src = find_district_source(district)
        if not src:
            report_lines.append(f"{district}: 未找到源文件")
            continue
        answers = parse_numbered_answers(sections.get(district, ""))
        if not answers:
            report_lines.append(f"{district}: 未解析到答案")
            continue

        folder = ROOT / district
        folder.mkdir(exist_ok=True)
        source_copy = folder / f"1 源文件 - {src.name}"
        if not source_copy.exists():
            shutil.copy2(src, source_copy)

        converted = TMP / f"{district}.docx"
        convert_to_docx(src, converted)
        embedded = folder / f"2 答案嵌入版word - {src.stem}.docx"
        missing = insert_answers(converted, answers, embedded)
        report_lines.append(
            f"{district}: 答案{len(answers)}题，已生成；未匹配题号：{', '.join(map(str, missing)) if missing else '无'}"
        )

    (ROOT / "批处理工具" / "处理报告.txt").write_text("\n".join(report_lines), encoding="utf-8")


if __name__ == "__main__":
    main()
