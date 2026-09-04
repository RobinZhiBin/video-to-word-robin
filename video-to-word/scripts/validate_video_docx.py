#!/usr/bin/env python3

import argparse
import json
import re
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from docx import Document


REQUIRED_SECTIONS = (
    "第一部分  核心观点与内容骨架",
    "第二部分  方法、案例、反例与术语",
    "第三部分  应用建议、工作流与工具分工",
    "第四部分  风险、核验与内容边界",
    "第五部分  分段总结与行动建议",
    "第六部分  最终结论与信息来源",
    "附件 A  完整转写文稿",
)


def collect_paragraphs(doc):
    paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs.extend(cell.paragraphs)
    return paragraphs


def validate_document(path, required_sections=REQUIRED_SECTIONS):
    path = Path(path).expanduser().resolve()
    errors = []
    report = {
        "ok": False,
        "path": str(path),
        "errors": errors,
        "embedded_media": 0,
        "inline_shapes": 0,
        "cover_before_reading_guide": False,
        "section_order_valid": False,
        "transcript_attachment_last": False,
        "transcript_time_ranges": 0,
        "paragraphs": 0,
        "tables": 0,
        "text_chars": 0,
        "main_body_chars": 0,
        "colored_runs": 0,
        "distinct_text_colors": 0,
        "missing_sections": [],
    }
    if not path.exists():
        errors.append("file_missing")
        return report
    try:
        with ZipFile(path) as archive:
            if archive.testzip():
                errors.append("corrupt_archive")
            report["embedded_media"] = sum(name.startswith("word/media/") for name in archive.namelist())
    except BadZipFile:
        errors.append("invalid_docx_zip")
        return report
    try:
        doc = Document(path)
    except Exception as exc:
        errors.append(f"docx_open_failed:{type(exc).__name__}")
        return report

    paragraphs = collect_paragraphs(doc)
    text = "\n".join(paragraph.text for paragraph in paragraphs)
    body_text = "\n".join(paragraph.text for paragraph in doc.paragraphs)
    colors = [
        str(run.font.color.rgb)
        for paragraph in paragraphs
        for run in paragraph.runs
        if run.font.color.rgb
    ]
    report["inline_shapes"] = len(doc.inline_shapes)
    drawing_indexes = [index for index, paragraph in enumerate(doc.paragraphs) if paragraph._p.xpath(".//w:drawing")]
    reading_guide_indexes = [index for index, paragraph in enumerate(doc.paragraphs) if "阅读说明与色彩标注" in paragraph.text]
    report["cover_before_reading_guide"] = bool(drawing_indexes and reading_guide_indexes and drawing_indexes[0] < reading_guide_indexes[0])
    report["paragraphs"] = len(doc.paragraphs)
    report["tables"] = len(doc.tables)
    report["text_chars"] = len(text)
    report["colored_runs"] = len(colors)
    report["distinct_text_colors"] = len(set(colors))
    report["missing_sections"] = [item for item in required_sections if item not in body_text]
    positions = [body_text.find(item) for item in required_sections]
    report["section_order_valid"] = all(position >= 0 for position in positions) and positions == sorted(positions)
    heading_ones = [paragraph.text for paragraph in doc.paragraphs if paragraph.style and paragraph.style.name == "Heading 1"]
    report["transcript_attachment_last"] = bool(heading_ones and heading_ones[-1].startswith("附件 A  完整转写文稿"))
    attachment_index = body_text.find("附件 A  完整转写文稿")
    report["main_body_chars"] = attachment_index if attachment_index >= 0 else 0
    attachment_text = body_text[attachment_index:] if attachment_index >= 0 else ""
    report["transcript_time_ranges"] = len(re.findall(r"(?:\d{2}:)?\d{2}:\d{2}\s*-\s*(?:\d{2}:)?\d{2}:\d{2}", attachment_text))

    checks = (
        (report["embedded_media"] == 1, "embedded_media_expected_1"),
        (report["inline_shapes"] == 1, "inline_shapes_expected_1"),
        (report["cover_before_reading_guide"], "cover_not_before_reading_guide"),
        (not report["missing_sections"], "missing_sections"),
        (report["section_order_valid"], "invalid_section_order"),
        (report["transcript_attachment_last"], "transcript_attachment_not_last"),
        (report["transcript_time_ranges"] > 0, "transcript_time_ranges_missing"),
        (report["text_chars"] >= 1000, "insufficient_text"),
        (report["main_body_chars"] >= 500, "insufficient_main_body"),
        (report["distinct_text_colors"] >= 5, "insufficient_color_semantics"),
    )
    for passed, error in checks:
        if not passed:
            errors.append(error)
    report["ok"] = not errors
    return report


def main():
    parser = argparse.ArgumentParser(description="Validate an editable video digest with a final transcript appendix.")
    parser.add_argument("docx", type=Path)
    args = parser.parse_args()
    report = validate_document(args.docx)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report["ok"] else 1)


if __name__ == "__main__":
    main()
