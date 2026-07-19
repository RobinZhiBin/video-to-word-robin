#!/usr/bin/env python3

import argparse
import json
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from docx import Document


REQUIRED_SECTIONS = (
    "第一部分  完整文稿整理",
    "第二部分  分层调度方法详解",
    "第三部分  工具分工与任务路由",
    "第四部分  可直接复用的工作流与提示词",
    "第五部分  风险、核验与落地边界",
    "第六部分  分段总结与最终提炼",
    "最终结论",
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
        "paragraphs": 0,
        "tables": 0,
        "text_chars": 0,
        "colored_runs": 0,
        "distinct_text_colors": 0,
        "missing_sections": [],
    }
    if not path.exists():
        errors.append("file_missing")
        return report
    try:
        with ZipFile(path) as archive:
            corrupt_member = archive.testzip()
            if corrupt_member:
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
    colors = []
    for paragraph in paragraphs:
        for run in paragraph.runs:
            if run.font.color.rgb:
                colors.append(str(run.font.color.rgb))
    report["inline_shapes"] = len(doc.inline_shapes)
    drawing_indexes = [
        index
        for index, paragraph in enumerate(doc.paragraphs)
        if paragraph._p.xpath(".//w:drawing")
    ]
    reading_guide_indexes = [
        index
        for index, paragraph in enumerate(doc.paragraphs)
        if "阅读说明与色彩标注" in paragraph.text
    ]
    report["cover_before_reading_guide"] = bool(
        drawing_indexes
        and reading_guide_indexes
        and drawing_indexes[0] < reading_guide_indexes[0]
    )
    report["paragraphs"] = len(doc.paragraphs)
    report["tables"] = len(doc.tables)
    report["text_chars"] = len(text)
    report["colored_runs"] = len(colors)
    report["distinct_text_colors"] = len(set(colors))
    report["missing_sections"] = [item for item in required_sections if item not in text]
    if report["embedded_media"] != 1:
        errors.append("embedded_media_expected_1")
    if report["inline_shapes"] != 1:
        errors.append("inline_shapes_expected_1")
    if not report["cover_before_reading_guide"]:
        errors.append("cover_not_before_reading_guide")
    if report["missing_sections"]:
        errors.append("missing_sections")
    if report["text_chars"] < 1000:
        errors.append("insufficient_text")
    if report["distinct_text_colors"] < 5:
        errors.append("insufficient_color_semantics")
    report["ok"] = not errors
    return report


def main():
    parser = argparse.ArgumentParser(description="Validate an editable video summary Word document with exactly one cover image.")
    parser.add_argument("docx", type=Path)
    args = parser.parse_args()
    report = validate_document(args.docx)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report["ok"] else 1)


if __name__ == "__main__":
    main()
