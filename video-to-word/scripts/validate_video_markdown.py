#!/usr/bin/env python3

import argparse
import json
import re
from pathlib import Path


REQUIRED_SECTIONS = (
    "第一部分  核心观点与内容骨架",
    "第二部分  方法、案例、反例与术语",
    "第三部分  应用建议、工作流与工具分工",
    "第四部分  风险、核验与内容边界",
    "第五部分  分段总结与行动建议",
    "第六部分  最终结论与信息来源",
    "附件 A  完整转写文稿",
)


def validate_markdown(path, required_sections=REQUIRED_SECTIONS):
    path = Path(path).expanduser().resolve()
    errors = []
    report = {
        "ok": False,
        "path": str(path),
        "errors": errors,
        "text_chars": 0,
        "main_body_chars": 0,
        "missing_sections": [],
        "section_order_valid": False,
        "transcript_attachment_last": False,
        "transcript_time_ranges": 0,
        "distinct_text_colors": 0,
        "cover_reference": "",
        "cover_exists": False,
    }
    if not path.is_file():
        errors.append("file_missing")
        return report

    text = path.read_text(encoding="utf-8")
    report["text_chars"] = len(text)
    report["missing_sections"] = [item for item in required_sections if item not in text]
    positions = [text.find(item) for item in required_sections]
    report["section_order_valid"] = all(position >= 0 for position in positions) and positions == sorted(positions)
    level_two_headings = re.findall(r"^##\s+(.+)$", text, flags=re.MULTILINE)
    report["transcript_attachment_last"] = bool(level_two_headings and level_two_headings[-1].startswith("附件 A  完整转写文稿"))
    attachment_index = text.find("附件 A  完整转写文稿")
    report["main_body_chars"] = attachment_index if attachment_index >= 0 else 0
    attachment_text = text[attachment_index:] if attachment_index >= 0 else ""
    report["transcript_time_ranges"] = len(re.findall(r"(?:\d{2}:)?\d{2}:\d{2}\s*-\s*(?:\d{2}:)?\d{2}:\d{2}", attachment_text))
    report["distinct_text_colors"] = len(set(re.findall(r"color:#([0-9A-Fa-f]{6})", text)))
    references = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", text)
    if references:
        cover_reference = references[0].strip().strip("<>")
        report["cover_reference"] = cover_reference
        cover_path = Path(cover_reference)
        if not cover_path.is_absolute():
            cover_path = path.parent / cover_path
        report["cover_exists"] = cover_path.is_file()

    checks = (
        (report["text_chars"] >= 1000, "insufficient_text"),
        (report["main_body_chars"] >= 500, "insufficient_main_body"),
        (not report["missing_sections"], "missing_sections"),
        (report["section_order_valid"], "invalid_section_order"),
        (report["transcript_attachment_last"], "transcript_attachment_not_last"),
        (report["transcript_time_ranges"] > 0, "transcript_time_ranges_missing"),
        (report["distinct_text_colors"] >= 5, "insufficient_color_semantics"),
        (bool(report["cover_reference"]), "cover_reference_missing"),
        (report["cover_exists"], "cover_asset_missing"),
    )
    for passed, error in checks:
        if not passed:
            errors.append(error)
    report["ok"] = not errors
    return report


def main():
    parser = argparse.ArgumentParser(description="Validate an Obsidian video digest with a final transcript appendix.")
    parser.add_argument("markdown", type=Path)
    args = parser.parse_args()
    report = validate_markdown(args.markdown)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report["ok"] else 1)


if __name__ == "__main__":
    main()
