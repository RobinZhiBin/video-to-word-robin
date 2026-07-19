#!/usr/bin/env python3

import argparse
import json
import re
from pathlib import Path


REQUIRED_SECTIONS = (
    "第一部分  完整文稿整理",
    "第二部分  分层调度方法详解",
    "第三部分  工具分工与任务路由",
    "第四部分  可直接复用的工作流与提示词",
    "第五部分  风险、核验与落地边界",
    "第六部分  分段总结与最终提炼",
    "最终结论",
)


def validate_markdown(path, required_sections=REQUIRED_SECTIONS):
    path = Path(path).expanduser().resolve()
    errors = []
    report = {
        "ok": False,
        "path": str(path),
        "errors": errors,
        "text_chars": 0,
        "missing_sections": [],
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
    colors = set(re.findall(r"color:#([0-9A-Fa-f]{6})", text))
    report["distinct_text_colors"] = len(colors)
    references = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", text)
    if references:
        cover_reference = references[0].strip().strip("<>")
        report["cover_reference"] = cover_reference
        cover_path = Path(cover_reference)
        if not cover_path.is_absolute():
            cover_path = path.parent / cover_path
        report["cover_exists"] = cover_path.is_file()

    if report["text_chars"] < 1000:
        errors.append("insufficient_text")
    if report["missing_sections"]:
        errors.append("missing_sections")
    if report["distinct_text_colors"] < 5:
        errors.append("insufficient_color_semantics")
    if not report["cover_reference"]:
        errors.append("cover_reference_missing")
    elif not report["cover_exists"]:
        errors.append("cover_asset_missing")
    report["ok"] = not errors
    return report


def main():
    parser = argparse.ArgumentParser(description="Validate a video-to-word Obsidian Markdown article.")
    parser.add_argument("markdown", type=Path)
    args = parser.parse_args()
    report = validate_markdown(args.markdown)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report["ok"] else 1)


if __name__ == "__main__":
    main()
