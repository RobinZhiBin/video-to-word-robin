#!/usr/bin/env python3

import argparse
import html
import json
import re
import sys
from pathlib import Path

from docx import Document

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from build_video_docx import INLINE_PATTERN, validate_input  # noqa: E402
from validate_video_docx import collect_paragraphs, validate_document  # noqa: E402
from validate_video_markdown import validate_markdown  # noqa: E402


def plain_source_text(value):
    return INLINE_PATTERN.sub(lambda match: match.group(2), str(value))


def docx_text(path):
    doc = Document(path)
    return "\n".join(paragraph.text for paragraph in collect_paragraphs(doc))


def markdown_text(path):
    value = Path(path).read_text(encoding="utf-8")
    value = re.sub(r"<[^>]+>", "", value)
    return html.unescape(value)


def expected_fragments(data):
    values = [
        data["metadata"]["title"],
        data["semantic_overview"]["one_sentence_thesis"],
        data["final_conclusion"],
    ]
    for unit in data["knowledge_units"]:
        values.extend((unit["title"], unit["source_quote"]))
    for segment in data["transcript_segments"]:
        values.extend((segment["time"], segment["title"], *segment["paragraphs"]))
    return [plain_source_text(value).strip() for value in values if plain_source_text(value).strip()]


def validate_pair(input_json, docx_path, markdown_path):
    input_json = Path(input_json).expanduser().resolve()
    data = validate_input(json.loads(input_json.read_text(encoding="utf-8")))
    docx_report = validate_document(docx_path)
    markdown_report = validate_markdown(markdown_path)
    doc_text = docx_text(docx_path) if docx_report["ok"] else ""
    md_text = markdown_text(markdown_path) if markdown_report["ok"] else ""
    fragments = expected_fragments(data)
    missing_docx = [value for value in fragments if value not in doc_text]
    missing_markdown = [value for value in fragments if value not in md_text]
    report = {
        "ok": docx_report["ok"] and markdown_report["ok"] and not missing_docx and not missing_markdown,
        "input_json": str(input_json),
        "docx_ok": docx_report["ok"],
        "markdown_ok": markdown_report["ok"],
        "checked_fragments": len(fragments),
        "missing_from_docx": missing_docx,
        "missing_from_markdown": missing_markdown,
    }
    return report


def main():
    parser = argparse.ArgumentParser(description="Validate Word and Markdown against the same video knowledge JSON.")
    parser.add_argument("input_json", type=Path)
    parser.add_argument("docx", type=Path)
    parser.add_argument("markdown", type=Path)
    args = parser.parse_args()
    report = validate_pair(args.input_json, args.docx, args.markdown)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report["ok"] else 1)


if __name__ == "__main__":
    main()
