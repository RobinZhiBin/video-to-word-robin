#!/usr/bin/env python3

import argparse
import html
import json
import re
import shutil
from pathlib import Path

from build_video_docx import COLORS, INLINE_PATTERN, knowledge_source_times, resolve_cover_image, validate_input


DEFAULT_TAGS = ("视频提炼", "知识沉淀", "完整转写附件")


def yaml_scalar(value):
    return json.dumps(str(value), ensure_ascii=False)


def safe_stem(value):
    cleaned = re.sub(r"[^\w\u4e00-\u9fff-]+", "_", str(value), flags=re.UNICODE).strip("_-")
    return (cleaned or "video")[:100]


def rich_text(value):
    text = str(value)
    output = []
    position = 0
    for match in INLINE_PATTERN.finditer(text):
        output.append(html.escape(text[position:match.start()]))
        color = COLORS[match.group(1)]
        output.append(f'<span style="color:#{color};font-weight:600">{html.escape(match.group(2))}</span>')
        position = match.end()
    output.append(html.escape(text[position:]))
    return "".join(output)


def table_cell(value):
    return rich_text(value).replace("|", "\\|").replace("\n", "<br>")


def add_table(lines, headers, rows):
    lines.append("| " + " | ".join(headers) + " |")
    lines.append("| " + " | ".join("---" for _ in headers) + " |")
    for row in rows:
        lines.append("| " + " | ".join(table_cell(value) for value in row) + " |")
    lines.append("")


def add_callout(lines, kind, title, body):
    lines.append(f"> [!{kind}] {title}")
    for paragraph in str(body).splitlines() or [""]:
        lines.append(f"> {rich_text(paragraph)}")
    lines.append("")


def copy_cover(cover_image_path, output_path):
    cover_image_path = resolve_cover_image(cover_image_path)
    assets_dir = output_path.parent / "_assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    suffix = cover_image_path.suffix.lower() or ".jpg"
    destination = assets_dir / f"{safe_stem(output_path.stem)}-cover{suffix}"
    if cover_image_path != destination:
        shutil.copy2(cover_image_path, destination)
    return destination, destination.relative_to(output_path.parent).as_posix()


def build_markdown(data, output_path, cover_image_path):
    data = validate_input(data)
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    cover_asset, cover_relative = copy_cover(cover_image_path, output_path)
    metadata = data["metadata"]
    overview = data["semantic_overview"]
    tags = metadata.get("tags") or DEFAULT_TAGS
    if not isinstance(tags, (list, tuple)):
        tags = [tags]

    lines = [
        "---",
        f"title: {yaml_scalar(metadata['title'])}",
        f"date: {yaml_scalar(metadata['date'])}",
        f"duration: {yaml_scalar(metadata['duration'])}",
        f"mode: {yaml_scalar(metadata['mode'])}",
        f"content_type: {yaml_scalar(overview['content_type'])}",
        f"source_video: {yaml_scalar(metadata['source'])}",
        f"cover: {yaml_scalar(cover_relative)}",
        "tags:",
    ]
    lines.extend(f"  - {yaml_scalar(tag)}" for tag in tags)
    lines.extend(["---", "", f"# {metadata['title']}", "", f"![视频代表性封面]({cover_relative})", ""])
    add_callout(lines, "abstract", "文档范围", f"正文优先呈现五分钟可扫读内容；全部有效口述放在末尾附件 A。视频时长：{metadata['duration']}。")

    lines.extend(["## 阅读说明与色彩标注", ""])
    add_callout(lines, "warning", "事实边界", data["fact_boundary"])
    color_rows = [
        ("蓝色", "{{blue|核心判断、主旨与框架}}"),
        ("紫色", "{{purple|方法、解读与执行路径}}"),
        ("绿色", "{{green|可复用行动与已验证实践}}"),
        ("红色", "{{red|风险、反例与人工责任}}"),
        ("橙色", "{{orange|数字、限制与证据缺口}}"),
    ]
    add_table(lines, ("标注色", "通用语义"), color_rows)
    lines.extend(["### 首屏关键结论", ""])
    lines.extend(f"- {rich_text(item)}" for item in data["key_takeaways"])
    lines.append("")

    lines.extend(["## 第一部分  核心观点与内容骨架", ""])
    add_callout(lines, "summary", "一句话主旨", overview["one_sentence_thesis"])
    lines.extend(["### 核心问题", "", f"- {rich_text(overview['core_question'])}", "", "### 内容骨架", ""])
    lines.extend(f"- {rich_text(item)}" for item in overview["structure"])
    lines.extend(["", "### 论证链", ""])
    lines.extend(f"- {rich_text(item)}" for item in overview["argument_chain"])
    lines.append("")

    lines.extend(["## 第二部分  方法、案例、反例与术语", ""])
    labels = {"claim": "观点", "framework": "框架", "principle": "原则", "case": "案例", "counterexample": "反例", "term": "术语"}
    if not data["knowledge_units"]:
        add_callout(lines, "warning", "内容说明", "本交付为 archive 模式，未强行扩写知识单元。")
    for unit in data["knowledge_units"]:
        lines.extend([f"### {labels[unit['type']]}  {rich_text(unit['title'])}", "", rich_text(unit["summary"]), ""])
        trace = "、".join(knowledge_source_times(unit))
        kind = "warning" if unit["fact_status"] in {"uncertain", "editor-inference"} else "success"
        add_callout(lines, kind, f"来源追溯  {trace}", f"“{unit['source_quote']}”\n事实状态：{unit['fact_status']}  |  置信度：{unit['confidence']}")
        if unit.get("applicability"):
            lines.extend([f"- **适用**：{rich_text(unit['applicability'])}", ""])
        boundaries = unit.get("boundaries")
        if boundaries:
            if not isinstance(boundaries, list):
                boundaries = [boundaries]
            lines.extend(f"- **边界**：{rich_text(value)}" for value in boundaries)
            lines.append("")

    lines.extend(["## 第三部分  应用建议、工作流与工具分工", ""])
    rendered = False
    method = data["layered_method"]
    if method.get("layers"):
        rendered = True
        lines.extend(["### 方法或分层模型", ""])
        add_callout(lines, "info", "编辑解读", method.get("intro", "将视频观点整理为可执行方法。"))
        rows = [(x["name"], x["responsibilities"], x["suitable"], x["not_suitable"], x["outputs"]) for x in method["layers"]]
        add_table(lines, ("角色层", "核心职责", "适合", "不适合", "输出"), rows)
    if data["tool_roles"]:
        rendered = True
        lines.extend(["### 工具分工", ""])
        add_table(lines, ("工具 / 角色", "最适合", "不适合", "交付物"), [(x["tool"], x["best_for"], x["not_for"], x["deliverable"]) for x in data["tool_roles"]])
    if data["routing_examples"]:
        rendered = True
        lines.extend(["### 典型路由", ""])
        lines.extend(f"- **{rich_text(x['scenario'])}**：{rich_text(x['route'])}" for x in data["routing_examples"])
        lines.append("")
    if data["workflow_steps"]:
        rendered = True
        lines.extend(["### 可复用工作流", ""])
        lines.extend(f"{index}. {rich_text(item)}" for index, item in enumerate(data["workflow_steps"], 1))
        lines.append("")
    if data["prompt_templates"]:
        rendered = True
        lines.extend(["### 可复用提示词", ""])
        kinds = {"red": "danger", "orange": "warning", "green": "success", "purple": "example", "blue": "info"}
        for item in data["prompt_templates"]:
            add_callout(lines, kinds.get(item.get("color", "purple"), "note"), item["title"], item["body"])
    if data["principles"]:
        rendered = True
        lines.extend(["### 可复用原则", ""])
        for item in data["principles"]:
            lines.extend([f"#### {item['number']}  {rich_text(item['title'])}", "", rich_text(item["body"]), ""])
    if not rendered:
        add_callout(lines, "warning", "未强行扩写", "视频没有提供足够的方法、工具或提示词依据。")

    lines.extend(["## 第四部分  风险、核验与内容边界", ""])
    add_callout(lines, "danger", "事实边界", data["fact_boundary"])
    add_table(lines, ("风险类型", "典型动作 / 信息", "建议控制"), [(x["category"], x["actions"], x["control"]) for x in data["risks"]])
    lines.extend(["### 讲者局限与反对意见", ""])
    lines.extend(f"- {rich_text(item)}" for item in overview["limitations"])
    if data["observability"]:
        lines.extend(["", "### 可观察性", ""])
        lines.extend(f"- {rich_text(item)}" for item in data["observability"])
    lines.append("")

    lines.extend(["## 第五部分  分段总结与行动建议", "", "### 按时间段提炼", ""])
    add_table(lines, ("时间段", "总结与提炼"), [(x["time"], x["summary"]) for x in data["segment_summaries"]])
    lines.extend(["### 行动建议", ""])
    lines.extend(f"{index}. {rich_text(item)}" for index, item in enumerate(data["action_list"], 1))
    lines.append("")

    lines.extend(["## 第六部分  最终结论与信息来源", ""])
    add_callout(lines, "summary", "最终结论", data["final_conclusion"])
    lines.extend([f"- 源视频：`{metadata['source']}`", f"- 整理模式：`{metadata['mode']}`", f"- 内容类型：`{overview['content_type']}`", "- 完整转写见末尾附件 A。", ""])

    lines.extend(["## 附件 A  完整转写文稿（按时间段）", "", "> 以下是对视频全部有效口述的完整整理，只做可追溯的文本校正。", ""])
    for segment in data["transcript_segments"]:
        lines.extend([f"### {segment['time']}  {rich_text(segment['title'])}", ""])
        for paragraph in segment["paragraphs"]:
            lines.extend([rich_text(paragraph), ""])

    output_path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return output_path, cover_asset


def main():
    parser = argparse.ArgumentParser(description="Build an Obsidian Markdown video digest with a final transcript appendix.")
    parser.add_argument("input_json", type=Path)
    parser.add_argument("output_md", type=Path)
    parser.add_argument("--cover-image", required=True, type=Path)
    args = parser.parse_args()
    data = json.loads(args.input_json.read_text(encoding="utf-8"))
    output_path, cover_asset = build_markdown(data, args.output_md, args.cover_image)
    print(json.dumps({"markdown": str(output_path), "cover_asset": str(cover_asset)}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
