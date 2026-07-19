#!/usr/bin/env python3

import argparse
import html
import json
import re
import shutil
from pathlib import Path

from build_video_docx import COLORS, INLINE_PATTERN, resolve_cover_image, validate_input


DEFAULT_TAGS = ("视频提炼", "完整文稿", "知识沉淀")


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
        output.append(text[position:match.start()])
        color = COLORS[match.group(1)]
        output.append(
            f'<span style="color:#{color};font-weight:600">{html.escape(match.group(2))}</span>'
        )
        position = match.end()
    output.append(text[position:])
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
    tags = metadata.get("tags") or DEFAULT_TAGS
    if not isinstance(tags, list) and not isinstance(tags, tuple):
        tags = [tags]

    lines = [
        "---",
        f"title: {yaml_scalar(metadata['title'])}",
        f"date: {yaml_scalar(metadata['date'])}",
        f"duration: {yaml_scalar(metadata['duration'])}",
        f"source_video: {yaml_scalar(metadata['source'])}",
        f"cover: {yaml_scalar(cover_relative)}",
        "tags:",
    ]
    lines.extend(f"  - {yaml_scalar(tag)}" for tag in tags)
    lines.extend(
        [
            "---",
            "",
            f"# {metadata['title']}",
            "",
            f"![视频代表性封面]({cover_relative})",
            "",
        ]
    )
    add_callout(
        lines,
        "abstract",
        "文档范围",
        f"完整保留视频有效口述内容并按时间段整理；后半部分进行方法提炼、工具分工、风险分析和行动总结。时长：{metadata['duration']}。",
    )

    lines.extend(["## 阅读说明与色彩标注", ""])
    add_callout(lines, "warning", "事实边界", data["fact_boundary"])
    color_rows = [
        ("蓝色", "{{blue|判断层、框架与终审}}"),
        ("紫色", "{{purple|执行层、阅读与整理}}"),
        ("绿色", "{{green|Agent、持续运行与状态同步}}"),
        ("红色", "{{red|风险、权限与人工审批}}"),
        ("橙色", "{{orange|成本、限制与待核验事项}}"),
    ]
    add_table(lines, ("标注色", "代表含义"), color_rows)
    lines.extend(["### 首屏关键结论", ""])
    lines.extend(f"- {rich_text(item)}" for item in data["key_takeaways"])
    lines.append("")

    lines.extend(["## 第一部分  完整文稿整理（按时间段）", ""])
    lines.append("> 以下内容是对视频全部有效口述内容的完整整理，不是摘要。")
    lines.append("")
    for segment in data["transcript_segments"]:
        lines.extend([f"### {segment['time']}  {segment['title']}", ""])
        for paragraph in segment["paragraphs"]:
            lines.extend([rich_text(paragraph), ""])

    lines.extend(["## 第二部分  分层调度方法详解（编辑补充）", ""])
    add_callout(lines, "info", "编辑补充", data["layered_method"].get("intro", "将视频观点扩展为可执行方法。"))
    layer_rows = [
        (item["name"], item["responsibilities"], item["suitable"], item["not_suitable"], item["outputs"])
        for item in data["layered_method"]["layers"]
    ]
    add_table(lines, ("角色层", "核心职责", "适合任务", "不适合任务", "输出与控制"), layer_rows)

    lines.extend(["## 第三部分  工具分工与任务路由（编辑补充）", ""])
    tool_rows = [(x["tool"], x["best_for"], x["not_for"], x["deliverable"]) for x in data["tool_roles"]]
    add_table(lines, ("工具 / 角色", "最适合做什么", "不适合做什么", "交付物"), tool_rows)
    lines.extend(["### 典型任务路由", ""])
    for item in data["routing_examples"]:
        lines.extend([f"#### {item['scenario']}", "", rich_text(item["route"]), ""])
    lines.extend(["### 子任务输出契约", "", "- 结论：本子任务发现了什么。", "- 证据：原文、数据或来源位置。", "- 不确定点：缺失、冲突或无法判断的信息。", "- 置信度：高、中、低，并说明原因。", "- 下一步：继续搜索、升级模型或等待人工确认。", ""])

    lines.extend(["## 第四部分  可直接复用的工作流与提示词", "", "### 标准工作流", ""])
    lines.extend(f"{index}. {rich_text(item)}" for index, item in enumerate(data["workflow_steps"], start=1))
    lines.extend(["", "### 可复制提示词", ""])
    callout_kind = {"red": "danger", "orange": "warning", "green": "success", "purple": "example", "blue": "info"}
    for item in data["prompt_templates"]:
        add_callout(lines, callout_kind.get(item.get("color", "blue"), "note"), item["title"], item["body"])

    lines.extend(["## 第五部分  风险、核验与落地边界", "", "### 视频事实与编辑补充必须分开", "", "- 视频事实只按视频口径记录。", "- 工作流、任务路由和风险控制属于编辑补充。", "- 对外发布前核验可能变化的产品、价格、日期和政策。", "", "### 必须设置人工审批的动作", ""])
    risk_rows = [(x["category"], x["actions"], x["control"]) for x in data["risks"]]
    add_table(lines, ("风险类型", "典型动作 / 信息", "建议控制"), risk_rows)
    lines.extend(["### 最低可观察性要求", ""])
    lines.extend(f"- {rich_text(item)}" for item in data["observability"])
    lines.append("")

    lines.extend(["## 第六部分  分段总结与最终提炼", ""])
    add_callout(lines, "summary", "一句话总览", data["final_conclusion"])
    lines.extend(["### 按视频段落提炼", ""])
    summary_rows = [(x["time"], x["summary"]) for x in data["segment_summaries"]]
    add_table(lines, ("时间段", "总结与提炼"), summary_rows)
    lines.extend(["### 最值得带走的原则", ""])
    for item in data["principles"]:
        lines.extend([f"#### {item['number']}  {rich_text(item['title'])}", "", rich_text(item["body"]), ""])
    lines.extend(["### 最终行动清单", ""])
    lines.extend(f"{index}. {rich_text(item)}" for index, item in enumerate(data["action_list"], start=1))
    lines.extend(["", "### 最终结论", "", rich_text(data["final_conclusion"]), "", "---", "", f"来源视频：`{metadata['source']}`", ""])

    output_path.write_text("\n".join(lines), encoding="utf-8")
    return output_path, cover_asset


def main():
    parser = argparse.ArgumentParser(description="Build an Obsidian Markdown article from structured video notes.")
    parser.add_argument("input_json", type=Path)
    parser.add_argument("output_md", type=Path)
    parser.add_argument("--cover-image", required=True, type=Path)
    args = parser.parse_args()
    data = json.loads(args.input_json.read_text(encoding="utf-8"))
    output_path, cover_asset = build_markdown(data, args.output_md, args.cover_image)
    print(json.dumps({"markdown": str(output_path), "cover_asset": str(cover_asset)}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
