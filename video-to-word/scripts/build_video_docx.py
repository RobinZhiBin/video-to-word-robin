#!/usr/bin/env python3

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


COLORS = {
    "navy": "142640",
    "dark_blue": "205887",
    "blue": "2D77B9",
    "purple": "7454AD",
    "green": "2F8B65",
    "orange": "D36B08",
    "red": "B82424",
    "gray": "718096",
    "text": "24344D",
    "border": "C8D7E8",
    "light_blue": "EAF2FA",
    "light_purple": "F1EEF9",
    "light_green": "EAF5F0",
    "light_orange": "FFF4E5",
    "light_red": "FCEDED",
    "light_gray": "F3F5F7",
    "white": "FFFFFF",
}

BODY_FONT = "PingFang SC"
HEADING_FONT = "PingFang SC"
INLINE_PATTERN = re.compile(r"\{\{(blue|purple|green|orange|red|gray)\|(.+?)\}\}")

REQUIRED_LISTS = (
    "key_takeaways",
    "transcript_segments",
    "tool_roles",
    "routing_examples",
    "workflow_steps",
    "prompt_templates",
    "risks",
    "observability",
    "segment_summaries",
    "principles",
    "action_list",
)


def validate_input(data):
    if not isinstance(data, dict):
        raise ValueError("input must be a JSON object")
    metadata = data.get("metadata")
    if not isinstance(metadata, dict):
        raise ValueError("metadata must be an object")
    for field in ("title", "source", "duration", "date"):
        if not metadata.get(field):
            raise ValueError(f"metadata.{field} is required")
    if not data.get("fact_boundary"):
        raise ValueError("fact_boundary is required")
    for field in REQUIRED_LISTS:
        if not isinstance(data.get(field), list) or not data[field]:
            raise ValueError(f"{field} must be a non-empty list")
    layered_method = data.get("layered_method")
    if not isinstance(layered_method, dict) or not layered_method.get("layers"):
        raise ValueError("layered_method.layers must be a non-empty list")
    if not data.get("final_conclusion"):
        raise ValueError("final_conclusion is required")
    for index, segment in enumerate(data["transcript_segments"], start=1):
        if not segment.get("time") or not segment.get("title") or not segment.get("paragraphs"):
            raise ValueError(f"transcript_segments[{index}] requires time, title and paragraphs")
    return data


def _rgb(name):
    return RGBColor.from_string(COLORS.get(name, name))


def set_run_font(run, size=10.5, color="text", bold=False, italic=False, font_name=BODY_FONT):
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font_name)
    return run


def add_rich_text(paragraph, text, size=10.5, default_color="text", bold=False):
    value = str(text)
    position = 0
    for match in INLINE_PATTERN.finditer(value):
        if match.start() > position:
            set_run_font(paragraph.add_run(value[position:match.start()]), size=size, color=default_color, bold=bold)
        set_run_font(paragraph.add_run(match.group(2)), size=size, color=match.group(1), bold=True)
        position = match.end()
    if position < len(value):
        set_run_font(paragraph.add_run(value[position:]), size=size, color=default_color, bold=bold)
    return paragraph


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:fill"), COLORS.get(fill, fill))


def set_cell_margins(cell, top=100, start=120, bottom=100, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_cell_border(cell, **edges):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge_name, edge_data in edges.items():
        tag = f"w:{edge_name}"
        edge = borders.find(qn(tag))
        if edge is None:
            edge = OxmlElement(tag)
            borders.append(edge)
        for key, value in edge_data.items():
            edge.set(qn(f"w:{key}"), str(value))


def set_cell_width(cell, inches):
    tc_pr = cell._tc.get_or_add_tcPr()
    width = tc_pr.find(qn("w:tcW"))
    if width is None:
        width = OxmlElement("w:tcW")
        tc_pr.append(width)
    width.set(qn("w:w"), str(int(inches * 1440)))
    width.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    layout = table._tbl.tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        table._tbl.tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            set_cell_width(cell, widths[index])


def prevent_row_split(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def repeat_table_header(row):
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    row._tr.get_or_add_trPr().append(repeat)


def add_page_field(paragraph):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instr, separate, text, end])
    set_run_font(run, size=9, color="gray")


def create_numbering(doc):
    numbering = doc.part.numbering_part.element
    abstract_ids = [int(x.get(qn("w:abstractNumId"))) for x in numbering.findall(qn("w:abstractNum"))]
    num_ids = [int(x.get(qn("w:numId"))) for x in numbering.findall(qn("w:num"))]
    abstract_id = max(abstract_ids, default=0) + 1
    num_id = max(num_ids, default=0) + 1
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    start = OxmlElement("w:start")
    start.set(qn("w:val"), "1")
    num_fmt = OxmlElement("w:numFmt")
    num_fmt.set(qn("w:val"), "decimal")
    lvl_text = OxmlElement("w:lvlText")
    lvl_text.set(qn("w:val"), "%1.")
    suffix = OxmlElement("w:suff")
    suffix.set(qn("w:val"), "space")
    p_pr = OxmlElement("w:pPr")
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "num")
    tab.set(qn("w:pos"), "420")
    tabs.append(tab)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "420")
    ind.set(qn("w:hanging"), "260")
    p_pr.extend([tabs, ind])
    level.extend([start, num_fmt, lvl_text, suffix, p_pr])
    abstract.append(level)
    numbering.append(abstract)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    numbering.append(num)
    return num_id


def add_number(doc, text, num_id):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(5)
    num_pr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    num_ref = OxmlElement("w:numId")
    num_ref.set(qn("w:val"), str(num_id))
    num_pr.extend([ilvl, num_ref])
    paragraph._p.get_or_add_pPr().append(num_pr)
    add_rich_text(paragraph, text)
    return paragraph


def add_bullet(doc, text, color="text"):
    paragraph = doc.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.space_after = Pt(4)
    add_rich_text(paragraph, text, default_color=color)
    return paragraph


def add_heading(doc, text, level=1, page_break_before=False):
    paragraph = doc.add_paragraph(style=f"Heading {level}")
    paragraph.paragraph_format.page_break_before = page_break_before
    add_rich_text(paragraph, text, size={1: 19, 2: 14, 3: 11.5}[level], default_color="blue", bold=True)
    return paragraph


def add_callout(doc, title, body, accent="blue", fill=None, add_spacer=True):
    fill = fill or f"light_{accent}"
    table = doc.add_table(rows=1, cols=1)
    set_table_geometry(table, [6.5])
    prevent_row_split(table.rows[0])
    cell = table.cell(0, 0)
    shade_cell(cell, fill)
    set_cell_margins(cell, top=140, start=180, bottom=140, end=180)
    set_cell_border(
        cell,
        left={"val": "single", "sz": 22, "space": 0, "color": COLORS[accent]},
        top={"val": "single", "sz": 4, "space": 0, "color": COLORS["border"]},
        bottom={"val": "single", "sz": 4, "space": 0, "color": COLORS["border"]},
        right={"val": "single", "sz": 4, "space": 0, "color": COLORS["border"]},
    )
    title_p = cell.paragraphs[0]
    title_p.paragraph_format.space_after = Pt(4)
    set_run_font(title_p.add_run(title), size=11, color=accent, bold=True, font_name=HEADING_FONT)
    body_p = cell.add_paragraph()
    body_p.paragraph_format.space_after = Pt(0)
    body_p.paragraph_format.line_spacing = 1.25
    add_rich_text(body_p, body)
    if add_spacer:
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_standard_table(doc, headers, rows, widths, header_fill="light_blue"):
    table = doc.add_table(rows=1, cols=len(headers))
    set_table_geometry(table, widths)
    header = table.rows[0]
    repeat_table_header(header)
    prevent_row_split(header)
    for index, value in enumerate(headers):
        cell = header.cells[index]
        shade_cell(cell, header_fill)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_margins(cell)
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(paragraph.add_run(str(value)), size=9.5, color="dark_blue", bold=True, font_name=HEADING_FONT)
    for row_index, values in enumerate(rows):
        row = table.add_row()
        prevent_row_split(row)
        for index, value in enumerate(values):
            cell = row.cells[index]
            shade_cell(cell, "white" if row_index % 2 == 0 else "light_gray")
            set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            add_rich_text(paragraph, str(value), size=9.2)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def configure_document(doc, date_text):
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.62)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = _rgb("text")
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), BODY_FONT)
    normal.paragraph_format.line_spacing = 1.35
    normal.paragraph_format.space_after = Pt(6)
    for level, size in ((1, 19), (2, 14), (3, 11.5)):
        style = styles[f"Heading {level}"]
        style.font.name = HEADING_FONT
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = _rgb("blue")
        style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), HEADING_FONT)
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.space_before = Pt(12 if level == 1 else 8)
        style.paragraph_format.space_after = Pt(8 if level == 1 else 6)
    for current in doc.sections:
        header = current.header.paragraphs[0]
        set_run_font(header.add_run("VIDEO TRANSCRIPT  /  AI 内容提炼与知识沉淀"), size=8.5, color="gray")
        footer = current.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        set_run_font(footer.add_run(f"{date_text}   ·   "), size=9, color="gray")
        add_page_field(footer)


def resolve_cover_image(cover_image_path):
    if cover_image_path is None:
        raise ValueError("cover_image_path is required")
    cover_image_path = Path(cover_image_path).expanduser().resolve()
    if not cover_image_path.is_file():
        raise ValueError(f"cover image not found: {cover_image_path}")
    return cover_image_path


def add_cover(doc, data, cover_image_path):
    metadata = data["metadata"]
    kicker = doc.add_paragraph()
    kicker.paragraph_format.space_before = Pt(18)
    kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(kicker.add_run("VIDEO TRANSCRIPT & WORKFLOW GUIDE"), size=12, color="orange", font_name=HEADING_FONT)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(10)
    set_run_font(title.add_run(metadata["title"]), size=25, color="navy", bold=True, font_name=HEADING_FONT)
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_before = Pt(8)
    set_run_font(subtitle.add_run(metadata.get("subtitle", "完整文稿、分段提炼与方法详解")), size=13, color="dark_blue", bold=True, font_name=HEADING_FONT)
    cover = doc.add_paragraph()
    cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cover.paragraph_format.space_before = Pt(8)
    cover.paragraph_format.space_after = Pt(3)
    picture = cover.add_run().add_picture(str(cover_image_path), width=Inches(6.45))
    picture._inline.docPr.set("title", "视频代表性封面截图")
    picture._inline.docPr.set("descr", f"源视频《{metadata['title']}》代表性画面")
    caption = doc.add_paragraph()
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_after = Pt(5)
    set_run_font(caption.add_run("源视频代表性画面"), size=8.5, color="gray")
    audience = metadata.get("audience", "需要快速理解并复用视频内容的读者")
    add_callout(
        doc,
        "文档范围",
        f"完整保留视频有效口述内容并按时间段整理；文档后半部分进行方法提炼、工具分工、风险分析和行动总结。适用读者：{audience}。",
        accent="blue",
        fill="light_blue",
    )
    source = doc.add_paragraph()
    source.alignment = WD_ALIGN_PARAGRAPH.CENTER
    source.paragraph_format.space_before = Pt(6)
    set_run_font(source.add_run(f"来源：{metadata['source']}  |  时长：{metadata['duration']}  |  整理日期：{metadata['date']}"), size=9.5, color="gray")


def add_reading_guide(doc, data):
    add_heading(doc, "阅读说明与色彩标注", 1, page_break_before=True)
    add_callout(doc, "事实边界", data["fact_boundary"], accent="red", fill="light_red")
    rows = [
        ("蓝色", "强模型 / 判断层", "框架、拆解、复杂推理、风险判断、最终审阅"),
        ("紫色", "工作模型 / 执行层", "阅读、搜索、提取、摘要、改写、分类与并行处理"),
        ("绿色", "云端 Agent / 运行层", "长任务、跨设备、定时执行、进度跟踪与状态同步"),
        ("红色", "风险与人工控制", "授权、审批、发送、删除、付款和对外承诺"),
        ("橙色", "成本与核验提示", "Token、价格、时间、证据缺口和待核验事项"),
    ]
    add_standard_table(doc, ("标注色", "代表含义", "阅读时重点关注"), rows, (1.0, 1.9, 3.6))
    add_heading(doc, "首屏关键结论", 2)
    for item in data["key_takeaways"]:
        add_bullet(doc, item)


def add_transcript(doc, data):
    add_heading(doc, "第一部分  完整文稿整理（按时间段）", 1)
    intro = doc.add_paragraph()
    add_rich_text(intro, "以下内容不是摘要，而是对视频全部有效口述内容的完整整理。仅修正断句、标点、明显同音错词和术语；不把宣传性数据改写为已核验事实。", default_color="gray")
    for segment in data["transcript_segments"]:
        add_heading(doc, f"{segment['time']}  {segment['title']}", 2)
        for value in segment["paragraphs"]:
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.line_spacing = 1.42
            paragraph.paragraph_format.space_after = Pt(8)
            add_rich_text(paragraph, value)


def add_layered_method(doc, data):
    add_heading(doc, "第二部分  分层调度方法详解（编辑补充）", 1)
    method = data["layered_method"]
    add_callout(doc, "编辑补充", method.get("intro", "将视频观点扩展为可直接执行的分层方法。"), accent="purple", fill="light_purple")
    add_heading(doc, "2.1  五角色调度模型", 2)
    rows = []
    for layer in method["layers"]:
        rows.append((f"{{{{{layer.get('color', 'blue')}|{layer['name']}}}}}", layer["responsibilities"], layer["suitable"], layer["not_suitable"], layer["outputs"]))
    add_standard_table(doc, ("角色层", "核心职责", "适合任务", "不适合任务", "输出与控制"), rows, (1.15, 1.35, 1.3, 1.3, 1.4))
    add_heading(doc, "2.2  调度判断顺序", 2)
    for item in (
        "先看风险：资金、法律、隐私、权限或对外发送必须保留人工审批。",
        "再看判断难度：需要跨来源权衡、识别冲突或不可逆决策时交给强模型。",
        "再看数据量：大量网页、PDF、邮件或表格拆给工作模型并行处理。",
        "再看确定性：可以用规则、脚本、SQL 或公式完成时优先使用工具层。",
        "最后看持续时间：需要跨小时、跨设备或定时执行时交给云端 Agent，但保留审批点。",
    ):
        add_bullet(doc, item)


def add_tool_roles(doc, data):
    add_heading(doc, "第三部分  工具分工与任务路由（编辑补充）", 1)
    rows = [(x["tool"], x["best_for"], x["not_for"], x["deliverable"]) for x in data["tool_roles"]]
    add_standard_table(doc, ("工具 / 角色", "最适合做什么", "不适合做什么", "交付物"), rows, (1.25, 2.05, 1.65, 1.55), header_fill="light_green")
    add_heading(doc, "3.2  典型任务路由", 2)
    for item in data["routing_examples"]:
        add_heading(doc, item["scenario"], 3)
        paragraph = doc.add_paragraph()
        add_rich_text(paragraph, item["route"])
    add_heading(doc, "3.3  子任务输出契约", 2)
    for item in (
        "结论：本子任务发现了什么。",
        "证据：原文、数据或来源位置是什么。",
        "不确定点：哪些信息缺失、冲突或无法判断。",
        "置信度：高、中、低，并说明原因。",
        "下一步：继续搜索、升级到强模型，还是等待人工确认。",
    ):
        add_bullet(doc, item)


def add_workflow(doc, data):
    add_heading(doc, "第四部分  可直接复用的工作流与提示词", 1)
    add_heading(doc, "4.1  标准工作流", 2)
    num_id = create_numbering(doc)
    for item in data["workflow_steps"]:
        add_number(doc, item, num_id)
    add_heading(doc, "4.2  可复制提示词", 2)
    for item in data["prompt_templates"]:
        color = item.get("color", "blue")
        add_callout(doc, item["title"], item["body"], accent=color, fill=f"light_{color}")


def add_risks(doc, data):
    add_heading(doc, "第五部分  风险、核验与落地边界", 1)
    add_heading(doc, "5.1  视频事实与编辑补充必须分开", 2)
    for item in (
        "视频事实：产品名称、价格、日期、功能变化和原作者观点，只按视频口径记录。",
        "编辑补充：分层模型、任务路由、输出契约、成本控制和提示词模板，必须明确标注。",
        "对外发布前：回到官方页面或产品实际状态核验可能变化的信息。",
    ):
        add_bullet(doc, item)
    add_heading(doc, "5.2  必须设置人工审批的动作", 2)
    rows = [(x["category"], x["actions"], x["control"]) for x in data["risks"]]
    add_standard_table(doc, ("风险类型", "典型动作 / 信息", "建议控制"), rows, (1.25, 2.25, 3.0), header_fill="light_red")
    add_heading(doc, "5.3  最低可观察性要求", 2)
    for item in data["observability"]:
        add_bullet(doc, item)


def add_final_summary(doc, data):
    add_heading(doc, "第六部分  分段总结与最终提炼", 1)
    add_callout(doc, "一句话总览", data["final_conclusion"], accent="blue", fill="light_blue")
    add_heading(doc, "6.1  按视频段落提炼", 2)
    rows = [(x["time"], x["summary"]) for x in data["segment_summaries"]]
    add_standard_table(doc, ("时间段", "总结与提炼"), rows, (1.35, 5.15))
    add_heading(doc, "6.2  最值得带走的原则", 2)
    for item in data["principles"]:
        color = item.get("color", "blue")
        add_callout(doc, f"{item['number']}  {item['title']}", item["body"], accent=color, fill=f"light_{color}")
    add_heading(doc, "6.3  最终行动清单", 2)
    num_id = create_numbering(doc)
    for item in data["action_list"]:
        add_number(doc, item, num_id)
    add_callout(doc, "最终结论", data["final_conclusion"], accent="orange", fill="light_orange", add_spacer=False)


def build_document(data, output_path, cover_image_path):
    data = validate_input(data)
    cover_image_path = resolve_cover_image(cover_image_path)
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    configure_document(doc, data["metadata"]["date"])
    add_cover(doc, data, cover_image_path)
    add_reading_guide(doc, data)
    add_transcript(doc, data)
    add_layered_method(doc, data)
    add_tool_roles(doc, data)
    add_workflow(doc, data)
    add_risks(doc, data)
    add_final_summary(doc, data)
    doc.core_properties.title = data["metadata"]["title"]
    doc.core_properties.subject = "完整视频文稿、内容提炼与工作流总结"
    doc.core_properties.author = "Codex / video-to-word"
    doc.save(output_path)
    return output_path


def main():
    parser = argparse.ArgumentParser(description="Build a color-coded, editable Word document with one representative video-frame cover.")
    parser.add_argument("input_json", type=Path)
    parser.add_argument("output_docx", type=Path)
    parser.add_argument("--cover-image", required=True, type=Path)
    args = parser.parse_args()
    data = json.loads(args.input_json.read_text(encoding="utf-8"))
    print(build_document(data, args.output_docx, args.cover_image))


if __name__ == "__main__":
    main()
