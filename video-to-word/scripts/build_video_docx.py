#!/usr/bin/env python3

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image as DocxImage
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

MODES = {"digest", "archive", "capability"}
KNOWLEDGE_TYPES = {"claim", "framework", "principle", "case", "counterexample", "term"}
FACT_STATUSES = {"video-stated", "editor-inference", "externally-verified", "uncertain"}
CONFIDENCE_LEVELS = {"high", "medium", "low"}
REQUIRED_LISTS = ("key_takeaways", "transcript_segments", "risks", "segment_summaries", "action_list")
OPTIONAL_LISTS = (
    "knowledge_units",
    "tool_roles",
    "routing_examples",
    "workflow_steps",
    "prompt_templates",
    "observability",
    "principles",
)


def _timestamp_seconds(value):
    parts = str(value).strip().split(":")
    if len(parts) not in (2, 3) or not all(part.isdigit() for part in parts):
        raise ValueError(f"invalid timestamp: {value}")
    numbers = [int(part) for part in parts]
    if numbers[-1] >= 60 or (len(numbers) == 3 and numbers[-2] >= 60):
        raise ValueError(f"invalid timestamp: {value}")
    if len(numbers) == 2:
        return numbers[0] * 60 + numbers[1]
    return numbers[0] * 3600 + numbers[1] * 60 + numbers[2]


def _time_range(value):
    parts = re.split(r"\s*-\s*", str(value).strip(), maxsplit=1)
    if len(parts) != 2:
        raise ValueError(f"invalid time range: {value}")
    start, end = (_timestamp_seconds(part) for part in parts)
    if end <= start:
        raise ValueError(f"time range must end after it starts: {value}")
    return start, end


def knowledge_source_times(unit):
    values = unit.get("source_times")
    if values is None and unit.get("source_time"):
        values = [unit["source_time"]]
    return values


def validate_input(data):
    if not isinstance(data, dict):
        raise ValueError("input must be a JSON object")
    metadata = data.get("metadata")
    if not isinstance(metadata, dict):
        raise ValueError("metadata must be an object")
    for field in ("title", "source", "duration", "date"):
        if not metadata.get(field):
            raise ValueError(f"metadata.{field} is required")
    mode = metadata.setdefault("mode", "digest")
    if mode not in MODES:
        raise ValueError(f"metadata.mode must be one of {sorted(MODES)}")
    if not data.get("fact_boundary"):
        raise ValueError("fact_boundary is required")
    for field in REQUIRED_LISTS:
        if not isinstance(data.get(field), list) or not data[field]:
            raise ValueError(f"{field} must be a non-empty list")
    if not 3 <= len(data["key_takeaways"]) <= 5:
        raise ValueError("key_takeaways must contain 3 to 5 items")
    for field in OPTIONAL_LISTS:
        if field not in data:
            data[field] = []
        elif not isinstance(data[field], list):
            raise ValueError(f"{field} must be a list")
    layered_method = data.setdefault("layered_method", {"intro": "", "layers": []})
    if not isinstance(layered_method, dict) or not isinstance(layered_method.get("layers", []), list):
        raise ValueError("layered_method.layers must be a list")
    if not data.get("final_conclusion"):
        raise ValueError("final_conclusion is required")

    overview = data.get("semantic_overview")
    if not isinstance(overview, dict):
        raise ValueError("semantic_overview must be an object")
    for field in ("content_type", "core_question", "one_sentence_thesis"):
        if not overview.get(field):
            raise ValueError(f"semantic_overview.{field} is required")
    for field in ("structure", "argument_chain", "limitations"):
        if not isinstance(overview.get(field), list) or not overview[field]:
            raise ValueError(f"semantic_overview.{field} must be a non-empty list")
    if len(overview["structure"]) > 7:
        raise ValueError("semantic_overview.structure must contain at most 7 items")

    transcript_times = []
    previous_end = -1
    for index, segment in enumerate(data["transcript_segments"], start=1):
        if not segment.get("time") or not segment.get("title") or not segment.get("paragraphs"):
            raise ValueError(f"transcript_segments[{index}] requires time, title and paragraphs")
        if not isinstance(segment["paragraphs"], list) or not all(str(value).strip() for value in segment["paragraphs"]):
            raise ValueError(f"transcript_segments[{index}].paragraphs must contain text")
        start, end = _time_range(segment["time"])
        if start < previous_end:
            raise ValueError("transcript_segments time ranges must be monotonic and non-overlapping")
        previous_end = end
        transcript_times.append(segment["time"])
    if len(transcript_times) != len(set(transcript_times)):
        raise ValueError("transcript_segments time ranges must be unique")

    summary_times = []
    for index, item in enumerate(data["segment_summaries"], start=1):
        if not isinstance(item, dict) or not item.get("time") or not item.get("summary"):
            raise ValueError(f"segment_summaries[{index}] requires time and summary")
        summary_times.append(item["time"])
    if summary_times != transcript_times:
        raise ValueError("segment_summaries must match transcript_segments time ranges in order")

    units = data["knowledge_units"]
    if mode in {"digest", "capability"} and not units:
        raise ValueError(f"knowledge_units must be non-empty in {mode} mode")
    known_ids = set()
    for index, unit in enumerate(units, start=1):
        if not isinstance(unit, dict):
            raise ValueError(f"knowledge_units[{index}] must be an object")
        for field in ("id", "type", "title", "summary", "source_quote", "fact_status", "confidence"):
            if not unit.get(field):
                raise ValueError(f"knowledge_units[{index}].{field} is required")
        if unit["id"] in known_ids:
            raise ValueError(f"knowledge_units id must be unique: {unit['id']}")
        known_ids.add(unit["id"])
        if unit["type"] not in KNOWLEDGE_TYPES:
            raise ValueError(f"knowledge_units[{index}].type must be one of {sorted(KNOWLEDGE_TYPES)}")
        if unit["fact_status"] not in FACT_STATUSES:
            raise ValueError(f"knowledge_units[{index}].fact_status must be one of {sorted(FACT_STATUSES)}")
        if unit["confidence"] not in CONFIDENCE_LEVELS:
            raise ValueError(f"knowledge_units[{index}].confidence must be one of {sorted(CONFIDENCE_LEVELS)}")
        source_times = knowledge_source_times(unit)
        if not isinstance(source_times, list) or not source_times:
            raise ValueError(f"knowledge_units[{index}].source_times must be a non-empty list")
        unknown_times = [value for value in source_times if value not in transcript_times]
        if unknown_times:
            raise ValueError(f"knowledge_units[{index}] references unknown source_times: {unknown_times}")
        if unit["type"] in {"framework", "principle"} and not unit.get("boundaries"):
            raise ValueError(f"knowledge_units[{index}].boundaries is required for method units")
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
        set_run_font(header.add_run("VIDEO KNOWLEDGE  /  内容提炼与完整转写"), size=8.5, color="gray")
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


def cover_size(cover_image_path, max_width=6.45, max_height=4.6):
    image = DocxImage.from_file(str(cover_image_path))
    ratio = image.px_width / image.px_height
    width = max_width
    height = width / ratio
    if height > max_height:
        height = max_height
        width = height * ratio
    return Inches(width), Inches(height)


def add_cover(doc, data, cover_image_path):
    metadata = data["metadata"]
    kicker = doc.add_paragraph()
    kicker.paragraph_format.space_before = Pt(18)
    kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(kicker.add_run("VIDEO KNOWLEDGE DIGEST  /  SOURCE APPENDIX"), size=12, color="orange", font_name=HEADING_FONT)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(10)
    set_run_font(title.add_run(metadata["title"]), size=25, color="navy", bold=True, font_name=HEADING_FONT)
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_before = Pt(8)
    set_run_font(subtitle.add_run(metadata.get("subtitle", "五分钟内容提炼·完整转写附件")), size=13, color="dark_blue", bold=True, font_name=HEADING_FONT)
    cover = doc.add_paragraph()
    cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cover.paragraph_format.space_before = Pt(8)
    cover.paragraph_format.space_after = Pt(3)
    width, height = cover_size(cover_image_path)
    picture = cover.add_run().add_picture(str(cover_image_path), width=width, height=height)
    picture._inline.docPr.set("title", "视频代表性封面截图")
    picture._inline.docPr.set("descr", f"源视频《{metadata['title']}》代表性画面")
    caption = doc.add_paragraph()
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_after = Pt(5)
    set_run_font(caption.add_run("源视频代表性画面"), size=8.5, color="gray")
    audience = metadata.get("audience", "需要快速理解并复用视频内容的读者")
    source = doc.add_paragraph()
    source.alignment = WD_ALIGN_PARAGRAPH.CENTER
    source.paragraph_format.space_before = Pt(6)
    set_run_font(source.add_run(f"来源：{metadata['source']}  |  时长：{metadata['duration']}  |  整理日期：{metadata['date']}\n适用读者：{audience}"), size=9.5, color="gray")


def add_reading_guide(doc, data):
    add_heading(doc, "阅读说明与色彩标注", 1, page_break_before=True)
    add_callout(doc, "文档范围", "正文优先呈现五分钟可扫读的结论、证据和行动；全部有效口述放在文档最后的附件 A。", accent="blue", fill="light_blue")
    add_callout(doc, "事实边界", data["fact_boundary"], accent="red", fill="light_red")
    rows = [
        ("蓝色", "核心判断", "主旨、关键观点、框架和最终结论"),
        ("紫色", "方法与解读", "可执行方法、推理、工作流和编辑解读"),
        ("绿色", "行动与实践", "可复用行动、已验证实践和正向结果"),
        ("红色", "风险与反例", "失败模式、权限、人工责任和不适用边界"),
        ("橙色", "数字与证据缺口", "成本、价格、时间、限制和待核验事项"),
    ]
    add_standard_table(doc, ("标注色", "代表含义", "阅读时重点关注"), rows, (1.0, 1.9, 3.6))
    add_heading(doc, "首屏关键结论", 2)
    for item in data["key_takeaways"]:
        add_bullet(doc, item)


def add_transcript_appendix(doc, data):
    add_heading(doc, "附件 A  完整转写文稿（按时间段）", 1, page_break_before=True)
    intro = doc.add_paragraph()
    add_rich_text(intro, "以下是对视频全部有效口述的完整整理，仅修正断句、标点、明显同音错词和可确认术语；不把宣传性数据改写为已核验事实。", default_color="gray")
    for segment in data["transcript_segments"]:
        add_heading(doc, f"{segment['time']}  {segment['title']}", 2)
        for value in segment["paragraphs"]:
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.line_spacing = 1.42
            paragraph.paragraph_format.space_after = Pt(8)
            add_rich_text(paragraph, value)


def add_semantic_overview(doc, data):
    add_heading(doc, "第一部分  核心观点与内容骨架", 1)
    overview = data["semantic_overview"]
    add_callout(doc, "一句话主旨", overview["one_sentence_thesis"], accent="blue", fill="light_blue")
    add_heading(doc, "1.1  核心问题", 2)
    add_bullet(doc, overview["core_question"])
    add_heading(doc, "1.2  内容骨架", 2)
    for item in overview["structure"]:
        add_bullet(doc, item)
    add_heading(doc, "1.3  论证链", 2)
    for item in overview["argument_chain"]:
        add_bullet(doc, item)


def add_knowledge_units(doc, data):
    add_heading(doc, "第二部分  方法、案例、反例与术语", 1)
    labels = {
        "claim": "观点", "framework": "框架", "principle": "原则",
        "case": "案例", "counterexample": "反例", "term": "术语",
    }
    if not data["knowledge_units"]:
        add_callout(doc, "内容说明", "本交付为 archive 模式，未强行扩写知识单元。", accent="orange", fill="light_orange")
        return
    for unit in data["knowledge_units"]:
        add_heading(doc, f"{labels[unit['type']]}  {unit['title']}", 2)
        paragraph = doc.add_paragraph()
        add_rich_text(paragraph, unit["summary"])
        trace = "、".join(knowledge_source_times(unit))
        add_callout(
            doc,
            f"来源追溯  {trace}",
            f"“{unit['source_quote']}”\n事实状态：{unit['fact_status']}  |  置信度：{unit['confidence']}",
            accent="orange" if unit["fact_status"] in {"uncertain", "editor-inference"} else "green",
        )
        if unit.get("applicability"):
            add_bullet(doc, f"适用：{unit['applicability']}", color="purple")
        if unit.get("boundaries"):
            boundaries = unit["boundaries"] if isinstance(unit["boundaries"], list) else [unit["boundaries"]]
            for value in boundaries:
                add_bullet(doc, f"边界：{value}", color="red")


def add_applications(doc, data):
    add_heading(doc, "第三部分  应用建议、工作流与工具分工", 1)
    rendered = False
    method = data["layered_method"]
    if method.get("layers"):
        rendered = True
        add_heading(doc, "3.1  方法或分层模型", 2)
        add_callout(doc, "编辑解读", method.get("intro", "将视频观点整理为可执行方法。"), accent="purple", fill="light_purple")
        rows = [
            (layer["name"], layer["responsibilities"], layer["suitable"], layer["not_suitable"], layer["outputs"])
            for layer in method["layers"]
        ]
        add_standard_table(doc, ("角色层", "核心职责", "适合任务", "不适合任务", "输出与控制"), rows, (1.15, 1.35, 1.3, 1.3, 1.4))
    if data["tool_roles"]:
        rendered = True
        add_heading(doc, "3.2  工具分工", 2)
        rows = [(x["tool"], x["best_for"], x["not_for"], x["deliverable"]) for x in data["tool_roles"]]
        add_standard_table(doc, ("工具 / 角色", "最适合", "不适合", "交付物"), rows, (1.25, 2.05, 1.65, 1.55), header_fill="light_green")
    if data["routing_examples"]:
        rendered = True
        add_heading(doc, "3.3  典型路由", 2)
        for item in data["routing_examples"]:
            add_bullet(doc, f"{item['scenario']}：{item['route']}")
    if data["workflow_steps"]:
        rendered = True
        add_heading(doc, "3.4  可复用工作流", 2)
        num_id = create_numbering(doc)
        for item in data["workflow_steps"]:
            add_number(doc, item, num_id)
    if data["prompt_templates"]:
        rendered = True
        add_heading(doc, "3.5  可复用提示词", 2)
        for item in data["prompt_templates"]:
            color = item.get("color", "purple")
            add_callout(doc, item["title"], item["body"], accent=color, fill=f"light_{color}")
    if data["principles"]:
        rendered = True
        add_heading(doc, "3.6  可复用原则", 2)
        for item in data["principles"]:
            color = item.get("color", "blue")
            add_callout(doc, f"{item['number']}  {item['title']}", item["body"], accent=color, fill=f"light_{color}")
    if not rendered:
        add_callout(doc, "未强行扩写", "视频没有提供足够的方法、工具或提示词依据，本节不增加无来源的编辑补充。", accent="orange", fill="light_orange")
def add_risks(doc, data):
    add_heading(doc, "第四部分  风险、核验与内容边界", 1)
    add_heading(doc, "4.1  事实边界", 2)
    add_callout(doc, "事实边界", data["fact_boundary"], accent="red", fill="light_red")
    for item in (
        "视频事实：产品名称、价格、日期、功能变化和原作者观点，只按视频口径记录。",
        "编辑解读：必须标记为 editor-inference，不与视频原话混写。",
        "对外发布前：回到官方页面或产品实际状态核验可能变化的信息。",
    ):
        add_bullet(doc, item)
    add_heading(doc, "4.2  风险与控制", 2)
    rows = [(x["category"], x["actions"], x["control"]) for x in data["risks"]]
    add_standard_table(doc, ("风险类型", "典型动作 / 信息", "建议控制"), rows, (1.25, 2.25, 3.0), header_fill="light_red")
    add_heading(doc, "4.3  讲者局限与反对意见", 2)
    for item in data["semantic_overview"]["limitations"]:
        add_bullet(doc, item, color="red")
    if data["observability"]:
        add_heading(doc, "4.4  可观察性", 2)
        for item in data["observability"]:
            add_bullet(doc, item)


def add_final_summary(doc, data):
    add_heading(doc, "第五部分  分段总结与行动建议", 1)
    add_heading(doc, "5.1  按时间段提炼", 2)
    rows = [(x["time"], x["summary"]) for x in data["segment_summaries"]]
    add_standard_table(doc, ("时间段", "总结与提炼"), rows, (1.35, 5.15))
    add_heading(doc, "5.2  行动建议", 2)
    num_id = create_numbering(doc)
    for item in data["action_list"]:
        add_number(doc, item, num_id)


def add_sources_and_conclusion(doc, data):
    metadata = data["metadata"]
    add_heading(doc, "第六部分  最终结论与信息来源", 1)
    add_callout(doc, "最终结论", data["final_conclusion"], accent="orange", fill="light_orange", add_spacer=False)
    add_heading(doc, "6.1  信息来源", 2)
    add_bullet(doc, f"源视频：{metadata['source']}", color="gray")
    add_bullet(doc, f"整理模式：{metadata['mode']}  |  内容类型：{data['semantic_overview']['content_type']}", color="gray")
    add_bullet(doc, "本文正文为内容提炼，完整转写见末尾附件 A。", color="gray")


def build_document(data, output_path, cover_image_path):
    data = validate_input(data)
    cover_image_path = resolve_cover_image(cover_image_path)
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    configure_document(doc, data["metadata"]["date"])
    add_cover(doc, data, cover_image_path)
    add_reading_guide(doc, data)
    add_semantic_overview(doc, data)
    add_knowledge_units(doc, data)
    add_applications(doc, data)
    add_risks(doc, data)
    add_final_summary(doc, data)
    add_sources_and_conclusion(doc, data)
    add_transcript_appendix(doc, data)
    doc.core_properties.title = data["metadata"]["title"]
    doc.core_properties.subject = "视频知识提炼与完整转写附件"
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
