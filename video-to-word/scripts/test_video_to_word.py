#!/usr/bin/env python3
import base64
import json
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from build_video_docx import build_document, validate_input  # noqa: E402
from build_video_markdown import build_markdown  # noqa: E402
from validate_video_docx import validate_document  # noqa: E402
from validate_video_markdown import validate_markdown  # noqa: E402


PIXEL_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def write_test_cover(path):
    path.write_bytes(PIXEL_PNG)
    return path


def sample_data():
    return {
        "metadata": {
            "title": "测试视频：AI 分层工作流",
            "subtitle": "完整文稿、方法提炼与工具分工",
            "source": "/tmp/sample.mp4",
            "duration": "01:10",
            "date": "2026-07-16",
            "audience": "产品经理与知识工作者",
        },
        "fact_boundary": "本文仅以视频内容为事实来源；产品、价格和日期未做外部核验。",
        "key_takeaways": [
            "{{blue|强模型负责判断}}，{{purple|工作模型负责批量执行}}。",
            "{{green|云端 Agent 负责持续运行}}，{{red|敏感动作保留人工确认}}。",
        ],
        "transcript_segments": [
            {
                "time": "00:00-00:35",
                "title": "开场：为什么需要分层",
                "paragraphs": [
                    "视频提出，AI 不应全程使用最昂贵模型。",
                    "更合理的做法是让{{blue|强模型先定框架}}，再让{{purple|低成本模型处理资料}}。",
                ],
            },
            {
                "time": "00:35-01:10",
                "title": "执行：工具与 Agent 分工",
                "paragraphs": [
                    "{{orange|计算和校验交给确定性工具}}，长任务由{{green|云端 Agent}}持续执行。",
                    "涉及发送、删除和付款时，必须{{red|暂停并等待人工审批}}。",
                ],
            },
        ],
        "layered_method": {
            "intro": "把一次复杂任务拆成五个角色层，按价值、确定性与风险分工。",
            "layers": [
                {
                    "name": "L0 人类控制层",
                    "color": "red",
                    "responsibilities": "定义目标、预算、权限和验收标准",
                    "suitable": "高风险决策与最终批准",
                    "not_suitable": "重复搬运和机械整理",
                    "outputs": "任务契约、审批记录",
                },
                {
                    "name": "L1 强模型编排层",
                    "color": "blue",
                    "responsibilities": "拆解、判断、冲突处理和终审",
                    "suitable": "复杂推理与综合判断",
                    "not_suitable": "重复读取全部资料",
                    "outputs": "任务树、判断标准、终稿",
                },
                {
                    "name": "L2 工作模型执行层",
                    "color": "purple",
                    "responsibilities": "阅读、搜索、抽取、摘要和分类",
                    "suitable": "批量资料处理",
                    "not_suitable": "无证据的高风险结论",
                    "outputs": "结构化摘要、证据清单",
                },
                {
                    "name": "L3 工具与规则层",
                    "color": "orange",
                    "responsibilities": "计算、去重、转换和校验",
                    "suitable": "确定性任务",
                    "not_suitable": "开放式判断",
                    "outputs": "可复算结果、错误日志",
                },
                {
                    "name": "L4 云端 Agent 层",
                    "color": "green",
                    "responsibilities": "持续运行、同步状态和重试",
                    "suitable": "长任务与定时任务",
                    "not_suitable": "未授权的外部动作",
                    "outputs": "任务状态、待确认项",
                },
            ],
        },
        "tool_roles": [
            {
                "tool": "强模型",
                "best_for": "拆解、判断、终审",
                "not_for": "从头重复读取全部资料",
                "deliverable": "任务树与终稿",
            },
            {
                "tool": "Python / SQL / 公式",
                "best_for": "计算、去重和校验",
                "not_for": "开放式判断",
                "deliverable": "可复算数据与日志",
            },
        ],
        "routing_examples": [
            {
                "scenario": "行业研究",
                "route": "人类定目标 → 强模型定框架 → 工作模型取证 → 工具去重 → 强模型终审",
            }
        ],
        "workflow_steps": [
            "定义目标、输入、输出、预算、权限和验收标准。",
            "让强模型只拆解任务并定义判断标准。",
            "将阅读和提取拆给工作模型并行执行。",
            "将计算、去重和格式校验交给确定性工具。",
            "汇总异常后由强模型终审。",
            "高风险动作等待人工批准。",
        ],
        "prompt_templates": [
            {
                "title": "强模型：框架设计",
                "color": "blue",
                "body": "只输出任务树、判断标准、风险点和失败条件，不直接完成正文。",
            },
            {
                "title": "工作模型：资料提取",
                "color": "purple",
                "body": "只处理一个维度，并返回结论、证据位置、不确定点和置信度。",
            },
        ],
        "risks": [
            {
                "category": "权限",
                "actions": "发送、删除、付款、授权",
                "control": "最小权限；执行前人工确认；保留日志",
            },
            {
                "category": "事实",
                "actions": "产品名、价格、日期和数据",
                "control": "回到视频时间戳复核；不确定项标记待核验",
            },
        ],
        "observability": [
            "记录任务总数、成功数、失败数和待确认数。",
            "记录每一步使用的模型、工具、耗时与 Token。",
        ],
        "segment_summaries": [
            {"time": "00:00-00:35", "summary": "强模型负责判断，工作模型负责规模化执行。"},
            {"time": "00:35-01:10", "summary": "工具负责确定性任务，Agent 负责持续运行，人工负责边界。"},
        ],
        "principles": [
            {"number": "01", "title": "关键判断用强模型", "body": "昂贵推理能力只用在框架、风险和终审。", "color": "blue"},
            {"number": "02", "title": "大量阅读用工作模型", "body": "搜索、抽取、摘要和分类拆成小任务。", "color": "purple"},
            {"number": "03", "title": "确定性工作交给工具", "body": "计算、去重、转换和校验优先脚本化。", "color": "orange"},
            {"number": "04", "title": "长任务交给云端 Agent", "body": "持续运行、状态同步和重试由 Agent 承担。", "color": "green"},
            {"number": "05", "title": "敏感动作人工确认", "body": "发送、删除、付款和授权不得自动放行。", "color": "red"},
        ],
        "action_list": [
            "选择一个资料多、重复多、结果可验证的真实任务。",
            "先画任务流，再决定每一层使用什么模型或工具。",
            "用 Token、时间、返工率和错误率衡量 ROI。",
        ],
        "final_conclusion": "把 AI 当作可分层调度的数字团队，才能获得稳定、可控、可复用的时间杠杆。",
    }


class VideoToWordTests(unittest.TestCase):
    def test_builds_editable_text_docx_with_required_sections_and_colors(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            output = tmp_path / "result.docx"
            cover = write_test_cover(tmp_path / "cover.png")
            build_document(sample_data(), output, cover)

            self.assertTrue(output.exists())
            doc = Document(output)
            text = "\n".join(p.text for p in doc.paragraphs)
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text += "\n" + "\n".join(p.text for p in cell.paragraphs)

            for required in (
                "第一部分  完整文稿整理",
                "第二部分  分层调度方法详解",
                "第三部分  工具分工与任务路由",
                "第四部分  可直接复用的工作流与提示词",
                "第五部分  风险、核验与落地边界",
                "第六部分  分段总结与最终提炼",
                "最终结论",
            ):
                self.assertIn(required, text)

            self.assertEqual(len(doc.inline_shapes), 1)
            with ZipFile(output) as archive:
                self.assertEqual(sum(name.startswith("word/media/") for name in archive.namelist()), 1)

            colors = {
                str(run.font.color.rgb)
                for paragraph in list(doc.paragraphs)
                for run in paragraph.runs
                if run.font.color.rgb
            }
            self.assertGreaterEqual(len(colors), 5)

    def test_input_contract_requires_complete_transcript_and_final_summary(self):
        data = sample_data()
        data["transcript_segments"] = []
        with self.assertRaisesRegex(ValueError, "transcript_segments"):
            validate_input(data)

        data = sample_data()
        data["segment_summaries"] = []
        with self.assertRaisesRegex(ValueError, "segment_summaries"):
            validate_input(data)

    def test_builder_requires_cover_image(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            with self.assertRaisesRegex(ValueError, "cover_image_path"):
                build_document(sample_data(), tmp_path / "result.docx", None)

    def test_validator_requires_exactly_one_cover_image(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            cover = write_test_cover(tmp_path / "cover.png")
            output = tmp_path / "result.docx"
            build_document(sample_data(), output, cover)

            valid_report = validate_document(output)
            self.assertTrue(valid_report["ok"], valid_report)
            self.assertTrue(valid_report["cover_before_reading_guide"])

            doc = Document(output)
            doc.add_picture(str(cover))
            doc.save(output)

            report = validate_document(output)
            self.assertFalse(report["ok"])
            self.assertIn("inline_shapes_expected_1", report["errors"])

    def test_builds_and_validates_obsidian_markdown_with_cover_asset(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            cover = write_test_cover(tmp_path / "cover.png")
            output = tmp_path / "vault" / "文章.md"
            markdown, cover_asset = build_markdown(sample_data(), output, cover)

            self.assertTrue(markdown.exists())
            self.assertTrue(cover_asset.exists())
            self.assertEqual(cover_asset.parent.name, "_assets")
            report = validate_markdown(markdown)
            self.assertTrue(report["ok"], report)
            self.assertEqual(report["distinct_text_colors"], 5)

    def test_callout_cards_cannot_split_across_pages(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            output = tmp_path / "result.docx"
            cover = write_test_cover(tmp_path / "cover.png")
            build_document(sample_data(), output, cover)
            doc = Document(output)
            callout_tables = [table for table in doc.tables if len(table.columns) == 1]
            self.assertTrue(callout_tables)
            for table in callout_tables:
                row_properties = table.rows[0]._tr.get_or_add_trPr()
                self.assertIsNotNone(row_properties.find(qn("w:cantSplit")))

    def test_body_sections_flow_without_forced_page_breaks(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            output = tmp_path / "result.docx"
            cover = write_test_cover(tmp_path / "cover.png")
            build_document(sample_data(), output, cover)
            doc = Document(output)

            reading_guide = next(p for p in doc.paragraphs if p.text.startswith("阅读说明与色彩标注"))
            self.assertTrue(reading_guide.paragraph_format.page_break_before)
            for section in ("第一部分", "第二部分", "第三部分", "第四部分", "第五部分", "第六部分"):
                paragraph = next(p for p in doc.paragraphs if p.text.startswith(section))
                self.assertFalse(paragraph.paragraph_format.page_break_before)


if __name__ == "__main__":
    unittest.main()
