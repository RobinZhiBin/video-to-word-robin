---
name: video-to-word
description: Use when a user asks to turn a local video file into an editable Word document and an Obsidian Markdown article, with a representative video-frame cover, complete cleaned transcript, color-coded key points, segmented summary, method breakdown, or tool-role analysis; Chinese triggers include 视频提炼文字、视频转文稿、视频总结成 Word、完整字幕整理、分段总结、同步到 Obsidian and 带色彩标注。
---

# Video to Word

## 核心原则

同时交付一份 `.docx` 和一份 Obsidian `.md`。Word 正文必须是原生可编辑文字，只允许嵌入一张从源视频选取的代表性封面截图；完整文稿必须保留，方法与工具分工必须展开，分段总结必须放在文末。整页截图或正文图片化不算完成。

## 必需能力

- **REQUIRED SUB-SKILL:** 使用 `local-audio-transcribe` 完成本地视频/音频转写。
- **REQUIRED SUB-SKILL:** 使用 `documents:documents` 生成、渲染并逐页检查 Word。
- 开始实际处理时，简短告知用户正在使用本技能；输入路径和交付格式明确时直接执行，不重复确认。

## 固定输出契约

执行前完整读取 [references/content-contract.md](references/content-contract.md)。它定义六部分顺序、完整文稿整理边界、JSON 字段、色彩语义和验收标准。所有必填部分都必须出现，不能因视频较短或用户只说“总结”而省略完整文稿。

## 工作流

1. 检查视频可读性、时长、音轨和输出目录；保留原视频不变。
2. 本地转写并保留时间戳。已有可靠转写时复用；没有字幕时从音轨识别。
3. 提取 6 张候选封面并逐张查看：

```bash
"$PYTHON" "$SKILL_DIR/scripts/extract_cover_candidates.py" input.mp4 --output-dir cover-candidates
```

选择主体清楚、与主题直接相关、画面稳定且无隐私信息的一张。优先选择同时出现主讲人和主题字幕/场景证据的画面；拒绝黑场、转场、广告、模糊帧和纯装饰画面。不得用视频文件封面或外部图片替代源视频截图。

4. 整理完整有效口述：修正断句、标点和可确认的同音错词；保留观点、例子、数字、限定条件和转折。
5. 对产品名、人名、价格、日期、百分比和英文术语结合音频、字幕与关键帧复核。无法确认则标记“待核验”，不猜写。
6. 按内容契约编写 UTF-8 JSON。视频事实与编辑补充分开；针对性补充必须放在方法、工具、风险或行动章节。
7. 生成 Word：

```bash
"$PYTHON" "$SKILL_DIR/scripts/build_video_docx.py" payload.json output.docx --cover-image selected-cover.jpg
```

8. 生成 Obsidian Markdown。输出目录按以下优先级确定：用户明确指定的目录 → 环境变量 `VIDEO_TO_WORD_OBSIDIAN_DIR` → Word 输出目录。封面自动复制到该目录的 `_assets/`：

```bash
WORD_OUTPUT='/path/to/output/视频主题_完整文稿与内容提炼_YYYY-MM-DD.docx'
OBSIDIAN_DIR="${VIDEO_TO_WORD_OBSIDIAN_DIR:-$(dirname "$WORD_OUTPUT")}"
"$PYTHON" "$SKILL_DIR/scripts/build_video_markdown.py" payload.json "$OBSIDIAN_DIR/视频主题_完整文稿与内容提炼_YYYY-MM-DD.md" --cover-image selected-cover.jpg
```

9. 同时校验 Word 和 Markdown：

```bash
"$PYTHON" "$SKILL_DIR/scripts/validate_video_docx.py" output.docx
"$PYTHON" "$SKILL_DIR/scripts/validate_video_markdown.py" output.md
```

10. 使用 `documents:documents` 的渲染脚本逐页检查 Word。macOS 无头渲染出现中文方框时设置：

```bash
FONTCONFIG_FILE="$SKILL_DIR/assets/fonts.conf" env TMPDIR=/private/tmp "$PYTHON" <render_docx.py> output.docx --output_dir rendered
```

11. 修正空白页、封面裁切、表格溢出、编号和尾随分页；检查 Markdown 标题、表格、图片链接和六部分顺序；重新校验与渲染。最终同时交付 `.docx` 与 Obsidian `.md` 文件链接。

## 快速参考

| 要求 | 完成标准 |
|---|---|
| 完整文稿 | 按时间段覆盖全部有效口述，不是摘要 |
| 方法与工具 | 职责、适用、不适用、交付物、交接和风险清楚 |
| 色彩 | 蓝判断、紫执行、绿 Agent、红风险、橙成本与核验 |
| 文末总结 | 分段总结、原则、行动清单、最终结论 |
| Word 封面 | 源视频代表性截图恰好 1 张，位于封面，`word/media/ = 1`、`inline_shapes = 1` |
| 可编辑性 | 除封面截图外，正文全部为原生段落、表格和文字色彩 |
| Obsidian | 同结构 `.md` 已写入指定目录，封面链接有效且资产位于 `_assets/` |
| 视觉验收 | 每页已查看，无乱码、方框、空白页或裁切 |

## 常见错误

- 只给摘要或 5–8 页提炼稿：补回完整文稿。
- 没有封面或使用外部图片：从源视频重新选取一张代表性截图。
- 把整页截图嵌入 Word：仅保留一张封面截图，正文改为原生段落、表格和文字色彩。
- 只生成 Word：同步生成 Obsidian Markdown，并校验 `_assets` 封面链接。
- 把文件名或口播营销数据写成事实：标记“按视频口径，待核验”。
- 编辑补充混进原文：移到后半部分并标注“编辑补充”。
- 校验脚本通过就交付：还必须渲染并逐页目视检查。

## 典型触发

用户说“视频提炼文字：`/path/video.mp4`”时，默认输出 `视频主题_完整文稿与内容提炼_YYYY-MM-DD.docx`，并在用户指定目录、`VIDEO_TO_WORD_OBSIDIAN_DIR` 或 Word 输出目录中生成同名 `.md` 和封面资产；不需要用户再次指定“封面截图、完整字幕、文末总结、可编辑文字、色彩标注和 Obsidian 同步”。
