---
name: video-to-word
description: Turn a local video into a source-traceable, editable Word document and matching Obsidian Markdown article. Use for 视频提炼文字、视频总结成 Word、完整字幕整理、分段总结 or 同步到 Obsidian. The default produces a five-minute semantic digest with the complete cleaned transcript as the final appendix; use the advanced Cangjie branch only when the user explicitly asks to turn a methodology-rich video into reusable capabilities or Skills.
---

# Video to Word

## 交付不变量

- 同时交付一份 `.docx` 和一份同结构 Obsidian `.md`。
- Word 正文使用原生可编辑文字；只允许封面嵌入 1 张源视频代表性截图。
- 先呈现五分钟可扫读正文，完整转写固定放在文档最后的“附件 A”，不用转写打断结论。
- 视频事实、编辑解读和外部核验必须分开；没有证据不猜写。
- 输入路径和格式明确时直接执行，不重复确认。

## 三层能力与模式

### 1. 基础层：所有模式必须执行

使用 `local-audio-transcribe` 完成转写，用音频时间轴 + 烧录字幕/OCR + 关键帧校正专有名词、数字和英文术语。使用 `documents:documents` 渲染并逐页检查 Word。

### 2. 轻量 Cangjie 语义层：默认 `digest`

对普通“视频提炼文字”，读取 [references/semantic-layer.md](references/semantic-layer.md)，完成内容类型判断、全局骨架、分类知识单元、反例/局限、来源追溯和语义验证。不强迫非方法论视频生成工具分工或提示词。

### 3. 完整 Cangjie：只用于高级 `capability`

只有同时满足两个条件才读取 [references/cangjie-advanced.md](references/cangjie-advanced.md)并调用 `cangjie-skill`：

1. 视频确实富含可迁移的方法论、决策框架或原则；
2. 用户明确要求沉淀为可复用能力或 Skill。

只检测到“像方法论”不得自动创建、安装或发布 Skill。

## 输出目录解析

用户明确指定路径时优先使用。否则运行：

```bash
WORD_OUTPUT='/path/to/output/视频主题_完整文稿与内容提炼_YYYY-MM-DD.docx'
OBSIDIAN_DIR="$("$PYTHON" "$SKILL_DIR/scripts/resolve_output_dir.py" --word-output "$WORD_OUTPUT" --value)"
```

解析顺序为：

1. 用户明确指定的目录；
2. 本机已安装 Obsidian，且配置中存在最近使用、真实可写的个人 vault：输出到其 `60 视频提取文章/`；
3. 环境变量 `VIDEO_TO_WORD_OBSIDIAN_DIR`；
4. Word 文件所在目录。

必须同时满足“Obsidian.app 已安装”和“vault 真实可写”；任一不满足就继续走公开仓库版回退顺序。

## 执行流程

1. 检查视频可读性、容器时长、音视频 packet 尾时间、音轨和输出目录；保留原视频不变。
2. 本地转写并保留时间戳。已有可靠转写时复用，没有时从音轨识别。
3. 提取 6 张候选封面并逐张查看：

```bash
"$PYTHON" "$SKILL_DIR/scripts/extract_cover_candidates.py" input.mp4 --output-dir cover-candidates
```

选择主题相关、主体与字幕可辨、构图稳定且无隐私的一张；拒绝黑场、转场、广告、二维码和模糊帧。
4. 整理全部有效口述：只修正断句、标点、明显同音错词和可由画面确认的术语；保留观点、案例、数字、限定条件和转折。
5. 根据模式构建统一 JSON：`archive` 保留基础摘要；`digest` 加入轻量 Cangjie 语义层；`capability` 在前两者之后另行执行完整 Cangjie。完整字段和验收见 [references/content-contract.md](references/content-contract.md)。
6. 生成 Word 和 Markdown：

```bash
"$PYTHON" "$SKILL_DIR/scripts/build_video_docx.py" payload.json "$WORD_OUTPUT" --cover-image selected-cover.jpg
"$PYTHON" "$SKILL_DIR/scripts/build_video_markdown.py" payload.json "$OBSIDIAN_DIR/视频主题_完整文稿与内容提炼_YYYY-MM-DD.md" --cover-image selected-cover.jpg
```

7. 先做单文件结构校验，再做基于源 JSON 的双格式一致性校验：

```bash
"$PYTHON" "$SKILL_DIR/scripts/validate_video_docx.py" "$WORD_OUTPUT"
"$PYTHON" "$SKILL_DIR/scripts/validate_video_markdown.py" output.md
"$PYTHON" "$SKILL_DIR/scripts/validate_video_pair.py" payload.json "$WORD_OUTPUT" output.md
```

8. 使用 `documents:documents` 渲染 Word 并逐页检查。macOS 无头渲染出现中文方框时，使用 `assets/fonts.conf`。修正乱码、空白页、裁切、表格溢出、编号和封面后，重新运行全部校验。

## 完成标准

- 正文结论在前，“附件 A  完整转写文稿”是 Word 和 Markdown 的最后一个一级部分。
- 时间段单调、不重叠；每个分段总结与转写时间段对应。
- `digest/capability` 中的每个知识单元都有时间戳、源文片段、事实状态和置信度。
- Word/Markdown 共用同一份 JSON，标题、结论、知识单元和转写附件一致。
- Word 只有 1 张封面图，Markdown 封面是有效相对路径，两者都通过结构和语义校验。
- 脚本通过单元测试；校验脚本通过不代表视觉验收完成。

## 典型边界

- 只需音频字幕文件、不需 Word/Markdown：使用 `local-audio-transcribe`，不启动本 Skill 的文档生成链。
- 普通摘要、新闻、故事或访谈：不进入完整 Cangjie。
- 完整 Cangjie 产物没有通过晋级门与触发测试：只保留为能力卡，不安装为独立 Skill。
