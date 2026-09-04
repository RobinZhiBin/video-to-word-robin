# video-to-word-robin

一个面向 Codex 的视频知识编译 Skill：把本地视频整理为五分钟可扫读的可编辑 Word 与 Obsidian Markdown，并把完整转写作为末尾附件保留。

## 能做什么

- 本地转写视频，并结合音频时间轴、字幕/OCR 和关键帧校正术语。
- 从源视频抽取 6 张候选帧，人工选择 1 张代表性封面。
- 生成正文完全可编辑的 `.docx`，只有封面使用图片。
- 内置轻量 Cangjie 语义层：先识别主旨和论证骨架，再提取观点、框架、原则、案例、反例和术语。
- 每个知识单元保留时间戳、短证据、事实状态和置信度。
- 普通内容不强行生成工具分工或提示词；只有用户明确要求时才把方法论视频交给完整 `cangjie-skill`。
- 同步生成 Obsidian `.md`，封面存入 `_assets/` 并使用相对路径。
- 内置 Word/Markdown 结构校验、时间轴校验和双格式一致性校验。

## 典型触发语

```text
视频提炼文字：'/path/to/video.mp4'
```

也支持“视频转文稿”“视频总结成 Word”“完整字幕整理”“同步到 Obsidian”等表达。

## 安装

克隆仓库，并把技能目录链接到 Codex skills：

```bash
git clone https://github.com/RobinZhiBin/video-to-word-robin.git "$HOME/video-to-word-robin"
mkdir -p "$HOME/.codex/skills"
ln -s "$HOME/video-to-word-robin/video-to-word" "$HOME/.codex/skills/video-to-word"
python3 -m pip install -r "$HOME/video-to-word-robin/requirements.txt"
```

如果 `~/.codex/skills/video-to-word` 已存在，请先自行备份或改用其他安装位置；安装脚本不会覆盖旧目录。安装后重新启动 Codex，让技能索引重新加载。

## 依赖

- Python 3.10+
- `python-docx`
- `ffmpeg` 与 `ffprobe`
- Codex 技能 `local-audio-transcribe`
- Codex 技能 `documents:documents`
- LibreOffice 或其他可将 DOCX 渲染为 PDF/PNG 的工具，用于逐页视觉检查

macOS 可使用 Homebrew 安装 FFmpeg：

```bash
brew install ffmpeg
```

## Obsidian 输出目录

目录按以下顺序选择：

1. 用户在任务中明确指定的目录。
2. 本机已安装 Obsidian，且配置中存在最近使用、真实可写的 vault：默认使用其 `60 视频提取文章/`。
3. 环境变量 `VIDEO_TO_WORD_OBSIDIAN_DIR`。
4. Word 文件所在目录。

例如：

```bash
export VIDEO_TO_WORD_OBSIDIAN_DIR="$HOME/Documents/Obsidian/Video Extracts"
```

可单独查看解析结果：

```bash
python3 video-to-word/scripts/resolve_output_dir.py --word-output output.docx
```

## 输出结构

1. 封面与来源说明
2. 阅读说明、色彩图例和关键结论
3. 第一部分：核心观点与内容骨架
4. 第二部分：方法、案例、反例与术语
5. 第三部分：应用建议、工作流与工具分工
6. 第四部分：风险、核验与内容边界
7. 第五部分：分段总结与行动建议
8. 第六部分：最终结论与信息来源
9. 附件 A：完整转写文稿，固定放在最后

详细字段与验收标准见 [`video-to-word/references/content-contract.md`](video-to-word/references/content-contract.md)。

## 直接运行生成器

```bash
python3 video-to-word/scripts/build_video_docx.py payload.json output.docx --cover-image selected-cover.jpg
python3 video-to-word/scripts/build_video_markdown.py payload.json output.md --cover-image selected-cover.jpg
python3 video-to-word/scripts/validate_video_docx.py output.docx
python3 video-to-word/scripts/validate_video_markdown.py output.md
python3 video-to-word/scripts/validate_video_pair.py payload.json output.docx output.md
```

抽取封面候选：

```bash
python3 video-to-word/scripts/extract_cover_candidates.py input.mp4 --output-dir cover-candidates
```

## 测试

```bash
python3 -m unittest video-to-word/scripts/test_video_to_word.py
```

## 安全边界

- 视频文件名与口播中的营销表述不自动视为已核验事实。
- 账号、密钥、隐私和未公开业务数据必须脱敏。
- 外部产品状态、价格、日期和政策需要单独核验。
- 发布、付款、删除和对外发送等高风险动作必须保留人工审批。

## 仓库说明

仓库名为 `video-to-word-robin`，Skill 内部名称保持为 `video-to-word`，便于使用 `$video-to-word` 或中文触发语调用。
