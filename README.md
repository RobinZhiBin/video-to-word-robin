# video-to-word-robin

一个面向 Codex 的视频内容沉淀 Skill：把本地视频整理为带代表性封面的可编辑 Word，同时生成适合 Obsidian 的 Markdown 完整文稿。

## 能做什么

- 本地转写视频，并按时间段整理全部有效口述内容。
- 从源视频抽取 6 张候选帧，人工选择 1 张代表性封面。
- 生成正文完全可编辑的 `.docx`，只有封面使用图片。
- 使用蓝、紫、绿、红、橙五类语义色标注重点。
- 输出方法拆解、工具分工、任务路由、提示词、风险和行动清单。
- 同步生成 Obsidian `.md`，封面存入 `_assets/` 并使用相对路径。
- 内置 Word 与 Markdown 结构校验脚本。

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
2. 环境变量 `VIDEO_TO_WORD_OBSIDIAN_DIR`。
3. Word 文件所在目录。

例如：

```bash
export VIDEO_TO_WORD_OBSIDIAN_DIR="$HOME/Documents/Obsidian/Video Extracts"
```

## 输出结构

1. 封面与来源说明
2. 阅读说明、色彩图例和关键结论
3. 第一部分：完整文稿整理
4. 第二部分：方法详解
5. 第三部分：工具分工与任务路由
6. 第四部分：可复用工作流与提示词
7. 第五部分：风险、核验与落地边界
8. 第六部分：分段总结、原则、行动清单和最终结论

详细字段与验收标准见 [`video-to-word/references/content-contract.md`](video-to-word/references/content-contract.md)。

## 直接运行生成器

```bash
python3 video-to-word/scripts/build_video_docx.py payload.json output.docx --cover-image selected-cover.jpg
python3 video-to-word/scripts/build_video_markdown.py payload.json output.md --cover-image selected-cover.jpg
python3 video-to-word/scripts/validate_video_docx.py output.docx
python3 video-to-word/scripts/validate_video_markdown.py output.md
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
