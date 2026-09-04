# 视频转 Word 与 Obsidian 内容契约

## 1. 交付顺序

Word 和 Markdown 使用同一份 JSON，必须按以下顺序生成：

1. 封面：标题、1 张源视频代表性截图、来源、时长、整理日期和目标读者。
2. 阅读说明：事实边界、色彩图例和首屏关键结论。
3. 第一部分：核心观点与内容骨架。
4. 第二部分：方法、案例、反例与术语等知识单元。
5. 第三部分：应用建议、工作流、工具分工和提示词；没有来源依据的子项应省略，不强行补写。
6. 第四部分：风险、核验、讲者局限与内容边界。
7. 第五部分：分段总结与行动建议。
8. 第六部分：最终结论与信息来源。
9. **附件 A：完整转写文稿**。这必须是文档的最后一个一级部分。

“五分钟扫读”只约束正文，不包含转写附件。“最终结论”是正文结束点，不是文档最后一页。

## 2. 三种模式

| `metadata.mode` | 用途 | 语义要求 |
|---|---|---|
| `digest` | 默认的视频提炼 | 基础层 + 轻量 Cangjie；必须有 `semantic_overview` 和 `knowledge_units` |
| `archive` | 以可追溯转写为主 | `knowledge_units` 可为空，但仍保留核心摘要与末尾附件 |
| `capability` | 方法论视频能力化 | 先完成 `digest`，再依 `cangjie-advanced.md` 执行完整 Cangjie |

`capability` 只是对下游能力化的显式授权信号，文档生成器本身不安装或发布 Skill。

## 3. 完整转写整理

- 保留全部有效口述；可删除纯语气词、无意义重复和口误回滚，不得删除观点、案例、数字、限定条件或转折。
- 按自然主题切段，时间范围使用 `MM:SS-MM:SS` 或 `HH:MM:SS-HH:MM:SS`。
- 时间段必须单调且不重叠；`segment_summaries` 必须与转写时间段一一对应。
- 只修正断句、标点、明显同音错词和可由画面确认的专有名词。
- 听不清时写 `【听辨不清 03:25】`；信息不完整时写 `【视频未展开】`。
- 产品名、人名、价格、日期、百分比和英文术语必须结合音频、字幕或关键帧至少复核一次。
- 多人视频增加说话人标识；无法可靠区分时不猜测身份。

## 4. 事实与编辑边界

`knowledge_units[].fact_status` 只允许：

- `video-stated`：视频明确陈述；
- `editor-inference`：编辑者基于视频作出的解读；
- `externally-verified`：已核对外部一手来源；
- `uncertain`：听辨、上下文或证据不足。

文件名和口播营销表述不能直接视为已核验事实。只有用户要求最新事实时才联网核验，并引用一手来源。账号、密钥、个人隐私和未公开业务数据必须脱敏。

## 5. JSON 主字段

| 字段 | 类型 | 要求 |
|---|---|---|
| `metadata` | object | `title`、`source`、`duration`、`date`；`mode` 默认 `digest` |
| `fact_boundary` | string | 视频事实、编辑解读和外部核验边界 |
| `key_takeaways` | string[] | 首屏 3–5 条结论 |
| `semantic_overview` | object | `content_type`、`core_question`、`one_sentence_thesis`、`structure`、`argument_chain`、`limitations` |
| `knowledge_units` | object[] | 类型化的观点/框架/原则/案例/反例/术语，见下表 |
| `transcript_segments` | object[] | `time`、`title`、`paragraphs`；固定渲染到末尾附件 |
| `segment_summaries` | object[] | `time`、`summary`，必须覆盖每个转写时间段 |
| `risks` | object[] | `category`、`actions`、`control` |
| `action_list` | string[] | 可执行的落地动作 |
| `final_conclusion` | string | 正文的最终结论 |

`layered_method`、`tool_roles`、`routing_examples`、`workflow_steps`、`prompt_templates`、`principles` 和 `observability` 改为可选字段；只有视频内容或已标记的编辑解读能支持时才填写。

### `knowledge_units` 字段

| 字段 | 要求 |
|---|---|
| `id` | 稳定、唯一，如 `k01` |
| `type` | `claim`、`framework`、`principle`、`case`、`counterexample` 或 `term` |
| `title` | 简短标题 |
| `summary` | 用自己的话重写，不复制口播 |
| `source_times` | 至少一个 `transcript_segments[].time` |
| `source_quote` | 与结论直接相关的短口述证据 |
| `fact_status` | 见第 4 节 |
| `confidence` | `high`、`medium` 或 `low` |
| `applicability` | 可选：在什么场景有用 |
| `boundaries` | 可选：不适用条件、反例或讲者局限 |

## 6. 色彩标记

在任意字符串中使用 `{{color|文字}}`：

| 标记 | 通用语义 |
|---|---|
| `blue` | 核心判断、主旨与框架 |
| `purple` | 方法、解读与执行路径 |
| `green` | 可复用行动、已验证实践或正向结果 |
| `red` | 风险、权限、反例和人工责任 |
| `orange` | 数字、成本、限制、证据缺口和待核验 |
| `gray` | 时间戳、来源和辅助说明 |

颜色用于短语和卡片，不大面积染整段正文。

## 7. 验收标准

- Word 中 `word/media/ = 1`、`inline_shapes = 1`，唯一图片来自源视频并位于阅读说明之前。
- 六个正文部分按顺序出现；附件 A 是最后一个一级部分。
- `digest/capability` 的知识单元必须全部通过时间戳引用和字段枚举校验。
- Word 与 Markdown 必须包含同一标题、最终结论、知识单元标题和转写时间段。
- Markdown 封面使用相对路径，资产位于 `_assets/`。
- 渲染后逐页检查中文方框、乱码、裁切、空白页、表格溢出和编号连续性。
- 文档的最后内容是转写附件，不再追加第二份结论或来源页。
