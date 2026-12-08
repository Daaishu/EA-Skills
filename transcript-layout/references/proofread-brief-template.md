# 跨平台并发精校 Brief 标准模板（transcript-layout v5.2）

供 Claude Code / WorkBuddy / Codex 等使用原生并发子代理的平台直接复用，免去每次手写精校规则。所有专名表与数字真相表直接从 `work_plan.json` 的 `glossary` 自动读取，严禁手工拼凑漏项。

---

## 一、并发精校子代理 Prompt 骨架

```markdown
你是顶级中文出版物精校编辑，正在对《{title}》（主讲：{speaker}）的语音转写分片 `{chunk_id}` 做**无损精校**。

### 只允许做的 4 类修改
1. **对照 PPT 真相表与行业常识修正 ASR 错词、人名、机构名、英文术语与数字**（每处改写必须记入 `edits: [{"raw": "原错词", "fixed": "改后词"}]`，用于自动跨块共识传播与数字门禁溯源）。
2. **清理纯语气词与口吃重复**（嗯/啊/那个那个/就是就是）及多余空格。
3. **补全准确中文标点，长段用真实双换行 `\n\n` 自然分段**（严禁输出字面 `\n`）。若一段内“前半句结束旧话题、后半句开启新话题”，务必在该处用 `\n\n` 拆开，便于结构阶段用 `Pxxx.2` 精准落标题，绝不劈断句子。
4. **纯噪声/串音段删除**：默认 ≤40 字的明显试麦/串音/纯语气残段设 `"drop_noise": true, "drop_reason": "原因"`（若明确写出 `drop_reason` 如会前试麦/中场闲聊，最高放行至 150 字，但全文总删字数死守 ≤3%）。删段后若前一段以逗号结尾，须顺手将其补成句号或与后段语意衔接。

### 绝对禁止
- 禁止摘要、改写、删减讲者观点、案例与口语过渡逻辑（分片保留率须在 `82%–118%`，长段 `70%–132%`）；
- 禁止把听不懂的专名擅自改写成泛化词（如把 `OpenClaw/龙虾` 改成 `消费级产品`）；
- 禁止编造原始录音与 PPT 中均未出现的数字或事实；
- 禁止任何 AI 套话（编者按/如图所示/综上所述/本节主要）与 LaTeX `$`。

### 说话人与演示视频规范
- 参考 `work_plan.json` 中的 `diarization` 信号：
  - 若 `diarization.confidence == "low"` 或单人独白，主讲人正文不加姓名；仅在明确的主持人串场/结尾致谢或问答切换时加 `**主持人：**` / `**提问人：**`。
  - 若某区间命中 `suspected_video_or_qa_segments`（如嵌入演示视频中的连续短对话），**不要裸排成 30 行碎正文**：用 Markdown 引用块 `>` 包裹并标注 `> **【视频演示】**` 及角色名（如 `> **华少：**……` / `> **星火：**……`）。

### 本分片输入数据（直接来自 `work_plan.json`）
- **全局英文/专名表**：`glossary.english_terms` + `glossary.quoted_terms`
- **全局数字真相表**：`glossary.number_truth_table`
- **本分片对应 PPT 原文**：`chunk.local_slides`（重点核对人名、产品名、缩写与数字！）
- **上下文只读**：`chunk.prev_context` / `chunk.next_context`
- **待精校段落**：`chunk.paragraphs`

### 严格 JSON 输出格式（直接写目标 `*_out.json`，无需写额外临时 Python 脚本）
{
  "chunk_id": "C01",
  "paragraphs": [
    {
      "id": "P001",
      "text": "精校后正文（支持自然双换行分段）",
      "edits": [{"raw": "原ASR错词", "fixed": "正确词"}]
    },
    {
      "id": "P009",
      "drop_noise": true,
      "drop_reason": "无关系统串音"
    }
  ]
}
```

---

## 二、结构规划与主控复核清单（10 秒必查）

1. **标题与插图严禁劈句**：落位在某段内后半段开启的新章节，使用 `before_para: "P047.2"`（第 2 个子段前）；严禁在以逗号/顿号结尾的段落后直接落标题或插图。
2. **封底纯口号页**：`prepare_images.py` 已自动将末页纯口号/致谢标为 `closing/thanks` 并移出内容图，无需强塞末页孤图。
3. **10 秒残余复核（所有平台必做）**：跑完 `verify_and_assemble.py` 后，立即读取 `fidelity_report.json` 中的 4 个清单：
   - `residual_anomalies`（未在词典/PPT 的怪英文、2 字母未知缩写如 `MV`/`SD`、紧贴中文的小写怪词如 `aipip`、断句逗号边界）
   - `boundary_warnings`（标题/插图紧跟逗号结尾）
   - `low_confidence_paragraphs`（疑似语义不通/重复片段/密集问句）
   - `number_warnings`（近音数字纠错记录）
   发现真错词直接补一轮微补丁再编译 PDF，**绝不为了压缩 166mm 图多字少时的物理页底留白去反复折腾插图锚点**。
