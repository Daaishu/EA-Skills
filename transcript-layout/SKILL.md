---
name: transcript-layout
description: "将录音/演讲/会议/课程/访谈的语音转写稿，配合现场照片、PPTX、PDF、Word 附图或飞书图片，通过跨平台并发精校流水线与五道零幻觉保真门禁完成图文互校与极简出版专刊级排版，默认交付高质量 PDF（按需输出 Word/飞书 Markdown），并强制通过排印与保真双重审计及视觉抽检。当用户要求：录音转写整理成图文文档、逐字稿配 PPT/照片排版、讯飞听见转写合并图片出 PDF、讲座/会议/访谈录音出如临现场般无损流畅的图文精校稿时使用。"
---

# 录音转写图文排版（跨平台并发 + 零幻觉专刊版 v4.1）

**第一原则（北极星）**：读者在阅读时必须获取到**几乎与在现场听会一样无损、流畅、零幻觉的精校逐字稿，并实现全量图文精准匹配**。排版美学与工程提速都必须服从于信息准确、原貌流畅与数据安全，绝不为省时牺牲可读性、引入幻觉或将敏感文稿外发给第三方 API。

所有脚本位于 `<SKILL_DIR>/scripts/`（跨 Windows / macOS / Linux，零硬编码路径，按当前系统自适应 Chrome/Edge/Chromium、LibreOffice/PowerPoint COM 与静态中文字体，脚本层零外网请求）。排版细则见 [references/typography-spec.md](references/typography-spec.md)。

---

## 第 0 步：开工前两项轻量确认（首次换机可跑自检）

1. **确认会议 / 活动名称（`--event`）**：若用户未说明且 PPT 封面也未明确标出，用**一句话**询问：“这是哪一场论坛 / 学术会议 / 活动的报告？需要写入封面吗？”（若已明确或用户说不用，直接跳过）。
2. **输出形态与 Logo 判定**：
   - **默认仅交付 PDF**（不主动生成 `.docx` 和 `_飞书云文档.md`；仅在用户明确要求时传 `--docx` / `--md`）；
   - **Logo 判定**：公司内部/高管报告使用默认官方横版 Logo；外部院士/学者/嘉宾演讲传 `--logo none`（或 `logo="none"`）。
3. *(首次在新机器使用时，运行 `python "<SKILL_DIR>/scripts/doctor.py"` 检查 Python 依赖、无头浏览器、PPTX 转换器与中文字体，耗时 <0.5s。)*

---

## 第 1 步：获取原始素材

- **转写稿**：支持 `.txt` / `.docx` / `.md` / `.srt` / `.json`。讯飞听见链接/订单号调用 `xftj-transcribe`（先核 `hjLockStatus`，`LOCKED` 直接跳过；下载 `--kind readable`）。
- **配图源**：支持 `.pptx` / `.pdf` / `.docx` / 图片目录 / 单图。
  - **跨平台 PPTX 导出**：优先 LibreOffice `soffice --headless --convert-to pdf` + 多线程 PyMuPDF 直渲；Windows 未装 LibreOffice 时自动回退 PowerPoint COM，并自动剥离临时副本中的坏 `<a16:svgBlip>` 防崩溃。
  - **全量保留全部内容幻灯片，不做主观删减精选**（仅 `--skip-dividers` 跳过纯封面、纯重复目录页与纯“谢谢”尾页）。

---

## 第 2 步：Harness 原生并发精校与编译（唯一默认执行路径）

严禁单模型串行重抄数万字！按当前所在 Harness 直接调用原生并发精校流水线（默认 `verbatim` 逐段无损精校，自带分片级自动重试 + `work_dir/cache/` 断点缓存 + 失败分片自动升档旗舰模型修复）：

### 情况 A：Antigravity（一键 `run_workflow`）
```python
run_workflow(
    ScriptPath="<SKILL_DIR>/scripts/fast_workflow.py",
    Description="并发精校逐字稿并编译专刊 PDF",
    Args={
        "raw_path": "<原始转写稿路径>",
        "images_source": "<PPTX/PDF/DOCX/图片目录路径>",
        "work_dir": "<工作目录>",
        "pdf_out": "<输出PDF路径>",
        "title": "主标题",
        "event": "会议/论坛/活动名称（可选，显示在封面底部落款上方）",
        "speaker": "主讲人",
        "date": "2026年12月4日",
        "logo": "",              # 外部学者传 "none"
        "mode": "verbatim",      # 默认 verbatim（最佳如临现场流畅度）；干净字幕稿可设 "patch"
        "docx_out": "",          # 留空=默认仅 PDF
        "md_out": "",            # 留空=默认仅 PDF
        "rectify_screen": False, # 现场拍屏照片设 True（自动透视矫正+白平衡）
        "reverse_images": False,
        "skip_dividers": True,
        "chunk_chars": 3200,
        "no_parts": True
    }
)
```

### 情况 B：Claude Code / Codex / 其他 Harness（两段命令 + 原生并发子代理）
1. **预处理与 Viterbi 单调对齐**（约 7–15 秒）：
   ```bash
   python "<SKILL_DIR>/scripts/run_pipeline.py" --stage prep \
     --raw "<原始转写稿>" --images "<PPTX/PDF/图片源>" \
     --work-dir "<工作目录>" --speaker "<主讲人>"
   ```
2. **原生并发精校**：读取 `<工作目录>/work_plan.json`（若日志提示 `needs_vision > 0`，先并发 OCR 图片页），按 `chunks[]` 并行派发轻量模型子代理逐段精校（同时 1 路规划章节标题与全量单调图锚点），将结果写入 `<工作目录>/chunks_out.json` 与 `<工作目录>/structure_out.json`。*(若当前环境不支持并发子代理，单 Agent 可采用 `patch` 差异补丁格式输出 `chunks_out.json` 减少 85%+ 输出 Token。)*
3. **五道门禁校验 + 专刊编译 + 双重审计**（约 5–10 秒）：
   ```bash
   python "<SKILL_DIR>/scripts/run_pipeline.py" --stage assemble \
     --work-dir "<工作目录>" --pdf "<输出PDF路径>" \
     --title "<主标题>" --event "<会议名>" --speaker "<主讲人>" --date "<日期>"
   ```
   若 `fidelity_report.json` 中存在 `failed_chunks`，仅对失败分片以旗舰模型附报错清单定向重修后重跑 `--stage assemble` 即可。

*(短稿 < 3,000 字或已有定稿 `transcript.md` 时，也可直接调用 `prepare_images.py` → `build_layout.py --pdf ... [--event ...]` → `audit_layout.py --manifest ... --snapshots`。)*

---

## 五道零幻觉与保真门禁（`verify_and_assemble.py` + `audit_layout.py`）

1. **零遗漏与原貌门禁**：逐段核验 ID 完整与字数保留率（分片 `82%–118%`，单长段 `70%–132%`），完整保留第一人称口语习惯、设问举例与互动原貌，绝不改写压缩；
2. **零幻觉数字溯源门禁**：正文出现的每一个数字，必须能在原始录音（含中文数字换算与粘连年份拆解）或 PPT 真相表中溯源，杜绝凭空编造数据；
3. **流畅度与零噪声门禁**：清除时间戳、`讲话人1：`、口吃重复与 AI 套话，全局发言人自动识别防张冠李戴，确保中文引号闭合、无超长无标点病句；
4. **失败分片自动升档精修**：任何未通过门禁的分片，自动定向升档至旗舰模型附报错清单二次精修，合格分片零返工；
5. **100% 全量内容图单调对齐 + 排印审计**：Viterbi 动态规划 + 全局锚点校验确保全部内容 PPT 按发言顺序无遗漏落位；编译期自动零宽保护 `·` 防避头尾禁则，强制通过 `audit_layout.py` 达到 `0 error(s) -> PASS`。

---

## 第 3 步：视觉抽检与精简交付

1. 用 `read_file` 打开 `.layout-preview/*.png` 核验封面（标题断行、会议名与落款位置）、内页图文混排流畅度与尾页收束观感；确认无误方可交付。
2. **精简交付**：
   - 默认仅提供 `.pdf` 的 `file:///` 链接（仅在用户明确要求时附 Word/飞书稿），不附中间文件；
   - 附上**保真度与校对回执**（字数保留率、未核实数字数、全量配图数、核心 ASR 专名纠错清单、审计 `PASS` 状态与实际耗时）。
