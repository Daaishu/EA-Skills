# transcript-layout（录音转写图文排版 v4.1）

将录音、演讲、会议、课程、访谈的语音转写稿（`.txt` / `.docx` / `.md` / `.srt` / `.json` / 讯飞听见转写），配合现场照片、PPTX、PDF 或 Word 附图，通过 **Harness 原生并发精校流水线 + 五道零幻觉保真门禁**，编译为极简出版专刊级 **PDF**（按需可选输出 `.docx` / 飞书 Markdown）。

## 核心特性

- **北极星原则（无损流畅、零幻觉）**：默认逐段原貌精校（`verbatim`），完整保留主讲人第一人称口语节奏、设问与互动原貌，绝不做摘要压缩；全量保留全部内容幻灯片，不做主观删减精选。
- **五道零幻觉自动化门禁（`verify_and_assemble.py`）**：
  1. 零遗漏与字数保留率门禁（分片 `82%–118%`，长段 `70%–132%`）；
  2. 零幻觉数字溯源门禁（正文每个数字必须在原始录音或 PPT 文本真相表中溯源）；
  3. 流畅度与零噪声门禁（清时间戳/`讲话人1:`/AI 套话，全局发言人自动推断防张冠李戴，闭合中文引号）；
  4. 失败分片自动升档旗舰模型定向修复；
  5. Viterbi 动态规划全量内容图单调对齐 + `audit_layout.py` 排印与保真双重审计（`0 error -> PASS`）。
- **跨平台 & 跨 Harness 100% 离线脚本**：
  - 兼容 Windows / macOS / Linux，零硬编码路径，自动检测 Chrome/Edge/Chromium、LibreOffice / PowerPoint COM（自动剥离坏 `a16:svgBlip` 防导出崩溃）与系统静态中文字体；
  - 兼容 Antigravity（`fast_workflow.py` 一键并发工作流）与 Claude Code / Codex 等多子代理 Harness（`run_pipeline.py --stage prep` → 并发精校 → `--stage assemble`）；
  - 内置分片级重试与 `work_dir/cache/` 断点续传缓存，脚本层零外网请求、零 API Key 依赖。
- **极简出版专刊排版（`build_layout.py`）**：
  - 默认仅输出高清 PDF（支持封面会议/活动名 `--event`、外部学者传 `--logo none`）；
  - 自动处理中文避头尾禁则（`·` 零宽保护）、孤行标题防护与图注同页锁定。

## 快速安装与自检

1. 安装 Python 基础依赖（可选装 `python-docx` / `python-pptx` / `lxml` / `numpy` 以支持 `.docx`/`.pptx` 与现场拍屏透视矫正）：
   ```bash
   pip install Pillow PyMuPDF python-docx lxml python-pptx numpy
   ```
2. 将本目录放入所用 Agent 客户端的技能目录（如 `~/.gemini/config/skills/transcript-layout`、`~/.claude/skills/transcript-layout` 或 `~/.agents/skills/transcript-layout`）。
3. 运行离线环境自检：
   ```bash
   python scripts/doctor.py
   ```

详细工作流与参数说明见 [SKILL.md](SKILL.md) 及 [references/typography-spec.md](references/typography-spec.md)。
