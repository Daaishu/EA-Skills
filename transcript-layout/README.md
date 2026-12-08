# transcript-layout（录音转写与妙记录屏图文排版 v5.0）

将录音、演讲、会议、课程、访谈的语音转写稿（`.txt` / `.docx` / `.md` / `.srt` / `.json` / 讯飞听见转写），以及 **i讯飞 / 飞书妙记（录屏 `.mp4` + 导出转写稿）**，配合现场照片、PPTX、PDF 或 Word 附图，通过 **单遍 H.264 稀疏抽帧 + 2×2 高清批量视觉 OCR + 秒级时间戳锁死 + Harness 原生并发精校流水线 + 五道零幻觉保真门禁**，编译为极简出版专刊级 **PDF** 并支持并发直出 **原生带图 i讯飞 / 飞书云文档**（按需可选输出 `.docx` / Markdown）。

## v5.0 新增与极速工程突破

- **原生支持妙记录屏模式（`extract_video_slides.py`）**：
  - 零像素解码先扫 H.264 压缩包头（4 小时 1080p 仅 ~1.5s），锁定全部 I 帧 + P 帧局部能量尖峰（100% 召回含 3–4 秒快翻页在内的全部 PPT）；
  - 自动探测 16:9 共享屏幕裁切区，剥离侧边头像栏与统一底色左下角人名水印条；
  - 16 核单遍稀疏解码直出 1280×720 高质 JPEG（零二次解码），自动合并点击动画分步、过滤桌面/锁屏/PPT 编辑界面与手机投屏刷屏冗余，并并行生成 `2×2` 全高清视觉拼图（`_vision_sheets/`）。
- **2×2 全高清批量视觉 OCR + 自动杂帧分拣**：每个并发视觉子智能体仅需 1 次 `read_file` 即可同屏精读 4 页全高清 PPT，并同步分类 `content / divider / junk`，彻底省去人工筛图耗时。
- **秒级时间戳锁死对齐（`preprocess_transcript.py`）**：原生解析飞书/i讯飞妙记两行式导出稿（`说话人 HH:MM:SS\n正文`），按录屏秒级时间窗口严格单调锚定每页 PPT（无时间戳时自动回退 Viterbi 动态规划对齐）。
- **去长尾细粒度并发精校 + 五道零幻觉门禁（`verify_and_assemble.py`）**：默认 `chunk_chars=1800` 消除并发木桶长尾；支持 `verbatim` 无损精校与 `patch` 紧凑补丁极速模式，自动清洗双转义 `\n\n` 字面符与飞书游离语气词，失败分片自动升档旗舰模型修复。
- **PDF 编译审计 ∥ 原生带图云文档并发双发（`publish_feishu_doc.cjs`）**：45 块批量创建 + 复用 `revision_id` + 3 路自适应并发传图 + 45 图批量 `replace_image` + 网络/限流自动重试，与 PDF 编译审计（`audit_layout.py`，已原生兼容中圆点 `\u2060` 零宽保护与多页长目录）双线程并发落盘。

## 快速安装与自检

1. 安装 Python 依赖（处理 `.mp4` 妙记录屏需安装 `av` 与 `numpy`）：
   ```bash
   pip install Pillow PyMuPDF av numpy python-docx lxml python-pptx
   ```
2. 将本目录放入所用 Agent 客户端的技能目录（如 `~/.gemini/config/skills/transcript-layout`、`~/.claude/skills/transcript-layout` 或 `~/.workbuddy/skills/transcript-layout`）。
3. 运行离线环境自检：
   ```bash
   python scripts/doctor.py
   ```

详细工作流、模式路由与参数说明见 [SKILL.md](SKILL.md) 及 [references/typography-spec.md](references/typography-spec.md)。
