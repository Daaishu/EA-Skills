---
name: transcript-layout
description: "将录音/演讲/会议/课程/访谈的语音转写稿，配合现成 PPTX/PDF/Word、i讯飞/飞书妙记录屏 MP4，或线下论坛手机随手拍的大屏 PPT 照片，通过极速稀疏抽帧、类扫描全能王多核拍屏透视矫正与画质还原（仅保留 PPT 画面）、2×2 高清批量视觉 OCR、秒级时间戳/语义对齐、高并发无损精校与五道零幻觉门禁完成图文互校与极简出版专刊级排版，支持 PDF 与原生带图 i讯飞云文档并发双出（按需输出 Word/Markdown），强制通过排印与保真双重审计及视觉抽检。当用户要求：录音转写整理成图文文档、飞书/i讯飞妙记录屏整理成实录、论坛拍的 PPT 照片配录音整理成文档、逐字稿配 PPT/照片排版、讯飞听见转写合并图片出 PDF 或云文档、长会议出如临现场般无损流畅的图文精校稿时使用。"
---

# 录音转写与妙记录屏图文排版（极速工程版 v5.3）

**第一原则（北极星）**：读者在阅读时必须获取到**几乎与在现场听会一样无损、流畅、零幻觉的精校逐字稿，并实现全量图文精准匹配**。所有工程提速均建立在不牺牲信息准确、原貌流畅与数据安全的前提下。

所有脚本位于 `<SKILL_DIR>/scripts/`（跨 Windows / macOS / Linux，零硬编码路径，脚本层零外网第三方 API 请求）。排版细则见 [references/typography-spec.md](references/typography-spec.md)。

---

## 第 0 步：模式路由与前置 10 秒防卡点预检

先按输入源自动分流，**绝不在权限/下载上盲试耗时间**：

| 输入模式 | 适用场景 | 默认交付形态 |
| --- | --- | --- |
| **标准静态课件模式** | 已有转写稿 + `.pptx` / `.pdf` / `.docx` / 已裁好的图片目录 | 默认仅 **PDF**（加 `--feishu-doc` / `--docx` / `--md` 增出） |
| **讯飞听见分享链接模式（`shareaudio`）** | 用户给出 `shareaudio.iflyrec.com/...audioId=SAT...` 分享链接（或 `SAT...` ID）+ 静态 PPT/照片 | 默认仅 **PDF**；`preprocess_transcript.py` 内置免登录直取器（`fetch_iflyrec_share.py`），**2 秒直出带词级时间戳的转写与音频直链**，直接传给 `--raw` 即可 |
| **论坛拍屏照片模式（`rectify_screen=True`）** | 线下论坛/峰会无 PPT 原稿，提供手机现场拍摄的大屏 PPT 照片目录 + 录音转写稿 | 默认仅 **PDF**（按需加 `--feishu-doc` 双出）；**默认仅保留 PPT 画面**，自动透视拉直、扫除色偏暗角、去连拍重复并剔除非 PPT 人物照 |
| **i讯飞 / 飞书妙记录屏模式（`minutes-video`）** | i讯飞/飞书妙记链接或本机已下载的 **录屏 `.mp4` + 导出转写稿 `.txt/.srt`** | **默认并发双出：出版级 PDF + 原生带图 i讯飞云文档** |

**开工前两项轻量预检**：
1. **Python 环境一键定位（严禁盲目 `pip install`）**：
   - 若默认 `python` 缺少 `fitz`/`PIL`/`av`，先跑 `python "<SKILL_DIR>/scripts/doctor.py"`（耗时 <0.5s），它会自动探测本机已装好完整依赖的 Python 解释器（`recommended_python`），直接切换使用，绝不浪费时间在内网受限环境试 `pip`。
2. **妙记录屏模式防踩坑前置**：
   - 先扫用户 `~/Downloads` 是否已存在对应 `.mp4` 与 `.txt`/`.srt`；
   - 若用户仅给了 i讯飞云文档/妙记链接，先用 `iflytek-feishu-api` 预检 OAuth 状态（`check_status.cjs`）。**注意：企业文件防泄密策略通常会拦截浏览器端自动导出妙记（HTTP 403）**——若发现无本地文件，直接一句话提示用户顺手在本机妙记客户端点击「下载视频（MP4）」+「导出文字记录（TXT，勾选说话人与时间戳）」存至下载目录（严禁绕过企业防泄密策略），拿到文件即全速起飞。
3. **封面信息与 Logo**：
   - 会议/活动名（`--event`）未明且 PPT 封面未标出时，用一句话确认；
   - 公司内部/专题学习会/高管报告保留默认官方横版 Logo；纯外部学者独立演讲传 `--logo none`。

---

## 第 1 步：核心极速工程引擎（v5.0 速度架构）

针对 2–4 小时重度会议录屏（1080p + 100+ 页 PPT + 6 万字逐字稿），v5.0 通过五项第一性原理架构把端到端处理时间压缩一个数量级：

1. **H.264 包能量单遍稀疏抽帧（`extract_video_slides.py`）**：
   - 零像素解码先扫 MP4 压缩包头（4 小时仅 **~1.5s**），锁定全部 I 帧 + P 帧局部能量尖峰（100% 召回含 3–4 秒快翻页在内的全部 PPT）；
   - 自动探测 16:9 共享屏幕裁切框（剥离侧边栏头像与左下角统一底色人名条），16 核单遍解码直出 `1280×720` 高质 JPEG（零二次解码），自动合并点击动画分步、剔除桌面/锁屏/PPT 编辑界面与手机投屏刷屏冗余，并并行拼出 `2×2` 全高清视觉识图拼图（`_vision_sheets/vision_sheet_XX.jpg`）。
2. **类扫描全能王多核极速拍屏矫正（`rectify_slides.py`，仅保留 PPT 画面）**：
   - 面向线下论坛手机斜拍 PPT 大屏照片（当用户提供现场拍屏照片或提到“论坛拍的 PPT 照片”时，**自动设 `rectify_screen=True`**）；
   - 按 EXIF 拍摄时间排序 + 16 核并行 1/2 尺标 DCT 极速解码 + 向量化多策略四角拟合（同时兼容白底、深蓝/黑底、暖色/红色底大屏与局部前排人头遮挡），单遍透视拉直为标准 16:9/4:3 高清 PPT，40 张 1200 万像素照片仅 **~5 秒**；
   - 极性自适应扫描级画质还原（亮底 PPT 做光照场拉平去暗角/蓝偏/黄偏且保护图表真彩；深底 PPT 做灰雾剥离提锐度）、连拍去重（保留最清晰一帧）、自动过滤纯人物/舞台非 PPT 照片，仅对极少数低置信度（`<0.78`）疑难照触发 1 轮并行视觉四角兜底，并直出 `2×2` 全高清视觉拼图接入批量 OCR。
3. **2×2 全高清批量视觉 OCR + 自动杂帧分拣**：
   - 每个并行 `flash` 子智能体仅需 **1 次 `read_file`** 即可同屏精读 4 页全高清 PPT，同步输出真相表文本、≤18 字图注与 `role_hint`（自动过滤重复目录页/纯“谢谢”尾页/杂帧；手机投屏或网页连续操作演示每段仅留 3–5 张关键结果页，其余标 `junk`），彻底省去人工翻看缩略图筛选耗时。
3. **秒级时间戳锁死对齐（`preprocess_transcript.py`）**：
   - 原生解析飞书/i讯飞妙记两行式导出稿（`说话人 HH:MM:SS\n正文`）；当录屏幻灯片与转写稿均带时间戳时，按秒级时间窗口严格单调锁死每页 PPT 落位（零文本猜测漂移）；无时间戳时自动回退 Viterbi 动态规划对齐。
4. **去长尾细粒度并发精校（`chunk_chars=1800`）**：
   - 缩小均衡分片消除多路并行“木桶长尾”，支持 `mode="verbatim"`（极高口语流畅度，默认）与 `mode="patch"`（紧凑差异补丁极速模式，输出 Token 降 8×，内置飞书妙记游离语气词规则，失败分片自动升档旗舰 `verbatim` 修复）；
   - `verify_and_assemble.py` 自动清洗双转义字面 `\n\n`，`audit_layout.py` 原生兼容中圆点零宽保护（`\u2060`）与多页长目录。
5. **PDF 编译审计 || i讯飞云文档高速并发双发（`publish_feishu_doc.cjs`）**：
   - 45 块批量创建 + 流式分波传图（每 ≤10 空图块即 3 路并发上传并 `replace_image`，彻底避开 `1770035` 空资源块上限，单篇稳发 150–200 全量高清图）+ 网络/限流自动重试；与 PDF 编译审计双线程并行执行。

---

## 第 2 步：一键执行路径

### 情况 A：Antigravity（一键 `run_workflow`）
```python
run_workflow(
    ScriptPath="<SKILL_DIR>/scripts/fast_workflow.py",
    Description="妙记录屏极速抽帧 + 并发精校 + PDF/i讯飞云文档双发",
    Args={
        "raw_path": "<原始转写稿路径（支持妙记TXT/SRT/DOCX/JSON）>",
        "video_source": "<妙记录屏.mp4路径（妙记模式填此项；静态图模式留空填 images_source）>",
        "images_source": "",         # 静态 PPTX/PDF/DOCX/图片或拍屏照片目录（也可直接传 .mp4）
        "rectify_screen": False,     # 线下论坛手机拍屏照片目录务必设 True（极速透视拉直+扫描增强+仅保留PPT）
        "work_dir": "<工作目录>",
        "pdf_out": "<输出PDF路径>",
        "title": "主标题",
        "event": "会议/论坛/活动名称（可选，显示在封面落款上方）",
        "speaker": "主讲人",
        "date": "2026年12月8日",
        "logo": "",                  # 外部独立嘉宾传 "none"
        "mode": "verbatim",          # 默认 verbatim（最佳如临现场流畅度）；追求极致速度可设 "patch"
        "chunk_chars": 1800,         # v5.0 细粒度均衡分片，消除并发长尾
        "feishu_doc": True,          # 妙记模式默认 True（同步并发发 i讯飞云文档）；静态模式默认 False
        "feishu_permission": "tenant_readable",  # tenant_readable | tenant_editable | closed
        "domain_glossary": "",       # 可选：补充已知人名/机构/专业术语真相表
        "video_start_sec": 0,        # 可选：跳过会前空等时段
        "video_end_sec": 0,          # 可选：截断会后空等时段（0=全片）
        "docx_out": "",
        "md_out": "",
        "no_parts": True,
        "toc": False
    }
)
```

### 情况 B：Claude Code / WorkBuddy / Codex（两段 CLI + 原生并发子代理）
1. **预处理（支持直接传 `shareaudio.iflyrec.com` URL、本地转写、静态 PPT 或录屏 MP4）**：
   ```bash
   python "<SKILL_DIR>/scripts/run_pipeline.py" --stage prep \
     --raw "<转写路径 或 shareaudio.iflyrec.com 分享链接>" --images "<PPTX/PDF/照片目录>" \
     --work-dir "<工作目录>" --speaker "<主讲人>" --chunk-chars 1800
   ```
   *(录屏模式将 `--images` 换成 `--video "<妙记录屏.mp4>"`；拍屏照片模式加 `--rectify-screen`。)*
2. **原生并发 OCR & 精校**：
   - 若存在 `vision_sheets`，先并行派发轻量视觉子代理 1 次 `read_file` 读 4 页拼图；
   - **并发与落盘铁律（非 `run_workflow` 平台）**：单批并发上限 **5** 个子代理（超量分批），每个代理必须把结果直接落盘 `*_out.json` 后才算完成（复用 [references/proofread-brief-template.md](references/proofread-brief-template.md)，专名表与数字真相表直接读 `work_plan.json` 的 `glossary`）；合稿前先跑 `run_pipeline.py --stage precheck --work-dir "<工作目录>"` 确认零漏块；
   - 结构规划支持子段级落标题（`before_para: "P047.2"`），严禁在逗号结尾段落后硬切章节。
3. **五道门禁 + 10 秒残余复核 + PDF/i讯飞云文档并发双发**：
   ```bash
   python "<SKILL_DIR>/scripts/run_pipeline.py" --stage assemble \
     --work-dir "<工作目录>" --pdf "<输出PDF路径>" \
     --title "<主标题>" --event "<会议名>" --speaker "<主讲人>" --date "<日期>"
   ```
   - 跑完后必看 `fidelity_report.json` 中的 `residual_anomalies`、`boundary_warnings`、`low_confidence_paragraphs` 与 `dropped_noise_log`；发现真实漏校或劈句直接用 `--micro-patches` 或微调补一轮即可。

### 排印与效率止损规则（强制遵守）
- **永不默认生成目录页**：即便是 200 页长文档也**不加正文目录页**（仅保留 PDF 侧边栏书签导航，开篇即正文；严禁自动传 `--toc`）；高密度图表死守 `166mm` 满版清晰度，仅纯文字过场页自动降高（`68mm`）；封底纯口号/致谢页默认跳过。
- **禁止无效微调留白**：166mm 满版图多字少时页面底部留白属物理必然，微调插图锚点只会此消彼长，严禁循环重跑 PDF 死磕留白。

---

## 五道零幻觉与保真门禁（强制执行）

1. **零遗漏与原貌门禁**：逐段核验 ID 完整与字数保留率（分片 `82%–118%`，单长段 `70%–132%`），完整保留讲者原貌与口语逻辑，绝不改写压缩；
2. **零幻觉数字溯源门禁**：正文出现的每一个数字必须溯源于原始录音或 PPT 真相表；
3. **流畅度与零噪声门禁**：清除时间戳、`讲话人1：`、游离语气词、双转义 `\n\n` 字面符与 AI 套话，确保中文引号闭合、无超长无标点病句；
4. **失败分片自动升档精修**：未通过门禁的分片自动定向升档旗舰模型附报错清单重修，合格分片零返工；
5. **100% 全量内容图单调对齐 + 排印审计**：时间戳锁死/Viterbi 单调对齐确保全部内容 PPT 无遗漏落位，强制通过 `audit_layout.py` 达到 `0 error(s) -> PASS`。

---

## 第 3 步：视觉抽检与精简交付

1. 用 `read_file` 打开 `.layout-preview/*.png` 核验封面、内页图文混排与尾页收束观感；如同步发布了 i讯飞云文档，核对返回 JSON 中 `verified_images == expected_images` 且无字面 `\n`。
2. **精简交付**：
   - 提供 `.pdf` 的 `file:///` 链接，及（启用 `--feishu-doc` 时）i讯飞云文档可点击链接；不附中间文件；
   - 附上**保真度与校对回执**（字数保留率、未核实数字数、全量配图数、核心 ASR 专名纠错清单、审计 `PASS` 状态与各阶段实际耗时）。
