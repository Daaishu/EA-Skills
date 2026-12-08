#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Antigravity `run_workflow` parallel orchestrator for transcript-layout v5.0.

v5.0 Extreme-Speed & Feishu-Minutes Engineering Upgrades:
  1. Native Screen-Recording Video Input (`images_source="*.mp4"` or `video_source="..."`):
       - Single-pass H.264 packet-energy sparse extractor (`extract_video_slides.py`)
       - Auto-detects 16:9 shared-screen viewport, removes sidebars & corner name pills,
         collapses click-by-click animations, and exports 1280x720 Q88 JPEGs + 2x2 Full-HD Vision Sheets.
  2. 2x2 Full-HD Batch Vision OCR + Auto-Role Classification (~5x faster OCR, zero manual QC sorting):
       - Each parallel `flash` agent reads ONE 2x2 Full-HD vision sheet (4 slides) in 1 single read_file turn
       - Extracts exact title/entities/numbers + crisp <=18-char caption + role_hint (content/divider/junk).
  3. Exact Second-Level Timestamp Alignment:
       - Automatically locks video slides to timestamped Feishu Minutes / SRT / TXT transcripts by second!
       - Falls back seamlessly to Viterbi monotonic DP for untimestamped transcripts or static PPTX/PDF decks.
  4. Tail-Free Parallel Proofreading (default `chunk_chars=1800`):
       - Smaller balanced shards eliminate the 3x straggler tail in `parallel(...)`
       - Supports `mode="verbatim"` (silky spoken fluency) and `mode="patch"` (turbo compact diff mode,
         auto-escalating any failing chunk to flagship `verbatim` repair!).
  5. Concurrent Dual Publishing (`feishu_doc=True`):
       - Runs Publication-Grade PDF Build + Dual Audit AND High-Speed iFlytek Cloud Doc Publish IN PARALLEL!
"""

import glob
import json
import os
import shutil
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path


def resolve_scripts_dir(explicit: str = "") -> Path:
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    env_dir = os.environ.get("TRANSCRIPT_LAYOUT_SCRIPTS", "")
    if env_dir:
        candidates.append(Path(env_dir))
    home = Path.home()
    for rel in (
        ".gemini/config/skills/transcript-layout/scripts",
        ".claude/skills/transcript-layout/scripts",
        ".agents/skills/transcript-layout/scripts",
        ".workbuddy/skills/transcript-layout/scripts",
    ):
        candidates.append(home / rel)
    for c in candidates:
        if (c / "build_layout.py").is_file():
            return c
    raise FileNotFoundError(f"Could not locate transcript-layout scripts dir in: {[str(c) for c in candidates]}")


def resolve_skill_python() -> str:
    candidates = [shutil.which("python"), shutil.which("python3"), sys.executable]
    local_app = os.environ.get("LOCALAPPDATA", "")
    if local_app:
        candidates.extend(sorted(glob.glob(os.path.join(local_app, "Programs", "Python", "Python*", "python.exe")), reverse=True))
    seen = set()
    for c in candidates:
        if not c or c in seen or not os.path.isfile(c):
            continue
        seen.add(c)
        try:
            r = subprocess.run([c, "-c", "import fitz, PIL"], capture_output=True, timeout=10)
            if r.returncode == 0:
                return c
        except Exception:
            continue
    return sys.executable


def resolve_node() -> str:
    cand = shutil.which("node")
    if cand:
        return cand
    wb = Path.home() / ".workbuddy" / "binaries" / "node" / "versions"
    if wb.is_dir():
        for exe in sorted(wb.glob("*/node.exe"), reverse=True):
            return str(exe)
    return "node"


SKILL_SCRIPTS = resolve_scripts_dir(args.get("scripts_dir", ""))
SKILL_PYTHON = resolve_skill_python()
VIDEO_EXTS = {".mp4", ".mkv", ".mov", ".avi", ".webm", ".m4v"}

VISION_QUAD_SCHEMA = {
    "type": "object",
    "properties": {
        "source": {"type": "string"},
        "is_ppt": {"type": "boolean"},
        "corners": {
            "type": "array",
            "items": {"type": "array", "items": {"type": "number"}},
        },
    },
    "required": ["source", "is_ppt", "corners"],
}

VISION_BATCH_SCHEMA = {
    "type": "object",
    "properties": {
        "slides": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "slide_index": {"type": "integer"},
                    "role_hint": {"type": "string", "enum": ["content", "divider", "junk"]},
                    "caption": {"type": "string"},
                    "text": {"type": "string"},
                },
                "required": ["slide_index", "role_hint", "caption", "text"],
            },
        }
    },
    "required": ["slides"],
}

PATCH_CHUNK_SCHEMA = {
    "type": "object",
    "properties": {
        "chunk_id": {"type": "string"},
        "paragraphs": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "string"},
                    "drop_noise": {"type": "boolean"},
                    "speaker_label": {"type": "string"},
                    "splits": {"type": "array", "items": {"type": "string"}},
                    "edits": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "raw": {"type": "string"},
                                "fixed": {"type": "string"},
                                "reason": {"type": "string"},
                            },
                            "required": ["raw", "fixed"],
                        },
                    },
                },
                "required": ["id", "edits"],
            },
        },
    },
    "required": ["chunk_id", "paragraphs"],
}

VERBATIM_CHUNK_SCHEMA = {
    "type": "object",
    "properties": {
        "chunk_id": {"type": "string"},
        "paragraphs": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "string"},
                    "text": {"type": "string"},
                    "drop_noise": {"type": "boolean"},
                    "edits": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "raw": {"type": "string"},
                                "fixed": {"type": "string"},
                                "reason": {"type": "string"},
                            },
                            "required": ["raw", "fixed"],
                        },
                    },
                },
                "required": ["id", "text"],
            },
        },
    },
    "required": ["chunk_id", "paragraphs"],
}

STRUCTURE_SCHEMA = {
    "type": "object",
    "properties": {
        "headings": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "before_para": {"type": "string"},
                    "level": {"type": "integer"},
                    "title": {"type": "string"},
                },
                "required": ["before_para", "level", "title"],
            },
        },
        "slide_anchors": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "slide_index": {"type": "integer"},
                    "after_para": {"type": "string"},
                    "caption": {"type": "string"},
                },
                "required": ["slide_index", "after_para", "caption"],
            },
        },
    },
    "required": ["headings", "slide_anchors"],
}

HEADINGS_ONLY_SCHEMA = {
    "type": "object",
    "properties": {
        "headings": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "before_para": {"type": "string"},
                    "level": {"type": "integer"},
                    "title": {"type": "string"},
                },
                "required": ["before_para", "level", "title"],
            },
        }
    },
    "required": ["headings"],
}

MICRO_SWEEP_SCHEMA = {
    "type": "object",
    "properties": {
        "patches": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "para_id": {"type": "string"},
                    "raw": {"type": "string"},
                    "fixed": {"type": "string"},
                },
                "required": ["para_id", "raw", "fixed"],
            },
        }
    },
    "required": ["patches"],
}


def run_py(script_name: str, cli_args: list[str]) -> str:
    cmd = [SKILL_PYTHON, str(SKILL_SCRIPTS / script_name)] + cli_args
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.returncode != 0:
        raise RuntimeError(f"{script_name} failed (exit {res.returncode}):\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}")
    return res.stdout.strip()


def run_feishu_publish(cli_args: list[str]) -> dict:
    cmd = [resolve_node(), str(SKILL_SCRIPTS / "publish_feishu_doc.cjs")] + cli_args
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.returncode != 0:
        raise RuntimeError(f"publish_feishu_doc.cjs failed (exit {res.returncode}):\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}")
    txt = res.stdout.strip()
    idx = txt.rfind("{")
    return json.loads(txt[idx:]) if idx >= 0 else {"raw": txt}


def _roster_hint(speaker: str, dominant_tag: str, speaker_roster: dict | None, domain_glossary: str = "") -> str:
    parts = []
    if speaker_roster:
        rs = "；".join(f"`{k}`={v}" for k, v in speaker_roster.items())
        parts.append(f"（全文已核实发言人对照：{rs}；其余未列名提问人统一标 `现场提问`，严禁张冠李戴）")
    elif dominant_tag and speaker:
        parts.append(f"（主讲人标签为 `{dominant_tag}`={speaker}；多人互动时请准确标明发言人）")
    if domain_glossary:
        parts.append(f"\n【补充领域/人名真相表】{domain_glossary}")
    return "".join(parts)


def build_patch_prompt(chunk: dict, glossary: dict, speaker: str, dominant_tag: str, speaker_roster: dict, domain_glossary: str = "") -> str:
    local_slides_txt = "\n".join(f"[Slide {s['slide_index']}] {s['text']}" for s in chunk.get("local_slides", [])) or "（本片无对应 PPT 文本）"
    paras_txt = "\n".join(f"{p['id']} (speaker={p['speaker'] or '主讲'}): {p['raw_text']}" for p in chunk["paragraphs"])
    gloss_terms = "、".join(glossary.get("english_terms", [])[:80])
    gloss_quotes = "、".join(glossary.get("quoted_terms", [])[:50])
    sp_hint = _roster_hint(speaker, dominant_tag, speaker_roster, domain_glossary)

    return f"""你是顶级中文出版物精校编辑，正在极速校对 {speaker or '主讲人'} 逐字稿分片 {chunk['chunk_id']}。{sp_hint}

【核心机制：紧凑差异补丁（Patch Mode）—— 极速零幻觉、零遗漏、保留原话叙述习惯】
无需重抄未改动文本！只需对每个原始段落返回极简修改指令，由程序精确原地应用到原话上：
1. `edits`：仅列出需要修正的局部精确子串替换 `{{"raw":"原文精确子串","fixed":"修正后","reason":"简因"}}`：
   - 对照下方【本分片对应 PPT 原文】与【全局专名参考】，精准修正所有 ASR 同音错字、人名、机构名、英文缩写、模型/论文名、数字与明显不通顺的断句标点（`raw` 必须逐字出现在原段中，必要时带 2-4 字上下文保证唯一）；
   - 若某句过长（>200字无句号），在合适断句处用 `raw`/`fixed` 把逗号改为句号；
   - 严禁凭空编造原文或 PPT 中不存在的任何数字或事实，确保中文引号 `“”` 成对闭合。
2. `splits`：若某段超过 260 字或段内切换发言人，给出 1-2 处适合另起自然段的开头 6-10 字精确子串（无须分段则 `[]`）。
3. `speaker_label`：主讲人独白留空 `""`；仅当本段属于主持串场或多方互动问答切换发言人时填写。
4. `drop_noise`：仅当 ≤40 字明显是话筒旁无关杂音/试麦/串音时设 `true`，其余全部 `false`，一个段落 ID 都不能漏。

【全局专名参考】英文/专名：{gloss_terms}；引号术语：{gloss_quotes}
【本分片对应 PPT 原文（真相源）】
{local_slides_txt}
【上文只读】{chunk.get('prev_context', '')}
【待校对原始段落】
{paras_txt}
【下文只读】{chunk.get('next_context', '')}

直接调用 finish 返回严格符合 JSON schema 的补丁（chunk_id="{chunk['chunk_id']}"）。"""


def build_verbatim_prompt(chunk: dict, glossary: dict, speaker: str, dominant_tag: str, speaker_roster: dict, domain_glossary: str = "", retry_issues: list[str] | None = None) -> str:
    local_slides_txt = "\n".join(f"[Slide {s['slide_index']}] {s['text']}" for s in chunk.get("local_slides", [])) or "（本片无对应 PPT 文本）"
    paras_txt = "\n".join(f"{p['id']} (speaker={p['speaker'] or '主讲'}): {p['raw_text']}" for p in chunk["paragraphs"])
    gloss_terms = "、".join(glossary.get("english_terms", [])[:80])
    gloss_quotes = "、".join(glossary.get("quoted_terms", [])[:50])
    sp_hint = _roster_hint(speaker, dominant_tag, speaker_roster, domain_glossary)
    retry_note = ("\n【上一轮自动化质量门禁未通过，请针对以下问题严格修复】\n" + "\n".join(f"- {iss}" for iss in retry_issues) + "\n") if retry_issues else ""

    return f"""你是顶级中文出版物精校编辑，正在逐段无损精校 {speaker or '主讲人'} 逐字稿分片 {chunk['chunk_id']}。{sp_hint}
铁律：完整保留讲话人第一人称口语节奏、过渡衔接与原貌，绝不摘要压缩或编造任何未出现事实/数字；对照 PPT 修正 ASR 错字/专名/数字并记入 `edits`；仅清纯语气词与口吃重复、补准确标点、长段或话题切换处用真实空行自然分段（严禁输出字面 `\\n`）；主讲人独白不加姓名，仅主持/问答切换时加 `**发言人：**`，若为嵌入演示视频连续对白请用 `> ` 引用块标注 `**【视频演示】**`；≤40字旁人杂音/串音设 `drop_noise:true`；禁 AI 套话与 LaTeX `$`。{retry_note}
【全局专名参考】英文/专名：{gloss_terms}；引号术语：{gloss_quotes}
【本分片对应 PPT 原文】
{local_slides_txt}
【上文只读】{chunk.get('prev_context', '')}
【待精校原始段落】
{paras_txt}
【下文只读】{chunk.get('next_context', '')}

直接调用 finish 返回严格符合 JSON schema 的结果（chunk_id="{chunk['chunk_id']}"）。"""


def build_structure_prompt(plan: dict, title: str, ts_locked: bool) -> str:
    slides_summary = "\n".join(
        f"Slide {al['slide_index']:03d} | 锚点={al['dp_after_para']} | 标题={al['slide_title']}"
        for al in plan.get("alignments", [])
    )
    paras_summary = "\n".join(
        f"{p['id']} [{p['speaker'] or '主讲'}] ({p['chars']}字): {p['head']}..."
        for p in plan.get("para_digest", [])
    )
    if ts_locked:
        return f"""你是出版专刊总编，请为《{title}》规划 2-6 个一级标题(level=1)与精炼二级小节标题(level=2, ≤16字, 无编号前缀)。全部 {plan['total_content_slides']} 张内容 PPT 已按录屏秒级时间戳精确锚定，你只需规划章节标题即可。

【PPT 落位概览】
{slides_summary}
【全文段落索引（共 {plan['total_paragraphs']} 段）】
{paras_summary}

直接调用 finish 返回严格符合 JSON schema 的 `headings`。"""

    return f"""你是出版专刊总编，请为《{title}》规划 2-6 个一级标题(level=1)、精炼二级小节标题(level=2, ≤16字, 无编号前缀)以及全部 {plan['total_content_slides']} 张内容 PPT 的严格单调递增锚点（一张不能漏，`after_para` 严格单调不减，若第 1 张在录音开始前可填 `__START__`；图注 ≤18 字无句号无“如图所示”）。

【全部内容 PPT（共 {plan['total_content_slides']} 张，必须全部锚定）】
{slides_summary}
【全文段落索引（共 {plan['total_paragraphs']} 段）】
{paras_summary}

直接调用 finish 返回严格符合 JSON schema 的结果。"""


# ==================== Main Workflow ====================
t_all = time.perf_counter()

raw_path = args["raw_path"]
video_source = args.get("video_source", "")
images_source = args.get("images_source", "")
if not video_source and images_source and Path(images_source).suffix.lower() in VIDEO_EXTS:
    video_source = images_source
    images_source = ""

work_dir = Path(args["work_dir"])
work_dir.mkdir(parents=True, exist_ok=True)
cache_dir = work_dir / "cache"
cache_dir.mkdir(parents=True, exist_ok=True)

pdf_out = args["pdf_out"]
title = args["title"]
event = args.get("event", "")
speaker = args.get("speaker", "")
date_str = args.get("date", "")
logo = args.get("logo", "")
docx_out = args.get("docx_out", "")
md_out = args.get("md_out", "")
mode = args.get("mode", "verbatim")            # 'verbatim' or 'patch' (turbo diff mode)
rectify_screen = bool(args.get("rectify_screen", False))
reverse_images = bool(args.get("reverse_images", False))
skip_dividers = bool(args.get("skip_dividers", True))
chunk_chars = int(args.get("chunk_chars", 1800))  # v5.0: smaller balanced shards kill 3x straggler tail!
theme = args.get("theme", "archival")
no_parts = bool(args.get("no_parts", True))
include_toc = bool(args.get("toc", False))
no_toc = bool(args.get("no_toc", False))
domain_glossary = args.get("domain_glossary", "")
video_start_sec = float(args.get("video_start_sec", 0.0))
video_end_sec = float(args.get("video_end_sec", 0.0))
video_crop = args.get("video_crop", "")
# Feishu / iFlytek Cloud Doc dual publish (defaults ON automatically in Feishu Minutes video mode!)
feishu_doc = bool(args.get("feishu_doc", bool(video_source)))
feishu_permission = args.get("feishu_permission", "tenant_readable")
feishu_folder_token = args.get("feishu_folder_token", "")
feishu_header = args.get("feishu_header", "")

phase("Phase 1: Sparse Slide Prep, 2x2 HD Vision OCR & Timestamp/DP Alignment")
t1 = time.perf_counter()
images_dir = work_dir / "slides"
slides_text_json = images_dir / "slides_text.json"
vision_ocr_json = work_dir / "vision_ocr.json"

if video_source:
    ext_args = ["--video", video_source, "--output", str(images_dir)]
    if video_start_sec > 0:
        ext_args += ["--start-sec", str(video_start_sec)]
    if video_end_sec > 0:
        ext_args += ["--end-sec", str(video_end_sec)]
    if video_crop:
        ext_args += ["--crop", video_crop]
    log(run_py("extract_video_slides.py", ext_args))
elif images_source:
    src_p = Path(images_source)
    is_photo_src = src_p.is_dir() or src_p.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp", ".bmp")
    if rectify_screen and is_photo_src:
        # v5.1 CamScanner-grade multi-core forum PPT photo rectifier (PPT-only + burst dedup + 2x2 vision sheets)
        rec_args = ["--source", images_source, "--output", str(images_dir)]
        if reverse_images:
            rec_args.append("--reverse")
        log(run_py("rectify_slides.py", rec_args))
        # Tier-2 Parallel Vision 4-corner refinement ONLY for low-confidence (<0.78) edge-case photos!
        if slides_text_json.is_file():
            st_pre = json.loads(slides_text_json.read_text(encoding="utf-8"))
            need_q = st_pre.get("needs_vision_quad", [])
            if need_q:
                log(f"Running Tier-2 parallel Vision 4-corner refinement on {len(need_q)} low-confidence photo(s)...")
                q_res = await parallel(
                    need_q,
                    lambda item: agent(
                        f"请用 read_file 查看现场照片 `{item['source']}`：\n"
                        f"1. 如果画面中不包含清晰的演讲 PPT / 投影大屏（例如纯人物照、观众席或舞台远景），设 `is_ppt: false, corners: []`；\n"
                        f"2. 如果包含 PPT 大屏，设 `is_ppt: true`，并按【左上、右上、右下、左下】顺序给出 PPT 画面四个角点在整张图中的 0-100 百分比坐标 `[[x1,y1],[x2,y2],[x3,y3],[x4,y4]]`（只框 PPT 画面本身，不含周围黑场或舞台）。\n"
                        f"调用 finish 返回 JSON（source=\"{item['source']}\"）。",
                        schema=VISION_QUAD_SCHEMA,
                        role=f"Rectify Quad ({item['filename']})",
                        type_name="research",
                        model="flash",
                    ),
                )
                corners_path = work_dir / "vision_corners.json"
                corners_path.write_text(json.dumps(q_res, ensure_ascii=False, indent=2), encoding="utf-8")
                log(run_py("rectify_slides.py", ["--source", images_source, "--output", str(images_dir), "--apply-corners", str(corners_path)]))
    else:
        prep_args = ["--source", images_source, "--output", str(images_dir)]
        if skip_dividers and src_p.suffix.lower() in (".pdf", ".pptx", ".ppt"):
            prep_args.append("--skip-dividers")
        if rectify_screen:
            prep_args.append("--rectify-screen")
        if reverse_images:
            prep_args.append("--reverse")
        log(run_py("prepare_images.py", prep_args))

if slides_text_json.is_file():
    st_meta = json.loads(slides_text_json.read_text(encoding="utf-8"))
    slides_list = st_meta.get("slides", [])
    vis_sheets = st_meta.get("vision_sheets", [])
    need_vis = [s for s in slides_list if s.get("needs_vision")]

    if need_vis and vis_sheets:
        # v5.0 Turbo 2x2 Full-HD Sheet OCR: 1 single read_file call reads 4 full-HD slides + auto-classifies dividers/junk!
        log(f"Running 2x2 Full-HD batch Vision OCR across {len(vis_sheets)} sheets ({len(need_vis)} slides)...")
        sheet_jobs = []
        for b_idx, sheet_path in enumerate(vis_sheets, 1):
            batch = slides_list[(b_idx - 1) * 4 : b_idx * 4]
            if batch:
                sheet_jobs.append((b_idx, sheet_path, batch))

        async def _ocr_sheet(job):
            b_idx, sheet_path, batch = job
            cpath = cache_dir / f"vsheet_{b_idx:02d}.json"
            if cpath.is_file():
                try:
                    return json.loads(cpath.read_text(encoding="utf-8"))
                except Exception:
                    pass
            ids_str = ", ".join(str(s["index"]) for s in batch)
            prompt = f"""请用 `read_file` 查看 2×2 高清拼图 `{sheet_path}`（内含编号为 {ids_str} 的 {len(batch)} 张会议 PPT 画面，每格左上角标有 SLIDE 编号）。
对每一张画面返回：
1. `slide_index`：对应整数编号；
2. `role_hint`：
   - `"content"`：有实质内容的演示页/图表页/关键现场演示页/各讲者报告封面页；
   - `"divider"`：纯重复目录页、纯章节号过场页或纯“谢谢/Thanks”尾页；
   - `"junk"`：纯桌面壁纸、锁屏、PPT编辑界面过渡、黑屏、非PPT的纯现场人物/观众照片，或与相邻页完全重复的冗余帧；
3. `caption`：精炼中文图注（≤18字，无句号、无“如图所示”）；
4. `text`：完整准确提取画面上所有标题、要点、人名、机构名、英文术语/论文名/模型名与所有数字/百分比。

仅需 1 次 read_file 后直接调用 finish 返回严格符合 JSON schema 的结果。"""
            for attempt in range(2):
                try:
                    res = await agent(
                        prompt,
                        schema=VISION_BATCH_SCHEMA,
                        role=f"OCR Sheet {b_idx:02d} (S{batch[0]['index']:03d}-S{batch[-1]['index']:03d})",
                        type_name="research",
                        model="flash",
                    )
                    cpath.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
                    return res
                except Exception as exc:
                    if attempt == 1:
                        raise
                    log(f"OCR Sheet {b_idx:02d} retry: {exc}")

        vis_results = await parallel(sheet_jobs, _ocr_sheet)
        ocr_map = {}
        for r in vis_results:
            for item in r.get("slides", []):
                ocr_map[int(item["slide_index"])] = item

        # Merge OCR text, caption & auto-classified role_hint back into slides_text.json!
        kept_slides = []
        for s in slides_list:
            info = ocr_map.get(int(s["index"]), {})
            role = info.get("role_hint", "content")
            if skip_dividers and role in ("divider", "junk"):
                s["role_hint"] = role
                continue
            s["role_hint"] = "content"
            s["caption"] = (info.get("caption") or "").strip()
            s["text"] = (info.get("text") or "").strip()
            s["char_count"] = len(s["text"])
            s["needs_vision"] = False
            kept_slides.append(s)

        # Renumber clean content slides contiguously (1..K) and copy into slides_clean/ so build_layout indices stay 1..K!
        clean_dir = work_dir / "slides_clean"
        clean_dir.mkdir(parents=True, exist_ok=True)
        for p in clean_dir.glob("*"):
            if p.is_file():
                p.unlink()
        for new_i, s in enumerate(kept_slides, 1):
            src_f = images_dir / s["filename"]
            dst_name = f"slide_{new_i:03d}{src_f.suffix}"
            shutil.copy2(src_f, clean_dir / dst_name)
            s["orig_index"] = s["index"]
            s["index"] = new_i
            s["filename"] = dst_name
        st_meta["slides"] = kept_slides
        st_meta["total_slides"] = len(kept_slides)
        slides_text_json = clean_dir / "slides_text.json"
        slides_text_json.write_text(json.dumps(st_meta, ensure_ascii=False, indent=2), encoding="utf-8")
        images_dir = clean_dir
        log(f"Auto-curated {len(kept_slides)}/{len(slides_list)} genuine content slides via 2x2 Vision OCR")

    elif need_vis:
        # Static image folder without 2x2 sheets: batch 4 per agent
        log(f"Running parallel Vision OCR on {len(need_vis)} image-only slide(s)...")
        batches = [need_vis[i : i + 4] for i in range(0, len(need_vis), 4)]
        vis_results = await parallel(
            batches,
            lambda b: agent(
                "请用 read_file 查看以下图片并提取全部文字、专名与数字：\n"
                + "\n".join(f"- Slide {s['index']}: `{images_dir / s['filename']}`" for s in b)
                + "\n调用 finish 返回 JSON。",
                schema=VISION_BATCH_SCHEMA,
                role=f"OCR S{b[0]['index']}-S{b[-1]['index']}",
                type_name="research",
                model="flash",
            ),
        )
        vmap = {}
        for r in vis_results:
            for item in r.get("slides", []):
                vmap[str(item["slide_index"])] = item.get("text", "")
        vision_ocr_json.write_text(json.dumps(vmap, ensure_ascii=False, indent=2), encoding="utf-8")

work_plan_path = work_dir / "work_plan.json"
pre_args = ["--raw", raw_path, "--out", str(work_plan_path), "--chunk-chars", str(chunk_chars)]
if speaker:
    pre_args += ["--speaker", speaker]
if slides_text_json.is_file():
    pre_args += ["--slides-text", str(slides_text_json)]
if vision_ocr_json.is_file():
    pre_args += ["--vision-ocr", str(vision_ocr_json)]
log(run_py("preprocess_transcript.py", pre_args))
plan = json.loads(work_plan_path.read_text(encoding="utf-8"))
ts_locked = plan.get("alignment_mode") == "timestamp"
t1_s = time.perf_counter() - t1
log(f"Phase 1 finished in {t1_s:.2f}s ({plan['chunk_count']} chunks, {plan['total_content_slides']} slides, align={plan.get('alignment_mode')})")

phase(f"Phase 2: Parallel Proofreading (mode={mode}, {plan['chunk_count']} shards) & Headings")
t2 = time.perf_counter()
jobs = [("structure", None)] + [("chunk", ch) for ch in plan["chunks"]]
use_patch = (mode == "patch")


async def _run_job(item):
    kind, payload = item
    if kind == "structure":
        cpath = cache_dir / "structure.json"
        if cpath.is_file():
            try:
                return ("structure", json.loads(cpath.read_text(encoding="utf-8")))
            except Exception:
                pass
        for attempt in range(2):
            try:
                res = await agent(
                    build_structure_prompt(plan, title, ts_locked),
                    schema=HEADINGS_ONLY_SCHEMA if ts_locked else STRUCTURE_SCHEMA,
                    role="Headings & Anchors" + (f" r{attempt}" if attempt else ""),
                    type_name="research",
                    model="flash",
                )
                if ts_locked:
                    res["slide_anchors"] = [
                        {
                            "slide_index": al["slide_index"],
                            "after_para": al["dp_after_para"],
                            "caption": al["slide_title"][:24],
                        }
                        for al in plan.get("alignments", [])
                    ]
                cpath.write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
                return ("structure", res)
            except Exception as exc:
                if attempt == 1:
                    raise
                log(f"Structure retry: {exc}")

    ch = payload
    cid = ch["chunk_id"]
    cpath = cache_dir / f"{cid}_{mode}.json"
    if cpath.is_file():
        try:
            return ("chunk", json.loads(cpath.read_text(encoding="utf-8")))
        except Exception:
            pass
    prompt = (
        build_patch_prompt(ch, plan["glossary"], speaker, plan.get("dominant_speaker_tag", ""), plan.get("speaker_roster", {}), domain_glossary)
        if use_patch
        else build_verbatim_prompt(ch, plan["glossary"], speaker, plan.get("dominant_speaker_tag", ""), plan.get("speaker_roster", {}), domain_glossary)
    )
    for attempt in range(2):
        try:
            res = await agent(
                prompt,
                schema=PATCH_CHUNK_SCHEMA if use_patch else VERBATIM_CHUNK_SCHEMA,
                role=f"{'Patch' if use_patch else 'Proofread'} {cid} ({ch['para_range'][0]}-{ch['para_range'][1]})" + (f" r{attempt}" if attempt else ""),
                type_name="research",
                model="flash",
            )
            cpath.write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
            return ("chunk", res)
        except Exception as exc:
            if attempt == 1:
                raise
            log(f"Chunk {cid} retry: {exc}")


raw_results = await parallel(jobs, _run_job)
struct_out = next(val for kind, val in raw_results if kind == "structure")
chunks_by_id = {val["chunk_id"]: val for kind, val in raw_results if kind == "chunk"}
t2_s = time.perf_counter() - t2
log(f"Phase 2 finished in {t2_s:.2f}s")

phase("Phase 3: 5-Gate Zero-Hallucination Verification & Auto-Escalated Repair")
t3 = time.perf_counter()
chunks_out_path = work_dir / "chunks_out.json"
struct_out_path = work_dir / "structure_out.json"
transcript_md_path = work_dir / "transcript.md"
fidelity_report_path = work_dir / "fidelity_report.json"

ordered_chunks_out = [chunks_by_id[ch["chunk_id"]] for ch in plan["chunks"] if ch["chunk_id"] in chunks_by_id]
chunks_out_path.write_text(json.dumps(ordered_chunks_out, ensure_ascii=False, indent=2), encoding="utf-8")
struct_out_path.write_text(json.dumps(struct_out, ensure_ascii=False, indent=2), encoding="utf-8")

log(run_py("verify_and_assemble.py", [
    "--plan", str(work_plan_path), "--chunks-out", str(chunks_out_path),
    "--structure-out", str(struct_out_path), "--out-md", str(transcript_md_path),
    "--out-report", str(fidelity_report_path),
]))
frep = json.loads(fidelity_report_path.read_text(encoding="utf-8"))
failed_ids = frep.get("failed_chunks", [])

if failed_ids:
    log(f"Escalating {len(failed_ids)} chunk(s) to flagship verbatim repair ('inherit'): {failed_ids}")
    issue_map = {cr["chunk_id"]: cr["issues"] for cr in frep.get("chunk_reports", [])}
    retry_chunks = [ch for ch in plan["chunks"] if ch["chunk_id"] in failed_ids]
    repaired = await parallel(
        retry_chunks,
        lambda ch: agent(
            build_verbatim_prompt(ch, plan["glossary"], speaker, plan.get("dominant_speaker_tag", ""), plan.get("speaker_roster", {}), domain_glossary, retry_issues=issue_map.get(ch["chunk_id"], [])),
            schema=VERBATIM_CHUNK_SCHEMA,
            role=f"Repair {ch['chunk_id']} (flagship)",
            type_name="research",
            model="inherit",
        ),
    )
    for r in repaired:
        chunks_by_id[r["chunk_id"]] = r
    ordered_chunks_out = [chunks_by_id[ch["chunk_id"]] for ch in plan["chunks"] if ch["chunk_id"] in chunks_by_id]
    chunks_out_path.write_text(json.dumps(ordered_chunks_out, ensure_ascii=False, indent=2), encoding="utf-8")
    log(run_py("verify_and_assemble.py", [
        "--plan", str(work_plan_path), "--chunks-out", str(chunks_out_path),
        "--structure-out", str(struct_out_path), "--out-md", str(transcript_md_path),
        "--out-report", str(fidelity_report_path),
    ]))
    frep = json.loads(fidelity_report_path.read_text(encoding="utf-8"))

# Layer 2 conditional ultra-fast micro-patch sweep (~2-3s ONLY when Layer 1B detects residual anomalies or low-conf glitches; 0s if clean!)
anomalies = list(frep.get("residual_anomalies", []))
for lc in frep.get("low_confidence_paragraphs", [])[:6]:
    anomalies.append({"para_id": lc["para_id"], "token": ",".join(lc.get("reasons", [])), "snippet": lc.get("snippet", "")})
if anomalies:
    log(f"Running Layer-2 ultra-fast micro-patch sweep on {len(anomalies)} residual anomaly snippet(s)...")
    gloss_terms = "、".join(plan.get("glossary", {}).get("english_terms", [])[:80])
    anom_lines = "\n".join(
        f"- [{a['para_id']}] 可疑词=`{a['token']}` | 上下文: “{a['snippet']}”"
        for a in anomalies
    )
    sweep_prompt = f"""你是中文出版终审校对，请极速复核以下 {len(anomalies)} 处程序扫描出的可疑语音识别残渣（仅返回确属错误需要修正的微补丁；若原词正确则跳过不返回）：
- `raw` 必须是上下文中逐字出现的短子串（可带 2-4 字上下文保证唯一）；
- `fixed` 为修正后的正确专名或表述；绝不编造数字或改写正常口语。
【PPT/全局英文专名参考】{gloss_terms}
{f'【补充领域真相表】{domain_glossary}' if domain_glossary else ''}
【待复核可疑片段】
{anom_lines}

直接调用 finish 返回精简 JSON patches。"""
    sweep_res = await agent(
        sweep_prompt,
        schema=MICRO_SWEEP_SCHEMA,
        role=f"Micro-Patch Sweep ({len(anomalies)} items)",
        type_name="research",
        model="flash",
    )
    micro_patches_path = work_dir / "micro_patches.json"
    micro_patches_path.write_text(json.dumps(sweep_res, ensure_ascii=False, indent=2), encoding="utf-8")
    if sweep_res.get("patches"):
        log(run_py("verify_and_assemble.py", [
            "--plan", str(work_plan_path), "--chunks-out", str(chunks_out_path),
            "--structure-out", str(struct_out_path), "--out-md", str(transcript_md_path),
            "--out-report", str(fidelity_report_path), "--micro-patches", str(micro_patches_path),
        ]))
        frep = json.loads(fidelity_report_path.read_text(encoding="utf-8"))

t3_s = time.perf_counter() - t3
log(f"Phase 3 finished in {t3_s:.2f}s | retention={frep['overall_retention_pct']}% | passed={frep['overall_passed']}")

phase("Phase 4: Concurrent Dual Publish (Monograph PDF + Audit || iFlytek Cloud Doc)")
t4 = time.perf_counter()

build_args = [
    "--markdown", str(transcript_md_path), "--pdf", pdf_out,
    "--title", title, "--theme", theme,
    "--fidelity-report", str(fidelity_report_path),
]
if images_dir.is_dir() and any(images_dir.iterdir()):
    build_args += ["--images", str(images_dir)]
if event:
    build_args += ["--event", event]
if speaker:
    build_args += ["--speaker", speaker]
if date_str:
    build_args += ["--date", date_str]
if logo:
    build_args += ["--logo", logo]
if docx_out:
    build_args += ["--docx", docx_out]
if md_out:
    build_args += ["--md", md_out]
if no_parts:
    build_args.append("--no-parts")
if include_toc:
    build_args.append("--toc")

manifest_path = os.path.splitext(pdf_out)[0] + ".manifest.json"
feishu_meta_out = str(work_dir / "feishu_doc_result.json")


def _do_pdf_and_audit():
    o1 = run_py("build_layout.py", build_args)
    o2 = run_py("audit_layout.py", ["--manifest", manifest_path, "--snapshots"])
    return o1 + "\n" + o2


def _do_feishu():
    fargs = [
        "--markdown", str(transcript_md_path),
        "--title", f"{title}——{event}" if event else title,
        "--fidelity", str(fidelity_report_path),
        "--permission", feishu_permission,
        "--out", feishu_meta_out,
    ]
    if images_dir.is_dir() and any(images_dir.iterdir()):
        fargs += ["--images", str(images_dir)]
    hdr = feishu_header or " ｜ ".join(x for x in (date_str, speaker, event) if x)
    if hdr:
        fargs += ["--header", hdr]
    if feishu_folder_token:
        fargs += ["--folder-token", feishu_folder_token]
    return run_feishu_publish(fargs)


feishu_result = None
if feishu_doc:
    with ThreadPoolExecutor(max_workers=2) as ex:
        fut_pdf = ex.submit(_do_pdf_and_audit)
        fut_doc = ex.submit(_do_feishu)
        log(fut_pdf.result())
        feishu_result = fut_doc.result()
else:
    log(_do_pdf_and_audit())

t4_s = time.perf_counter() - t4
t_total = time.perf_counter() - t_all

print(json.dumps({
    "version": "5.0",
    "pdf": pdf_out,
    "feishu_doc": feishu_result,
    "mode": mode,
    "alignment_mode": plan.get("alignment_mode"),
    "timings_sec": {
        "phase1_prep_ocr_align": round(t1_s, 2),
        "phase2_parallel_proofread": round(t2_s, 2),
        "phase3_verify_assemble": round(t3_s, 2),
        "phase4_dual_publish_audit": round(t4_s, 2),
        "total": round(t_total, 2),
    },
    "fidelity": {
        "passed": frep["overall_passed"],
        "retention_pct": frep["overall_retention_pct"],
        "placed_slides": frep["placed_slides_count"],
        "expected_slides": frep["expected_slides_count"],
        "unverified_numbers": frep["unverified_numbers"],
        "failed_chunks": frep["failed_chunks"],
        "logged_edits": frep["total_logged_edits"],
    },
}, ensure_ascii=False, indent=2))
