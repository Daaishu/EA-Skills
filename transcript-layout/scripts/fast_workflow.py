#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Antigravity `run_workflow` parallel orchestrator for transcript-layout v4.1.

Cross-platform & portable (zero hardcoded user paths!):
  - Auto-discovers <SKILL_DIR>/scripts via args['scripts_dir'], env TRANSCRIPT_LAYOUT_SCRIPTS,
    or standard skill directories (~/.gemini/config/skills, ~/.claude/skills, ~/.agents/skills, ~/.workbuddy/skills).
  - Supports TWO proofreading modes:
      * mode="verbatim" (DEFAULT — highest "如临现场" fluency & punctuation polish on messy spoken ASR,
                         zero-hallucination 5-Gate verified, ~12x-15x faster than serial!)
      * mode="patch"    (Opt-in fast diff-only mode: workers return compact `{raw, fixed}` + `splits`,
                         ~35% faster in agent harnesses and ~8x fewer output tokens; best for already-clean
                         transcripts/SRTs or constrained harnesses; auto-escalates failing chunks to verbatim!)

Args dict:
  raw_path      : str   (required)
  images_source : str   (optional)
  work_dir      : str   (required)
  pdf_out       : str   (required)
  title         : str   (required)
  event         : str   (optional) Conference / forum / activity name for cover
  speaker       : str   (optional)
  date          : str   (optional)
  logo          : str   (optional) '' default horizontal logo | 'none' external speaker | custom path
  docx_out      : str   (optional)
  md_out        : str   (optional)
  mode          : str   (optional) 'verbatim' (default, best fluency) or 'patch' (opt-in fast diff)
  rectify_screen: bool  (optional)
  reverse_images: bool  (optional)
  skip_dividers : bool  (optional) default True
  chunk_chars   : int   (optional) default 3200
  scripts_dir   : str   (optional) explicit override for scripts directory
  theme         : str   (optional) 'archival' | 'slate'
  no_parts      : bool  (optional) default True
  toc           : bool  (optional) default False
"""

import glob
import json
import os
import shutil
import subprocess
import sys
import time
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


SKILL_SCRIPTS = resolve_scripts_dir(args.get("scripts_dir", ""))
SKILL_PYTHON = resolve_skill_python()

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

VISION_SCHEMA = {
    "type": "object",
    "properties": {"slide_index": {"type": "integer"}, "text": {"type": "string"}},
    "required": ["slide_index", "text"],
}


def run_py(script_name: str, cli_args: list[str]) -> str:
    cmd = [SKILL_PYTHON, str(SKILL_SCRIPTS / script_name)] + cli_args
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.returncode != 0:
        raise RuntimeError(f"{script_name} failed (exit {res.returncode}):\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}")
    return res.stdout.strip()


def _roster_hint(speaker: str, dominant_tag: str, speaker_roster: dict | None) -> str:
    if speaker_roster:
        rs = "；".join(f"`{k}`={v}" for k, v in speaker_roster.items())
        return f"（全文已核实发言人对照：{rs}；其余未列名提问人统一标 `现场提问`，严禁张冠李戴）"
    if dominant_tag and speaker:
        return f"（主讲人标签为 `{dominant_tag}`={speaker}；多人互动时请准确标明发言人）"
    return ""


def build_patch_prompt(chunk: dict, glossary: dict, speaker: str, dominant_tag: str, speaker_roster: dict) -> str:
    local_slides_txt = "\n".join(f"[Slide {s['slide_index']}] {s['text']}" for s in chunk.get("local_slides", [])) or "（本片无对应 PPT 文本）"
    paras_txt = "\n".join(f"{p['id']} (speaker={p['speaker'] or '主讲'}): {p['raw_text']}" for p in chunk["paragraphs"])
    gloss_terms = "、".join(glossary.get("english_terms", [])[:60])
    gloss_quotes = "、".join(glossary.get("quoted_terms", [])[:40])
    sp_hint = _roster_hint(speaker, dominant_tag, speaker_roster)

    return f"""你是顶级中文出版物精校编辑，正在极速校对 {speaker or '主讲人'} 逐字稿分片 {chunk['chunk_id']}。{sp_hint}

【核心机制：紧凑差异补丁（Patch Mode）—— 零幻觉、零遗漏、保留原话叙述习惯】
你不需要重抄未改动文本！只需对每个原始段落返回极简修改指令，由程序精确原地应用到原话上：
1. `edits`：仅列出需要修正的局部精确子串替换 `{{"raw":"原文精确子串","fixed":"修正后","reason":"简因"}}`：
   - 对照下方【本分片对应 PPT 原文】与【全局专名参考】，精准修正所有 ASR 同音错字、专有名词、人名、机构名、英文缩写、数字与明显不通顺的断句标点（`raw` 必须逐字出现在原段中，必要时带 2-4 字上下文保证唯一）；
   - 若某句过长（>200字无句号），在合适断句处用 `raw`/`fixed` 把逗号改为句号，确保读来流畅自然如临现场；
   - 严禁凭空编造原文或 PPT 中不存在的任何数字或事实，确保中文引号 `“”` 成对闭合。
2. `splits`：若某段超过 260 字，给出 1-2 处适合另起自然段的开头 6-10 字精确子串（无须分段则 `[]`）。
3. `speaker_label`：主讲人独白留空 `""`；仅当本段属于主持串场或多方互动问答切换发言人时填写（如 `"主持人"`、`"江帆书记"`、`"{speaker or '主讲人'}"`、`"现场提问"`）。
4. `drop_noise`：仅当 ≤15 字明显是话筒旁无关杂音插话（如“这个东西不行”）时设 `true`，其余全部 `false`，一个段落 ID 都不能漏。

【全局专名参考】英文/专名：{gloss_terms}；引号术语：{gloss_quotes}
【本分片对应 PPT 原文（真相源）】
{local_slides_txt}
【上文只读】{chunk.get('prev_context', '')}
【待校对原始段落】
{paras_txt}
【下文只读】{chunk.get('next_context', '')}

直接调用 finish 返回严格符合 JSON schema 的补丁（chunk_id="{chunk['chunk_id']}"）。"""


def build_verbatim_prompt(chunk: dict, glossary: dict, speaker: str, dominant_tag: str, speaker_roster: dict, retry_issues: list[str] | None = None) -> str:
    local_slides_txt = "\n".join(f"[Slide {s['slide_index']}] {s['text']}" for s in chunk.get("local_slides", [])) or "（本片无对应 PPT 文本）"
    paras_txt = "\n".join(f"{p['id']} (speaker={p['speaker'] or '主讲'}): {p['raw_text']}" for p in chunk["paragraphs"])
    gloss_terms = "、".join(glossary.get("english_terms", [])[:60])
    gloss_quotes = "、".join(glossary.get("quoted_terms", [])[:40])
    sp_hint = _roster_hint(speaker, dominant_tag, speaker_roster)
    retry_note = ("\n【上一轮自动化质量门禁未通过，请针对以下问题严格修复】\n" + "\n".join(f"- {iss}" for iss in retry_issues) + "\n") if retry_issues else ""

    return f"""你是顶级中文出版物精校编辑，正在逐段无损精校 {speaker or '主讲人'} 演讲逐字稿分片 {chunk['chunk_id']}。{sp_hint}
铁律：完整保留讲话人第一人称口语节奏、过渡衔接与原貌，绝不摘要压缩或编造任何未出现事实/数字；对照 PPT 修正 ASR 错字/专名/数字并记入 `edits`；仅清纯语气词与口吃重复、补准确标点、长段用 `\\n\\n` 自然分段；主讲人独白不加姓名，仅主持/问答切换时加 `**发言人：**`；≤15字旁人杂音设 `drop_noise:true`；禁 AI 套话与 LaTeX `$`。{retry_note}
【全局专名参考】英文/专名：{gloss_terms}；引号术语：{gloss_quotes}
【本分片对应 PPT 原文】
{local_slides_txt}
【上文只读】{chunk.get('prev_context', '')}
【待精校原始段落】
{paras_txt}
【下文只读】{chunk.get('next_context', '')}

直接调用 finish 返回严格符合 JSON schema 的结果（chunk_id="{chunk['chunk_id']}"）。"""


def build_structure_prompt(plan: dict, title: str) -> str:
    slides_summary = "\n".join(
        f"Slide {al['slide_index']:02d} | 建议锚点={al['dp_after_para']} (候选:{','.join(al['candidate_paras'])}) | 标题={al['slide_title']}"
        for al in plan.get("alignments", [])
    )
    paras_summary = "\n".join(
        f"{p['id']} [{p['speaker'] or '主讲'}] ({p['chars']}字): {p['head']}..."
        for p in plan.get("para_digest", [])
    )
    return f"""你是出版专刊总编，请为《{title}》规划 2-5 个一级标题(level=1)、精炼二级小节标题(level=2, ≤16字, 无编号前缀)以及全部 {plan['total_content_slides']} 张内容 PPT 的严格单调递增锚点（一张不能漏，`after_para` 严格单调不减，若第 1 张在录音开始前可填 `__START__`；图注 ≤20 字无句号无“如图所示”）。

【全部内容 PPT（共 {plan['total_content_slides']} 张，必须全部锚定）】
{slides_summary}
【全文段落索引（共 {plan['total_paragraphs']} 段）】
{paras_summary}

直接调用 finish 返回严格符合 JSON schema 的结果。"""


# ==================== Main Workflow ====================
t_all = time.perf_counter()

raw_path = args["raw_path"]
images_source = args.get("images_source", "")
work_dir = Path(args["work_dir"])
work_dir.mkdir(parents=True, exist_ok=True)
pdf_out = args["pdf_out"]
title = args["title"]
event = args.get("event", "")
speaker = args.get("speaker", "")
date_str = args.get("date", "")
logo = args.get("logo", "")
docx_out = args.get("docx_out", "")
md_out = args.get("md_out", "")
mode = args.get("mode", "verbatim")  # 'verbatim' (default, silky fluency) or 'patch' (opt-in fast diff)
rectify_screen = bool(args.get("rectify_screen", False))
reverse_images = bool(args.get("reverse_images", False))
skip_dividers = bool(args.get("skip_dividers", True))
chunk_chars = int(args.get("chunk_chars", 3200))
theme = args.get("theme", "archival")
no_parts = bool(args.get("no_parts", True))
include_toc = bool(args.get("toc", False))

phase("Phase 1: Cross-Platform Image Prep & Monotonic Alignment")
t1 = time.perf_counter()
images_dir = work_dir / "slides"
slides_text_json = images_dir / "slides_text.json"
vision_ocr_json = work_dir / "vision_ocr.json"

if images_source:
    prep_args = ["--source", images_source, "--output", str(images_dir)]
    if skip_dividers and Path(images_source).suffix.lower() in (".pdf", ".pptx", ".ppt"):
        prep_args.append("--skip-dividers")
    if rectify_screen:
        prep_args.append("--rectify-screen")
    if reverse_images:
        prep_args.append("--reverse")
    log(run_py("prepare_images.py", prep_args))

    st_meta = json.loads(slides_text_json.read_text(encoding="utf-8"))
    need_vis = [s for s in st_meta.get("slides", []) if s.get("needs_vision")]
    if need_vis:
        log(f"Running parallel Vision OCR on {len(need_vis)} image-only slide(s)...")
        vis_results = await parallel(
            need_vis,
            lambda s: agent(
                f"请用 read_file 查看图片 `{images_dir / s['filename']}`，完整准确抄录该页 PPT/照片上的全部文字、人名、专名与数字。调用 finish 返回 slide_index={s['index']} 与 text。",
                schema=VISION_SCHEMA,
                role=f"Slide {s['index']} OCR",
                type_name="research",
                model="flash",
            ),
        )
        vision_ocr_json.write_text(json.dumps({str(r["slide_index"]): r["text"] for r in vis_results}, ensure_ascii=False, indent=2), encoding="utf-8")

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
t1_s = time.perf_counter() - t1
log(f"Phase 1 finished in {t1_s:.2f}s ({plan['chunk_count']} chunks, {plan['total_content_slides']} slides, roster={plan.get('speaker_roster')})")

phase(f"Phase 2: Parallel Proofreading (mode={mode}) & Anchor Planning")
t2 = time.perf_counter()
cache_dir = work_dir / "cache"
cache_dir.mkdir(parents=True, exist_ok=True)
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
        last_err = None
        for attempt in range(2):
            try:
                res = await agent(
                    build_structure_prompt(plan, title),
                    schema=STRUCTURE_SCHEMA,
                    role="Structure & Slide Anchors" + (f" (retry {attempt})" if attempt else ""),
                    type_name="research",
                    model="flash",
                )
                cpath.write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
                return ("structure", res)
            except Exception as exc:
                last_err = exc
                log(f"Structure agent attempt {attempt + 1} failed: {exc}")
        raise last_err

    ch = payload
    cid = ch["chunk_id"]
    cpath = cache_dir / f"{cid}_{mode}.json"
    if cpath.is_file():
        try:
            return ("chunk", json.loads(cpath.read_text(encoding="utf-8")))
        except Exception:
            pass
    prompt = (
        build_patch_prompt(ch, plan["glossary"], speaker, plan.get("dominant_speaker_tag", ""), plan.get("speaker_roster", {}))
        if use_patch
        else build_verbatim_prompt(ch, plan["glossary"], speaker, plan.get("dominant_speaker_tag", ""), plan.get("speaker_roster", {}))
    )
    last_err = None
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
            last_err = exc
            log(f"Chunk {cid} attempt {attempt + 1} failed: {exc}")
    raise last_err


raw_results = await parallel(jobs, _run_job)
struct_out = next(val for kind, val in raw_results if kind == "structure")
chunks_by_id = {val["chunk_id"]: val for kind, val in raw_results if kind == "chunk"}
t2_s = time.perf_counter() - t2
log(f"Phase 2 finished in {t2_s:.2f}s")

phase("Phase 3: 5-Gate Zero-Hallucination Verification & Assembly")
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
    log(f"Escalating {len(failed_ids)} chunk(s) to full verbatim repair ('inherit'): {failed_ids}")
    issue_map = {cr["chunk_id"]: cr["issues"] for cr in frep.get("chunk_reports", [])}
    retry_chunks = [ch for ch in plan["chunks"] if ch["chunk_id"] in failed_ids]
    repaired = await parallel(
        retry_chunks,
        lambda ch: agent(
            build_verbatim_prompt(ch, plan["glossary"], speaker, plan.get("dominant_speaker_tag", ""), plan.get("speaker_roster", {}), retry_issues=issue_map.get(ch["chunk_id"], [])),
            schema=VERBATIM_CHUNK_SCHEMA,
            role=f"Repair {ch['chunk_id']} (inherit)",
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

t3_s = time.perf_counter() - t3
log(f"Phase 3 finished in {t3_s:.2f}s | retention={frep['overall_retention_pct']}% | passed={frep['overall_passed']}")

phase("Phase 4: PDF-First Build & Dual Audit")
t4 = time.perf_counter()
build_args = [
    "--markdown", str(transcript_md_path), "--pdf", pdf_out,
    "--title", title, "--theme", theme,
    "--fidelity-report", str(fidelity_report_path),
]
if images_source and images_dir.is_dir():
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

log(run_py("build_layout.py", build_args))
manifest_path = os.path.splitext(pdf_out)[0] + ".manifest.json"
log(run_py("audit_layout.py", ["--manifest", manifest_path, "--snapshots"]))
t4_s = time.perf_counter() - t4
t_total = time.perf_counter() - t_all

print(json.dumps({
    "pdf": pdf_out,
    "mode": mode,
    "timings_sec": {
        "phase1_prep": round(t1_s, 2),
        "phase2_parallel_proofread": round(t2_s, 2),
        "phase3_verify_assemble": round(t3_s, 2),
        "phase4_pdf_audit": round(t4_s, 2),
        "total": round(t_total, 2),
    },
    "fidelity": {
        "retention_pct": frep["overall_retention_pct"],
        "placed_slides": frep["placed_slides_count"],
        "expected_slides": frep["expected_slides_count"],
        "unverified_numbers": frep["unverified_numbers"],
        "failed_chunks": frep["failed_chunks"],
        "logged_edits": frep["total_logged_edits"],
    },
}, ensure_ascii=False, indent=2))
