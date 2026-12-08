#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cross-Platform Stage CLI (`--stage prep` / `--stage assemble`) for transcript-layout v5.0.

Supports BOTH static slides (PPTX/PDF/DOCX/images) AND iFlytek/Feishu Minutes screen recordings
(`--video meeting.mp4` + timestamped `.txt`/`.srt`) with concurrent PDF + iFlytek Cloud Doc dual publish.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import List

SCRIPTS_DIR = Path(__file__).resolve().parent
VIDEO_EXTS = {".mp4", ".mkv", ".mov", ".avi", ".webm", ".m4v"}


def run_py(script: str, cli_args: List[str]) -> str:
    res = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / script)] + cli_args,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if res.returncode != 0:
        raise RuntimeError(f"{script} failed:\n{res.stdout}\n{res.stderr}")
    return res.stdout.strip()


def run_feishu(cli_args: List[str]) -> str:
    node = shutil.which("node") or "node"
    res = subprocess.run(
        [node, str(SCRIPTS_DIR / "publish_feishu_doc.cjs")] + cli_args,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if res.returncode != 0:
        raise RuntimeError(f"publish_feishu_doc.cjs failed:\n{res.stdout}\n{res.stderr}")
    return res.stdout.strip()


def main():
    t_all = time.perf_counter()
    ap = argparse.ArgumentParser(description="Cross-platform stage runner (prep / assemble) for transcript-layout v5.0")
    ap.add_argument("--stage", required=True, choices=["prep", "precheck", "assemble"])
    ap.add_argument("--raw", default="", help="Raw transcript path (.txt/.docx/.md/.srt/.json) OR shareaudio.iflyrec.com URL / SAT... ID")
    ap.add_argument("--video", default="", help="Screen-recording video (.mp4/.mkv/.mov) for Feishu Minutes mode")
    ap.add_argument("--video-start-sec", type=float, default=0.0)
    ap.add_argument("--video-end-sec", type=float, default=0.0)
    ap.add_argument("--video-crop", default="", help="Optional manual viewport crop 'x1,y1,w,h'")
    ap.add_argument("--images", default="", help="PPTX / PDF / DOCX / image folder (or video file)")
    ap.add_argument("--work-dir", required=True)
    ap.add_argument("--pdf", default="", help="Output PDF path (required for --stage assemble)")
    ap.add_argument("--title", default="", help="Document title (required for --stage assemble)")
    ap.add_argument("--event", default="")
    ap.add_argument("--speaker", default="")
    ap.add_argument("--date", default="")
    ap.add_argument("--logo", default="")
    ap.add_argument("--docx", default="")
    ap.add_argument("--md", default="")
    ap.add_argument("--feishu-doc", action="store_true", help="Concurrently publish illustrated iFlytek Cloud Doc")
    ap.add_argument("--feishu-permission", default="tenant_readable")
    ap.add_argument("--feishu-folder-token", default="")
    ap.add_argument("--feishu-header", default="")
    ap.add_argument("--chunk-chars", type=int, default=1800)
    ap.add_argument("--rectify-screen", action="store_true")
    ap.add_argument("--reverse-images", action="store_true")
    ap.add_argument("--keep-dividers", action="store_true")
    ap.add_argument("--speaker-map", default="", help="Optional range->speaker map passed to verify_and_assemble.py")
    ap.add_argument("--theme", default="archival")
    ap.add_argument("--toc", action="store_true")
    ap.add_argument("--no-toc", action="store_true")
    args = ap.parse_args()

    work = Path(args.work_dir)
    work.mkdir(parents=True, exist_ok=True)
    slides_dir = work / "slides_clean" if (work / "slides_clean").is_dir() else (work / "slides")
    slides_text = slides_dir / "slides_text.json"
    vision_ocr = work / "vision_ocr.json"
    plan_path = work / "work_plan.json"
    chunks_out_path = work / "chunks_out.json"
    struct_out_path = work / "structure_out.json"
    transcript_md = work / "transcript.md"
    fidelity_report = work / "fidelity_report.json"

    video_src = args.video
    images_src = args.images
    if not video_src and images_src and Path(images_src).suffix.lower() in VIDEO_EXTS:
        video_src, images_src = images_src, ""

    if args.stage == "precheck":
        if not plan_path.is_file():
            raise SystemExit(f"PRECHECK FAIL: missing {plan_path}")
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
        # Auto-discover chunks_out.json or agents/*_out.json
        sources = []
        if chunks_out_path.is_file():
            data = json.loads(chunks_out_path.read_text(encoding="utf-8"))
            sources = data if isinstance(data, list) else data.get("chunks", [])
        elif (work / "agents").is_dir():
            for fp in sorted((work / "agents").glob("*_out.json")):
                d = json.loads(fp.read_text(encoding="utf-8"))
                sources.extend(d if isinstance(d, list) else d.get("chunks", []))
        got_chunks = {c.get("chunk_id"): c for c in sources if isinstance(c, dict) and c.get("chunk_id")}
        missing_chunks = []
        missing_paras = []
        zero_edit_chunks = []
        for ch in plan.get("chunks", []):
            cid = ch["chunk_id"]
            if cid not in got_chunks:
                missing_chunks.append(cid)
                continue
            got_pids = {p.get("id") for p in got_chunks[cid].get("paragraphs", []) if isinstance(p, dict)}
            miss_p = [p["id"] for p in ch["paragraphs"] if p["id"] not in got_pids]
            if miss_p:
                missing_paras.append(f"{cid}:{','.join(miss_p[:5])}")
            ed_cnt = len(got_chunks[cid].get("edits") or []) + sum(len(p.get("edits") or []) for p in got_chunks[cid].get("paragraphs", []) if isinstance(p, dict))
            if ed_cnt == 0:
                zero_edit_chunks.append(cid)
        if missing_chunks or missing_paras:
            print(f"PRECHECK FAIL | missing_chunks={missing_chunks} | missing_paras={missing_paras}")
            sys.exit(1)
        print(
            f"PRECHECK PASS | chunks={len(got_chunks)}/{len(plan.get('chunks', []))} complete"
            + (f" | note: 0 logged edits in {len(zero_edit_chunks)} chunk(s)" if zero_edit_chunks else "")
        )
        return

    if args.stage == "prep":
        if not args.raw:
            ap.error("--raw is required for --stage prep")
        t1 = time.perf_counter()
        raw_slides_dir = work / "slides"
        if video_src:
            auto_start_sec = args.video_start_sec
            # Auto-skip long pre-meeting desktop/idle video if raw transcript starts > 120s in
            if auto_start_sec <= 0 and os.path.isfile(args.raw):
                try:
                    sys.path.insert(0, str(SCRIPTS_DIR))
                    from preprocess_transcript import load_raw_paragraphs
                    _ps = load_raw_paragraphs(args.raw)
                    _first_ts = next((p.get("t_sec") for p in _ps if p.get("t_sec") is not None), None)
                    if _first_ts is not None and _first_ts > 120.0:
                        auto_start_sec = max(0.0, _first_ts - 15.0)
                        print(f"Auto-skipping pre-meeting idle video: transcript starts at {_first_ts:.0f}s -> --start-sec {auto_start_sec:.0f}")
                except Exception:
                    pass
            vargs = ["--video", video_src, "--output", str(raw_slides_dir)]
            if auto_start_sec > 0:
                vargs += ["--start-sec", str(auto_start_sec)]
            if args.video_end_sec > 0:
                vargs += ["--end-sec", str(args.video_end_sec)]
            if args.video_crop:
                vargs += ["--crop", args.video_crop]
            print(run_py("extract_video_slides.py", vargs))
            slides_text = raw_slides_dir / "slides_text.json"
        elif images_src:
            src_p = Path(images_src)
            if args.rectify_screen and (src_p.is_dir() or src_p.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp", ".bmp")):
                rargs = ["--source", images_src, "--output", str(raw_slides_dir)]
                if args.reverse_images:
                    rargs.append("--reverse")
                print(run_py("rectify_slides.py", rargs))
                slides_text = raw_slides_dir / "slides_text.json"
            else:
                pargs = ["--source", images_src, "--output", str(raw_slides_dir)]
                if not args.keep_dividers and src_p.suffix.lower() in (".pdf", ".pptx", ".ppt"):
                    pargs.append("--skip-dividers")
                if args.rectify_screen:
                    pargs.append("--rectify-screen")
                if args.reverse_images:
                    pargs.append("--reverse")
                print(run_py("prepare_images.py", pargs))
                slides_text = raw_slides_dir / "slides_text.json"

        pre_args = ["--raw", args.raw, "--out", str(plan_path), "--chunk-chars", str(args.chunk_chars)]
        if args.speaker:
            pre_args += ["--speaker", args.speaker]
        if slides_text.is_file():
            pre_args += ["--slides-text", str(slides_text)]
        if vision_ocr.is_file():
            pre_args += ["--vision-ocr", str(vision_ocr)]
        print(run_py("preprocess_transcript.py", pre_args))
        need_vis, n_sheets = 0, 0
        if slides_text.is_file():
            st_meta = json.loads(slides_text.read_text(encoding="utf-8"))
            need_vis = sum(1 for s in st_meta.get("slides", []) if s.get("needs_vision"))
            n_sheets = len(st_meta.get("vision_sheets", []))
        print(f"PREP DONE in {time.perf_counter() - t1:.2f}s -> {plan_path} (needs_vision={need_vis}, vision_sheets={n_sheets})")
        return

    if not args.pdf or not args.title:
        ap.error("--pdf and --title are required for --stage assemble")

    t3 = time.perf_counter()
    v_args = [
        "--plan", str(plan_path),
        "--chunks-out", str(chunks_out_path),
        "--structure-out", str(struct_out_path),
        "--out-md", str(transcript_md),
        "--out-report", str(fidelity_report),
    ]
    if args.speaker_map:
        v_args += ["--speaker-map", args.speaker_map]
    print(run_py("verify_and_assemble.py", v_args))
    t3_s = time.perf_counter() - t3

    t4 = time.perf_counter()
    bargs = [
        "--markdown", str(transcript_md),
        "--pdf", args.pdf,
        "--title", args.title,
        "--theme", args.theme,
        "--fidelity-report", str(fidelity_report),
        "--no-parts",
    ]
    if slides_dir.is_dir() and any(slides_dir.iterdir()):
        bargs += ["--images", str(slides_dir)]
    if args.event:
        bargs += ["--event", args.event]
    if args.speaker:
        bargs += ["--speaker", args.speaker]
    if args.date:
        bargs += ["--date", args.date]
    if args.logo:
        bargs += ["--logo", args.logo]
    if args.docx:
        bargs += ["--docx", args.docx]
    if args.md:
        bargs += ["--md", args.md]
    if args.toc:
        bargs.append("--toc")
    if args.no_toc:
        bargs.append("--no-toc")

    manifest_path = os.path.splitext(args.pdf)[0] + ".manifest.json"

    def _pdf_audit():
        o1 = run_py("build_layout.py", bargs)
        o2 = run_py("audit_layout.py", ["--manifest", manifest_path, "--snapshots"])
        return o1 + "\n" + o2

    def _feishu_pub():
        fargs = [
            "--markdown", str(transcript_md),
            "--title", f"{args.title}——{args.event}" if args.event else args.title,
            "--fidelity", str(fidelity_report),
            "--permission", args.feishu_permission,
            "--out", str(work / "feishu_doc_result.json"),
        ]
        if slides_dir.is_dir() and any(slides_dir.iterdir()):
            fargs += ["--images", str(slides_dir)]
        hdr = args.feishu_header or " ｜ ".join(x for x in (args.date, args.speaker, args.event) if x)
        if hdr:
            fargs += ["--header", hdr]
        if args.feishu_folder_token:
            fargs += ["--folder-token", args.feishu_folder_token]
        return run_feishu(fargs)

    if args.feishu_doc:
        with ThreadPoolExecutor(max_workers=2) as ex:
            f_pdf = ex.submit(_pdf_audit)
            f_doc = ex.submit(_feishu_pub)
            print(f_pdf.result())
            print("=== IFLYTEK CLOUD DOC ===")
            print(f_doc.result())
    else:
        print(_pdf_audit())

    t4_s = time.perf_counter() - t4
    print(f"ASSEMBLE DONE in {time.perf_counter() - t_all:.2f}s (verify={t3_s:.2f}s, publish+audit={t4_s:.2f}s)")


if __name__ == "__main__":
    main()
