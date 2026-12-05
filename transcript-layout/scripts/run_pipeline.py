#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cross-Platform Stage CLI (`--stage prep` / `--stage assemble`) for transcript-layout v4.1.

100% offline & zero external API calls — designed to pair with ANY Harness's native parallel
subagents (Claude Code, Codex, Cursor, WorkBuddy, etc.; Antigravity uses fast_workflow.py directly).

Stages:
  - `--stage prep`:
      Parallel image/PDF/PPTX prep + slides_text extraction + Viterbi monotonic alignment -> work_plan.json
  - `--stage assemble`:
      5-Gate Zero-Hallucination verification (supports both verbatim and patch chunk outputs)
      -> transcript.md -> PDF-first build -> dual audit + preview PNG snapshots.
"""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
from pathlib import Path
from typing import List

SCRIPTS_DIR = Path(__file__).resolve().parent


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


def main():
    t_all = time.perf_counter()
    ap = argparse.ArgumentParser(description="Cross-platform offline stage runner (prep / assemble) for transcript-layout v4.1")
    ap.add_argument("--stage", required=True, choices=["prep", "assemble"], help="prep: build work_plan.json | assemble: verify + build PDF + audit")
    ap.add_argument("--raw", default="", help="Raw transcript path (required for --stage prep)")
    ap.add_argument("--images", default="", help="PPTX / PDF / DOCX / image folder source")
    ap.add_argument("--work-dir", required=True)
    ap.add_argument("--pdf", default="", help="Output PDF path (required for --stage assemble)")
    ap.add_argument("--title", default="", help="Document title (required for --stage assemble)")
    ap.add_argument("--event", default="", help="Conference / forum / event name for cover")
    ap.add_argument("--speaker", default="")
    ap.add_argument("--date", default="")
    ap.add_argument("--logo", default="")
    ap.add_argument("--docx", default="")
    ap.add_argument("--md", default="")
    ap.add_argument("--chunk-chars", type=int, default=3200)
    ap.add_argument("--rectify-screen", action="store_true")
    ap.add_argument("--reverse-images", action="store_true")
    ap.add_argument("--keep-dividers", action="store_true")
    ap.add_argument("--theme", default="archival")
    ap.add_argument("--toc", action="store_true")
    args = ap.parse_args()

    work = Path(args.work_dir)
    work.mkdir(parents=True, exist_ok=True)
    slides_dir = work / "slides"
    slides_text = slides_dir / "slides_text.json"
    vision_ocr = work / "vision_ocr.json"
    plan_path = work / "work_plan.json"
    chunks_out_path = work / "chunks_out.json"
    struct_out_path = work / "structure_out.json"
    transcript_md = work / "transcript.md"
    fidelity_report = work / "fidelity_report.json"

    if args.stage == "prep":
        if not args.raw:
            ap.error("--raw is required for --stage prep")
        t1 = time.perf_counter()
        if args.images:
            pargs = ["--source", args.images, "--output", str(slides_dir)]
            if not args.keep_dividers and Path(args.images).suffix.lower() in (".pdf", ".pptx", ".ppt"):
                pargs.append("--skip-dividers")
            if args.rectify_screen:
                pargs.append("--rectify-screen")
            if args.reverse_images:
                pargs.append("--reverse")
            print(run_py("prepare_images.py", pargs))
        pre_args = ["--raw", args.raw, "--out", str(plan_path), "--chunk-chars", str(args.chunk_chars)]
        if args.speaker:
            pre_args += ["--speaker", args.speaker]
        if slides_text.is_file():
            pre_args += ["--slides-text", str(slides_text)]
        if vision_ocr.is_file():
            pre_args += ["--vision-ocr", str(vision_ocr)]
        print(run_py("preprocess_transcript.py", pre_args))
        need_vis = []
        if slides_text.is_file():
            st_meta = json.loads(slides_text.read_text(encoding="utf-8"))
            need_vis = [s["filename"] for s in st_meta.get("slides", []) if s.get("needs_vision")]
        print(f"PREP DONE in {time.perf_counter() - t1:.2f}s -> {plan_path} (needs_vision={len(need_vis)}: {need_vis[:8]})")
        return

    # Stage: assemble
    if not args.pdf or not args.title:
        ap.error("--pdf and --title are required for --stage assemble")

    t3 = time.perf_counter()
    print(run_py("verify_and_assemble.py", [
        "--plan", str(plan_path),
        "--chunks-out", str(chunks_out_path),
        "--structure-out", str(struct_out_path),
        "--out-md", str(transcript_md),
        "--out-report", str(fidelity_report),
    ]))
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
    print(run_py("build_layout.py", bargs))
    manifest_path = os.path.splitext(args.pdf)[0] + ".manifest.json"
    print(run_py("audit_layout.py", ["--manifest", manifest_path, "--snapshots"]))
    t4_s = time.perf_counter() - t4
    print(f"ASSEMBLE DONE in {time.perf_counter() - t_all:.2f}s (verify={t3_s:.2f}s, build+audit={t4_s:.2f}s)")


if __name__ == "__main__":
    main()
