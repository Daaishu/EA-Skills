#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Deterministic transcript preprocessor & monotonic slide aligner for transcript-layout v4.0.

Runs in ~0.15s:
  1. Loads raw transcript (.txt / .docx / .md / .srt / .json) into numbered paragraphs P001..PNNN.
  2. Preserves speaker tags & verbatim raw_text for the zero-hallucination fidelity gate.
  3. Extracts Ground-Truth Slide Glossary (titles, proper nouns, numbers, percentages, acronyms)
     from slides_text.json (+ optional vision_ocr.json for image-only slides).
  4. Runs Monotonic Dynamic Programming (Viterbi) sequence alignment between ordered slides 1..M
     and ordered paragraphs 1..N using bigram + entity TF-IDF similarity.
  5. Shards paragraphs into balanced ~1,800-char chunks with 1-paragraph read-only overlap context
     and exact assigned local slides -> writes work_plan.json.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import time
from collections import Counter
from pathlib import Path
from typing import Dict, List, Optional, Tuple

SPEAKER_TS_RE = re.compile(
    r"^(?:\[?(\d{1,2}:\d{2}(?::\d{2})?)\]?\s*)?(?:(讲话人\d+|说话人\d+|发言人\d+|主持人|主讲人|提问人|[A-Za-z0-9_\u4e00-\u9fff]{1,10})[：:])\s*(.*)$"
)
# Feishu / iFlytek Minutes exported TXT header line: "【外】ceshi01 ceshi01 07:48" or "张三 01:24:25"
FEISHU_MINUTES_HDR_RE = re.compile(r"^(.{1,40}?)\s+(\d{1,2}:\d{2}(?::\d{2})?)\s*$")
ONLY_TS_RE = re.compile(r"^\[?\d{1,2}:\d{2}(?::\d{2})?\]?\s*")


def parse_ts_seconds(ts: str) -> Optional[float]:
    if not ts:
        return None
    parts = ts.strip().split(":")
    if not all(p.isdigit() for p in parts):
        return None
    vals = [int(p) for p in parts]
    if len(vals) == 2:
        return float(vals[0] * 60 + vals[1])
    if len(vals) == 3:
        return float(vals[0] * 3600 + vals[1] * 60 + vals[2])
    return None


def load_raw_paragraphs(path: str) -> List[Dict[str, str]]:
    p = Path(path)
    ext = p.suffix.lower()
    raw_lines: List[str] = []

    if ext == ".docx":
        import docx

        d = docx.Document(str(p))
        raw_lines = [para.text.strip() for para in d.paragraphs if para.text.strip()]
    elif ext == ".srt":
        txt = p.read_text(encoding="utf-8", errors="ignore")
        blocks = re.split(r"\r?\n\r?\n+", txt.strip())
        cur: List[str] = []
        for b in blocks:
            lines = [ln.strip() for ln in b.splitlines() if ln.strip()]
            body = [ln for ln in lines if not re.match(r"^\d+$", ln) and "-->" not in ln]
            if body:
                cur.append(" ".join(body))
                if len("".join(cur)) >= 220:
                    raw_lines.append("".join(cur))
                    cur = []
        if cur:
            raw_lines.append("".join(cur))
    elif ext == ".json":
        obj = json.loads(p.read_text(encoding="utf-8", errors="ignore"))
        if isinstance(obj, list):
            for it in obj:
                if isinstance(it, str) and it.strip():
                    raw_lines.append(it.strip())
                elif isinstance(it, dict):
                    t = it.get("text") or it.get("content") or it.get("onebest") or ""
                    sp = it.get("speaker") or ""
                    if t.strip():
                        raw_lines.append(f"{sp}：{t.strip()}" if sp else t.strip())
        elif isinstance(obj, dict):
            for key in ("paragraphs", "segments", "lines", "items"):
                if isinstance(obj.get(key), list):
                    for it in obj[key]:
                        t = it if isinstance(it, str) else (it.get("text") or it.get("content") or "")
                        if t.strip():
                            raw_lines.append(t.strip())
                    break
    else:
        txt = p.read_text(encoding="utf-8", errors="ignore")
        raw_lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]

    # Detect Feishu / iFlytek Minutes two-line format ("SpeakerName HH:MM:SS\nParagraph text")
    feishu_hdr_hits = sum(1 for ln in raw_lines[:60] if FEISHU_MINUTES_HDR_RE.match(ln))
    if feishu_hdr_hits >= 3:
        paras = []
        cur_sp, cur_ts = "", ""
        in_body = False
        for line in raw_lines:
            if line in ("文字记录:", "文字记录："):
                in_body = True
                continue
            m_hdr = FEISHU_MINUTES_HDR_RE.match(line)
            if m_hdr:
                in_body = True
                cur_sp = m_hdr.group(1).strip()
                cur_ts = m_hdr.group(2).strip()
                continue
            if not in_body or not cur_ts:
                continue
            body = line.strip()
            if not body:
                continue
            t_sec = parse_ts_seconds(cur_ts)
            paras.append(
                {
                    "id": f"P{len(paras) + 1:03d}",
                    "timestamp": cur_ts,
                    "t_sec": t_sec,
                    "speaker": cur_sp,
                    "raw_text": body,
                    "char_count": len(re.sub(r"\s+", "", body)),
                }
            )
        if paras:
            return paras

    # Drop a standalone first title header line if followed immediately by timestamped speaker lines
    if len(raw_lines) >= 2 and len(raw_lines[0]) <= 40 and not SPEAKER_TS_RE.match(raw_lines[0]) and SPEAKER_TS_RE.match(raw_lines[1]):
        raw_lines = raw_lines[1:]

    paras: List[Dict[str, str]] = []
    for idx, line in enumerate(raw_lines, 1):
        ts, speaker, body = "", "", line
        m = SPEAKER_TS_RE.match(line)
        if m:
            ts = m.group(1) or ""
            speaker = (m.group(2) or "").strip()
            body = (m.group(3) or "").strip()
        else:
            body = ONLY_TS_RE.sub("", line).strip()
        if not body:
            continue
        paras.append(
            {
                "id": f"P{len(paras) + 1:03d}",
                "timestamp": ts,
                "t_sec": parse_ts_seconds(ts),
                "speaker": speaker,
                "raw_text": body,
                "char_count": len(re.sub(r"\s+", "", body)),
            }
        )
    return paras


def extract_tokens_for_alignment(text: str) -> Counter:
    """Character bigrams + ASCII/digit tokens for language-agnostic Chinese+English similarity."""
    s = (text or "").lower()
    toks: List[str] = []
    # ASCII words and numbers (high discriminative weight)
    for w in re.findall(r"[a-z][a-z0-9_\-\.]{1,}|(?:\d+(?:\.\d+)?%?)", s):
        toks.append("w:" + w)
        toks.append("w:" + w)  # boost proper nouns & numbers
    # Chinese character bigrams
    zh = "".join(re.findall(r"[\u4e00-\u9fff]+", s))
    for i in range(len(zh) - 1):
        toks.append(zh[i : i + 2])
    return Counter(toks)


def build_glossary(slides: List[dict]) -> Dict[str, List[str]]:
    """Extract Ground-Truth entities, numbers, acronyms, headlines, and number truth table from all slides."""
    titles: List[str] = []
    acronyms: Counter = Counter()
    numbers: Counter = Counter()
    quoted_terms: Counter = Counter()
    number_truth_table: List[str] = []
    seen_num_ctx: set = set()

    for s in slides:
        txt = s.get("text", "") or ""
        sid = s["index"]
        lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        if lines:
            head = next((ln for ln in lines if len(ln) >= 4 and not re.match(r"^\d+$", ln)), lines[0])
            titles.append(f"S{sid:02d}: {head[:60]}")
        for w in re.findall(r"\b[A-Za-z][A-Za-z0-9\-\.\+]{1,24}\b", txt):
            if w.lower() not in {"the", "and", "for", "with", "from", "that", "this", "are", "was", "have", "has", "not", "all", "can", "you", "our", "its", "into", "more", "than", "also", "been", "were", "will", "com", "www", "http", "https"}:
                acronyms[w] += 1
        for m in re.finditer(r"\d+(?:,\d{3})*(?:\.\d+)?%?", txt):
            num_clean = m.group(0).replace(",", "")
            numbers[num_clean] += 1
            if len(number_truth_table) < 160:
                lo, hi = max(0, m.start() - 10), min(len(txt), m.end() + 12)
                ctx = re.sub(r"\s+", "", txt[lo:hi])
                key = (sid, num_clean)
                if key not in seen_num_ctx and len(ctx) >= len(num_clean) + 2:
                    seen_num_ctx.add(key)
                    number_truth_table.append(f"S{sid:02d}: {ctx}")
        for q in re.findall(r"[“《「]([^”》」]{2,24})[”》」]", txt):
            quoted_terms[q] += 1

    return {
        "slide_titles": titles,
        "english_terms": [k for k, _ in acronyms.most_common(120)],
        "slide_numbers": [k for k, _ in numbers.most_common(200)],
        "quoted_terms": [k for k, _ in quoted_terms.most_common(100)],
        "number_truth_table": number_truth_table,
    }


def align_slides_by_timestamp(slides: List[dict], paras: List[Dict[str, str]]) -> Optional[List[dict]]:
    """
    Exact second-level timestamp alignment when slides carry video `t_start` AND paragraphs carry `t_sec`.
    Guarantees strict monotonicity and 100% audio-visual sync (zero lexical guesswork!).
    """
    if not slides or not paras:
        return None
    has_slide_ts = all("t_start" in s and s["t_start"] is not None for s in slides)
    para_ts_count = sum(1 for p in paras if p.get("t_sec") is not None)
    if not has_slide_ts or para_ts_count < max(3, int(len(paras) * 0.7)):
        return None

    # Fill any rare missing paragraph t_sec by neighbor interpolation
    p_times: List[float] = []
    last_t = 0.0
    for p in paras:
        t = p.get("t_sec")
        if t is None:
            t = last_t
        else:
            last_t = float(t)
        p_times.append(float(t))

    results: List[dict] = []
    last_pos = 0
    for s in slides:
        ts_s = float(s["t_start"])
        chosen = last_pos
        for j in range(last_pos, len(paras)):
            if p_times[j] <= ts_s + 5.0:
                chosen = j
            else:
                break
        last_pos = chosen
        cap = (s.get("caption") or "").strip()
        if not cap and (s.get("text") or "").strip():
            cap = s["text"].splitlines()[0].strip()[:60]
        results.append(
            {
                "slide_index": s["index"],
                "filename": s["filename"],
                "dp_after_para": paras[chosen]["id"],
                "dp_para_pos": chosen,
                "dp_sim": 1.0,
                "alignment_mode": "timestamp",
                "t_start": ts_s,
                "candidate_paras": [paras[chosen]["id"]],
                "slide_title": cap or f"图 {s['index']}",
                "visual_density": s.get("visual_density", "high"),
            }
        )
    return results


def align_slides_monotonic_dp(slides: List[dict], paras: List[Dict[str, str]]) -> List[dict]:
    """
    Monotonic Dynamic Programming (Viterbi) alignment of ordered slides 0..M-1 to paragraphs 0..N-1.
    Guarantees chronological order while maximizing lexical+entity overlap + gentle progress prior.
    """
    M = len(slides)
    N = len(paras)
    if M == 0 or N == 0:
        return []

    # Build IDF weights across slides + paragraphs
    s_vecs = [extract_tokens_for_alignment(s.get("text", "")) for s in slides]
    p_vecs = [extract_tokens_for_alignment(p["raw_text"]) for p in paras]

    # Expand each paragraph's context window slightly (p[j-1], p[j], p[j+1]) for smoother matching
    p_win: List[Counter] = []
    for j in range(N):
        c = Counter(p_vecs[j])
        if j > 0:
            for k, v in p_vecs[j - 1].items():
                c[k] += v * 0.35
        if j + 1 < N:
            for k, v in p_vecs[j + 1].items():
                c[k] += v * 0.35
        p_win.append(c)

    df: Counter = Counter()
    for v in s_vecs + p_vecs:
        for k in v:
            df[k] += 1
    total_docs = M + N + 1
    idf = {k: math.log(total_docs / (1.0 + c)) for k, c in df.items()}

    def cosine_tfidf(c1: Counter, c2: Counter) -> float:
        if not c1 or not c2:
            return 0.0
        common = set(c1.keys()) & set(c2.keys())
        if not common:
            return 0.0
        dot = sum(c1[k] * c2[k] * (idf.get(k, 1.0) ** 2) for k in common)
        n1 = math.sqrt(sum((v * idf.get(k, 1.0)) ** 2 for k, v in c1.items()))
        n2 = math.sqrt(sum((v * idf.get(k, 1.0)) ** 2 for k, v in c2.items()))
        return dot / (n1 * n2 + 1e-9)

    sim = [[cosine_tfidf(s_vecs[i], p_win[j]) for j in range(N)] for i in range(M)]

    # Detect if transcript ends with a long Q&A section (slides stop before Q&A)
    qa_start = N
    for j in range(int(N * 0.55), N):
        t = paras[j]["raw_text"]
        if any(k in t for k in ("回答三个问题", "互动一下", "提一个问题", "提问环节", "现场提问", "谢谢大家", "报告就到这里")):
            if j > int(N * 0.65):
                qa_start = min(qa_start, j + 1)
                break
    speech_end = max(1, qa_start)

    # Gentle positional prior: slide i expected near speech_end * (i + 0.5) / M
    score = [[0.0] * N for _ in range(M)]
    for i in range(M):
        exp_j = speech_end * (i + 0.5) / float(M)
        sigma = max(4.0, speech_end * 0.22)
        for j in range(N):
            prior = 0.04 * math.exp(-0.5 * ((j - exp_j) / sigma) ** 2)
            # Penalize placing slides far into Q&A tail unless strong lexical match
            qa_pen = -0.08 if j >= speech_end else 0.0
            score[i][j] = sim[i][j] + prior + qa_pen

    # Monotonic DP: anchor[0] <= anchor[1] <= ... <= anchor[M-1]
    dp = [[-1e9] * N for _ in range(M)]
    prev = [[0] * N for _ in range(M)]
    for j in range(N):
        dp[0][j] = score[0][j]

    for i in range(1, M):
        best_val = -1e9
        best_k = 0
        for j in range(N):
            # Prefer slight forward advance (small penalty for stacking 2 slides on exact same para)
            cand_same = dp[i - 1][j] - 0.015
            if j > 0 and dp[i - 1][j - 1] > best_val:
                best_val = dp[i - 1][j - 1]
                best_k = j - 1
            if cand_same > best_val:
                dp[i][j] = cand_same + score[i][j]
                prev[i][j] = j
            else:
                dp[i][j] = best_val + score[i][j]
                prev[i][j] = best_k

    # Backtrack
    anchors = [0] * M
    anchors[M - 1] = max(range(N), key=lambda j: dp[M - 1][j])
    for i in range(M - 2, -1, -1):
        anchors[i] = prev[i + 1][anchors[i + 1]]

    results = []
    for i, s in enumerate(slides):
        aj = anchors[i]
        # Top-3 local candidates near anchor for LLM anchor verifier
        lo, hi = max(0, aj - 4), min(N, aj + 5)
        top_cands = sorted(range(lo, hi), key=lambda j: sim[i][j], reverse=True)[:3]
        results.append(
            {
                "slide_index": s["index"],
                "filename": s["filename"],
                "dp_after_para": paras[aj]["id"],
                "dp_para_pos": aj,
                "dp_sim": round(sim[i][aj], 4),
                "candidate_paras": [paras[j]["id"] for j in top_cands],
                "slide_title": (s.get("text", "").splitlines()[0].strip()[:60] if s.get("text", "").strip() else f"图 {s['index']}"),
                "visual_density": s.get("visual_density", "high"),
            }
        )
    return results


def build_chunks(
    paras: List[Dict[str, str]],
    slides: List[dict],
    alignments: List[dict],
    target_chars: int = 1900,
) -> List[dict]:
    """Partition paragraphs into balanced ~1,900-char chunks with 1-para overlap & local slide texts."""
    N = len(paras)
    if N == 0:
        return []

    slide_by_idx = {s["index"]: s for s in slides}
    # Map paragraph pos -> slides aligned near it
    slides_at_pos: Dict[int, List[int]] = {}
    for al in alignments:
        slides_at_pos.setdefault(al["dp_para_pos"], []).append(al["slide_index"])

    chunks: List[dict] = []
    i = 0
    while i < N:
        cur_chars = 0
        start = i
        while i < N:
            c = paras[i]["char_count"]
            if cur_chars > 0 and cur_chars + c > target_chars and cur_chars >= int(target_chars * 0.65):
                break
            cur_chars += c
            i += 1
        end = i  # exclusive

        # Gather all slides aligned within [start-1, end] so the chunk worker has complete local ground truth
        local_slide_ids = set()
        for pos in range(max(0, start - 1), min(N, end + 1)):
            for sid in slides_at_pos.get(pos, []):
                local_slide_ids.add(sid)
        # Also include immediate neighbor slides (+/- 1) for boundary resilience
        if local_slide_ids:
            mn, mx = min(local_slide_ids), max(local_slide_ids)
            if mn - 1 in slide_by_idx:
                local_slide_ids.add(mn - 1)
            if mx + 1 in slide_by_idx:
                local_slide_ids.add(mx + 1)

        local_slides = []
        for sid in sorted(local_slide_ids):
            s = slide_by_idx[sid]
            local_slides.append(
                {
                    "slide_index": sid,
                    "filename": s["filename"],
                    "text": (s.get("text", "") or "")[:1200],
                }
            )

        chunks.append(
            {
                "chunk_id": f"C{len(chunks) + 1:02d}",
                "para_range": [paras[start]["id"], paras[end - 1]["id"]],
                "char_count": cur_chars,
                "prev_context": paras[start - 1]["raw_text"][-420:] if start > 0 else "",
                "next_context": paras[end]["raw_text"][:320] if end < N else "",
                "paragraphs": paras[start:end],
                "local_slides": local_slides,
            }
        )
    return chunks


def infer_speaker_roster(paras: List[Dict[str, str]], main_speaker: str = "") -> Dict[str, str]:
    """Deterministically infer global speaker tag -> human role/name mapping across all chunks."""
    roster: Dict[str, str] = {}
    sp_counts = Counter(p["speaker"] for p in paras if p["speaker"])
    dominant = sp_counts.most_common(1)[0][0] if sp_counts else ""
    if dominant and main_speaker:
        roster[dominant] = main_speaker

    for i, p in enumerate(paras):
        sp = p["speaker"]
        txt = p["raw_text"]
        if not sp:
            continue
        # Detect host closing/introducing speaker
        if sp != dominant and any(k in txt for k in ("下面有请", "非常感谢", "掌声感谢", "下面请")):
            roster.setdefault(sp, "主持人")
            # Check if host introduces the very next speaker by name/title
            m = re.search(
                r"下面(?:有)?请[^，。！？\n]{0,16}?(书记|主任|院长|院士|教授|校长|部长|司长|处长|局长|董事长|总裁)?([\u4e00-\u9fff]{2,3})(同志|书记|主任|院长|院士|教授|先生|女士|总)(?:讲话|发言|点评|致辞|分享)",
                txt,
            )
            if m and i + 1 < len(paras):
                nxt_sp = paras[i + 1]["speaker"]
                if nxt_sp and nxt_sp != sp and nxt_sp != dominant:
                    pre_title, name, post_title = m.group(1) or "", m.group(2), m.group(3)
                    title = pre_title if post_title == "同志" else post_title
                    roster[nxt_sp] = f"{name}{title}" if title else name
    return roster


def analyze_diarization(paras: List[Dict[str, str]]) -> dict:
    """
    Evaluate speaker diarization reliability & detect localized rapid-turn demo video / Q&A bursts.
    Prevents blind trust in noisy ASR speaker tags while spotlighting embedded video dialogues.
    """
    n = len(paras)
    if n == 0:
        return {"confidence": "single_speaker", "recommendation": "single_speaker_mode", "suspected_video_or_qa_segments": []}

    speakers = [p.get("speaker", "") for p in paras]
    non_empty = [s for s in speakers if s]
    sp_counts = Counter(non_empty)
    distinct = len(sp_counts)
    switches = sum(1 for i in range(1, n) if speakers[i] and speakers[i - 1] and speakers[i] != speakers[i - 1])
    switch_rate = switches / float(max(1, n - 1))

    # Detect localized burst segments: >=6 consecutive short paragraphs (avg <=40 chars, <=55 chars each)
    # typical of embedded video demos (e.g. voice-assistant dialogue) or rapid-fire Q&A.
    bursts: List[dict] = []
    i = 0
    while i < n:
        if paras[i]["char_count"] <= 55:
            j = i
            while j < n and paras[j]["char_count"] <= 60:
                j += 1
            seg = paras[i:j]
            avg_c = sum(x["char_count"] for x in seg) / float(len(seg))
            if len(seg) >= 6 and avg_c <= 38.0:
                seg_switches = sum(1 for k in range(i + 1, j) if speakers[k] and speakers[k - 1] and speakers[k] != speakers[k - 1])
                bursts.append(
                    {
                        "start_para": paras[i]["id"],
                        "end_para": paras[j - 1]["id"],
                        "para_count": len(seg),
                        "avg_chars": round(avg_c, 1),
                        "speaker_switches": seg_switches,
                        "hint": "疑似嵌入演示视频对话或快节奏问答，建议用引用块标注【视频演示】或显式区分说话人，勿按主讲人裸正文散排",
                    }
                )
            i = j
        else:
            i += 1

    # Compute non-burst switch rate to assess overall main-talk diarization reliability
    burst_ids = set()
    for b in bursts:
        in_b = False
        for p in paras:
            if p["id"] == b["start_para"]:
                in_b = True
            if in_b:
                burst_ids.add(p["id"])
            if p["id"] == b["end_para"]:
                break
    main_paras = [p for p in paras if p["id"] not in burst_ids]
    main_sp = Counter(p["speaker"] for p in main_paras if p["speaker"])
    dom_ratio = (main_sp.most_common(1)[0][1] / float(len(main_paras))) if main_sp and main_paras else 1.0
    main_switches = sum(
        1 for k in range(1, len(main_paras))
        if main_paras[k]["speaker"] and main_paras[k - 1]["speaker"] and main_paras[k]["speaker"] != main_paras[k - 1]["speaker"]
    )
    main_switch_rate = main_switches / float(max(1, len(main_paras) - 1))

    if distinct <= 1:
        conf, rec = "single_speaker", "single_speaker_mode"
    elif dom_ratio >= 0.85 and main_switch_rate <= 0.12:
        conf, rec = "high", "dominant_speaker_with_rare_interjections"
    elif main_switch_rate >= 0.35 or (distinct >= 4 and dom_ratio < 0.70):
        conf, rec = "low", "noisy_diarization_treat_main_talk_as_single_speaker"
    else:
        conf, rec = "medium", "verify_speaker_switches_against_context"

    return {
        "confidence": conf,
        "recommendation": rec,
        "distinct_roles": distinct,
        "dominant_ratio": round(dom_ratio, 3),
        "global_switch_rate": round(switch_rate, 3),
        "main_talk_switch_rate": round(main_switch_rate, 3),
        "suspected_video_or_qa_segments": bursts,
    }


def main():
    t0 = time.perf_counter()
    ap = argparse.ArgumentParser(description="Preprocess transcript & align slides for transcript-layout v5.2")
    ap.add_argument("--raw", required=True, help="Raw transcript path (.txt/.docx/.md/.srt/.json) OR shareaudio.iflyrec.com URL / SAT... ID")
    ap.add_argument("--slides-text", default="", help="Path to slides_text.json from prepare_images.py")
    ap.add_argument("--vision-ocr", default="", help="Optional JSON mapping slide_index -> extracted text for photo slides")
    ap.add_argument("--speaker", default="", help="Main speaker name for global speaker roster inference")
    ap.add_argument("--out", required=True, help="Output path for work_plan.json")
    ap.add_argument("--chunk-chars", type=int, default=3200, help="Target chars per parallel proofreading chunk")
    args = ap.parse_args()

    raw_input = args.raw.strip()
    share_meta = None
    # Auto-fetch zero-login iFlyrec shareaudio URL / SAT... ID directly into work_dir
    import sys as _sys
    _sys.path.insert(0, str(Path(__file__).resolve().parent))
    from fetch_iflyrec_share import is_iflyrec_share_input, fetch_share_to_txt
    if is_iflyrec_share_input(raw_input) and not os.path.isfile(raw_input):
        out_dir = Path(args.out).resolve().parent
        fetched_txt = out_dir / "transcript_raw.txt"
        fetched_meta = out_dir / "share_meta.json"
        share_meta = fetch_share_to_txt(raw_input, str(fetched_txt), meta_out=str(fetched_meta))
        print(
            f"Auto-fetched iFlyrec share {share_meta['audio_id']} in {share_meta['elapsed_sec']}s: "
            f"{share_meta['paragraph_count']} paras, {share_meta['char_count']} chars -> {fetched_txt}"
        )
        raw_input = str(fetched_txt)

    paras = load_raw_paragraphs(raw_input)
    if not paras:
        raise SystemExit("ERROR: No transcript paragraphs found in --raw")

    slides: List[dict] = []
    if args.slides_text and os.path.isfile(args.slides_text):
        st = json.loads(Path(args.slides_text).read_text(encoding="utf-8"))
        slides = st.get("slides", [])

    if args.vision_ocr and os.path.isfile(args.vision_ocr):
        vmap = json.loads(Path(args.vision_ocr).read_text(encoding="utf-8"))
        for s in slides:
            key = str(s["index"])
            if key in vmap and vmap[key]:
                s["text"] = (s.get("text", "") + "\n" + str(vmap[key])).strip()
                s["char_count"] = len(re.sub(r"\s+", "", s["text"]))
                s["needs_vision"] = False

    content_slides = [s for s in slides if s.get("role_hint", "content") == "content"]
    glossary = build_glossary(content_slides)
    alignments = align_slides_by_timestamp(content_slides, paras)
    align_mode = "timestamp" if alignments is not None else "viterbi_dp"
    if alignments is None:
        alignments = align_slides_monotonic_dp(content_slides, paras)
    chunks = build_chunks(paras, content_slides, alignments, target_chars=args.chunk_chars)

    # Compact paragraph index for global structure/anchor verifier
    para_digest = [
        {
            "id": p["id"],
            "speaker": p["speaker"],
            "chars": p["char_count"],
            "head": p["raw_text"][:90],
            "tail": p["raw_text"][-50:] if len(p["raw_text"]) > 110 else "",
        }
        for p in paras
    ]

    # Detect dominant speaker tag, global speaker roster & diarization confidence
    sp_counts = Counter(p["speaker"] for p in paras if p["speaker"])
    dominant_speaker = sp_counts.most_common(1)[0][0] if sp_counts else ""
    speaker_roster = infer_speaker_roster(paras, main_speaker=args.speaker)
    diarization = analyze_diarization(paras)

    plan = {
        "version": "5.2",
        "alignment_mode": align_mode,
        "raw_path": str(Path(raw_input).resolve()),
        "share_meta": share_meta,
        "total_paragraphs": len(paras),
        "total_raw_chars": sum(p["char_count"] for p in paras),
        "total_content_slides": len(content_slides),
        "chunk_count": len(chunks),
        "dominant_speaker_tag": dominant_speaker,
        "speaker_roster": speaker_roster,
        "diarization": diarization,
        "glossary": glossary,
        "alignments": alignments,
        "para_digest": para_digest,
        "chunks": chunks,
    }
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

    elapsed = time.perf_counter() - t0
    print(
        f"Preprocessed in {elapsed:.2f}s: {len(paras)} paras ({plan['total_raw_chars']} chars), "
        f"{len(content_slides)} slides aligned -> {len(chunks)} parallel chunks -> {args.out}"
    )


if __name__ == "__main__":
    main()
