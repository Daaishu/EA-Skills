#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Zero-login iFlyrec Audio Share (`shareaudio.iflyrec.com`) transcript & metadata fetcher
for transcript-layout v5.2.

Usage:
  python fetch_iflyrec_share.py --url "https://shareaudio.iflyrec.com/appShare/share.html?audioId=SAT..." --out transcript_raw.txt
  python fetch_iflyrec_share.py --audio-id SAT2806097065ca4eb9b1cdddda9bdd341f --out transcript_raw.txt --meta share_meta.json

Outputs standard two-line timestamped TXT (`说话人N HH:MM:SS\n正文`) directly readable by
`preprocess_transcript.py`, plus optional metadata JSON containing `audio_play_url` & duration.
"""

from __future__ import annotations

import argparse
import json
import re
import time
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

API_TEMPLATE = "https://shareaudio.iflyrec.com/ShareAudioService/v1/audioShares/{audio_id}"
SHARE_URL_RE = re.compile(r"shareaudio\.iflyrec\.com", re.IGNORECASE)
AUDIO_ID_RE = re.compile(r"(?:audioId=|audioShares/)([A-Za-z0-9_-]{8,64})", re.IGNORECASE)
BARE_ID_RE = re.compile(r"^SAT[A-Za-z0-9_-]{10,60}$")


def is_iflyrec_share_input(s: str) -> bool:
    if not s:
        return False
    st = s.strip()
    return bool(SHARE_URL_RE.search(st) or BARE_ID_RE.match(st))


def extract_audio_id(url_or_id: str) -> str:
    st = (url_or_id or "").strip()
    if BARE_ID_RE.match(st):
        return st
    parsed = urllib.parse.urlparse(st)
    qs = urllib.parse.parse_qs(parsed.query)
    if "audioId" in qs and qs["audioId"]:
        return qs["audioId"][0].strip()
    m = AUDIO_ID_RE.search(st)
    if m:
        return m.group(1).strip()
    raise ValueError(f"Could not extract audioId from input: {url_or_id}")


def fmt_ms_ts(ms: int) -> str:
    sec = max(0, int(round(ms / 1000.0)))
    h = sec // 3600
    m = (sec % 3600) // 60
    s = sec % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


def _extract_word_text(w: Any) -> str:
    if isinstance(w, str):
        return w
    if not isinstance(w, dict):
        return ""
    for k in ("w", "word", "text", "cw", "content"):
        v = w.get(k)
        if isinstance(v, str) and v:
            return v
        if isinstance(v, list) and v and isinstance(v[0], dict):
            vv = v[0].get("w") or v[0].get("text") or ""
            if vv:
                return str(vv)
    return ""


def _extract_start_ms(obj: dict) -> int:
    for k in ("bg", "start", "startTime", "begin"):
        if k in obj and obj[k] is not None:
            try:
                return int(float(obj[k]))
            except (TypeError, ValueError):
                pass
    t = obj.get("time")
    if isinstance(t, (list, tuple)) and t:
        try:
            return int(float(t[0]))
        except (TypeError, ValueError):
            pass
    return 0


def parse_share_payload(payload: dict) -> Tuple[List[dict], dict]:
    biz = payload.get("biz") or payload.get("data") or payload
    if not isinstance(biz, dict):
        raise RuntimeError(f"Unexpected share API response shape: {str(payload)[:240]}")

    title = (biz.get("title") or biz.get("audioName") or biz.get("name") or "").strip()
    audio_url = (biz.get("audioPlayUrl") or biz.get("audioUrl") or "").strip()
    duration_ms = int(biz.get("audioDuration") or biz.get("duration") or 0)

    tr = biz.get("transcriptResult") or biz.get("transcript") or {}
    if isinstance(tr, str):
        tr = json.loads(tr)
    content = tr.get("content") if isinstance(tr, dict) else tr
    if isinstance(content, str):
        content = json.loads(content)

    # Extract speaker map if provided
    speaker_names: Dict[str, str] = {}
    if isinstance(content, dict):
        for r in content.get("roles") or content.get("speakers") or []:
            if isinstance(r, dict):
                rid = str(r.get("id") or r.get("role") or r.get("roleId") or "")
                rname = str(r.get("name") or r.get("roleName") or "").strip()
                if rid and rname:
                    speaker_names[rid] = rname

    ps = []
    if isinstance(content, dict):
        ps = content.get("ps") or content.get("paragraphs") or content.get("lattice") or []
    elif isinstance(content, list):
        ps = content

    paragraphs: List[dict] = []
    role_index_map: Dict[str, int] = {}

    for p in ps:
        if not isinstance(p, dict):
            continue
        words = p.get("words") or p.get("ws") or []
        parts: List[str] = []
        start_ms: Optional[int] = None
        role_raw = p.get("role") or p.get("speaker") or p.get("rl")

        if isinstance(words, list) and words:
            for w in words:
                if isinstance(w, dict):
                    if start_ms is None:
                        s_ms = _extract_start_ms(w)
                        if s_ms > 0 or w.get("time") is not None or w.get("bg") is not None:
                            start_ms = s_ms
                    if role_raw is None and (w.get("role") is not None or w.get("rl") is not None):
                        role_raw = w.get("role") if w.get("role") is not None else w.get("rl")
                txt_piece = _extract_word_text(w)
                if txt_piece:
                    parts.append(txt_piece)
            body = "".join(parts).strip()
        else:
            body = str(p.get("text") or p.get("onebest") or p.get("content") or "").strip()

        if start_ms is None:
            start_ms = _extract_start_ms(p)

        body = re.sub(r"\s+", " ", body).strip()
        if not body:
            continue

        role_key = str(role_raw).strip() if role_raw is not None and str(role_raw).strip() != "" else "1"
        if role_key in speaker_names:
            sp_label = speaker_names[role_key]
        else:
            if role_key not in role_index_map:
                role_index_map[role_key] = len(role_index_map) + 1
            sp_label = f"说话人{role_index_map[role_key]}"

        paragraphs.append(
            {
                "speaker": sp_label,
                "role_raw": role_key,
                "start_ms": start_ms,
                "timestamp": fmt_ms_ts(start_ms),
                "text": body,
            }
        )

    meta = {
        "title": title,
        "audio_play_url": audio_url,
        "audio_duration_ms": duration_ms,
        "audio_duration_sec": round(duration_ms / 1000.0, 1) if duration_ms else 0.0,
        "paragraph_count": len(paragraphs),
        "char_count": sum(len(re.sub(r"\s+", "", x["text"])) for x in paragraphs),
        "distinct_roles": len(role_index_map) or len(speaker_names),
    }
    return paragraphs, meta


def fetch_share_to_txt(
    url_or_id: str,
    out_txt: str,
    meta_out: str = "",
    timeout: int = 20,
) -> dict:
    t0 = time.perf_counter()
    audio_id = extract_audio_id(url_or_id)
    api_url = API_TEMPLATE.format(audio_id=urllib.parse.quote(audio_id))

    req = urllib.request.Request(
        api_url,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
            "Accept": "application/json, text/plain, */*",
            "Referer": "https://shareaudio.iflyrec.com/",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw_bytes = resp.read()
    payload = json.loads(raw_bytes.decode("utf-8", errors="replace"))
    code = payload.get("code")
    if code not in (None, 0, "0", "000000", 200):
        raise RuntimeError(f"iFlyrec share API error code={code}: {payload.get('desc') or payload.get('msg') or ''}")

    paragraphs, meta = parse_share_payload(payload)
    if not paragraphs:
        raise RuntimeError(f"No transcript paragraphs found for audioId={audio_id}")

    lines: List[str] = []
    for p in paragraphs:
        lines.append(f"{p['speaker']} {p['timestamp']}")
        lines.append(p["text"])
        lines.append("")

    out_path = Path(out_txt)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join(lines).strip() + "\n", encoding="utf-8")

    meta["audio_id"] = audio_id
    meta["source_url"] = url_or_id
    meta["out_txt"] = str(out_path.resolve())
    meta["elapsed_sec"] = round(time.perf_counter() - t0, 2)

    if meta_out:
        mp = Path(meta_out)
        mp.parent.mkdir(parents=True, exist_ok=True)
        mp.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

    return meta


def main():
    ap = argparse.ArgumentParser(description="Fetch iFlyrec shareaudio transcript without login")
    ap.add_argument("--url", default="", help="Full shareaudio.iflyrec.com URL")
    ap.add_argument("--audio-id", default="", help="Bare SAT... audioId")
    ap.add_argument("--out", required=True, help="Output two-line timestamped TXT path")
    ap.add_argument("--meta", default="", help="Optional output metadata JSON path")
    ap.add_argument("--timeout", type=int, default=20)
    args = ap.parse_args()

    src = args.url or args.audio_id
    if not src:
        ap.error("Provide --url or --audio-id")

    meta = fetch_share_to_txt(src, args.out, meta_out=args.meta, timeout=args.timeout)
    print(
        f"Fetched iFlyrec share {meta['audio_id']} in {meta['elapsed_sec']}s: "
        f"{meta['paragraph_count']} paras, {meta['char_count']} chars, "
        f"{meta['audio_duration_sec']}s audio, {meta['distinct_roles']} role(s) -> {args.out}"
    )


if __name__ == "__main__":
    main()
