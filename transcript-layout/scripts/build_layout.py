#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Clean Archival Monograph Builder for transcript-layout v3.1.

Principles:
  - Cover: warm cotton paper (#F5F3EE) + official transparent horizontal logo top-left
    + Title flush-left in upper-middle + speaker & date grounded cleanly near the bottom
    above the subtle acoustic cadence lines (or --cover-image photo). Zero extra lines.
  - Interior: clean full-width high-density reading column (166mm, ~44 CJK chars/line),
    ZERO stray decorative lines on headers/headings/quotes/images; seamless warm-linen
    matte mounting (#F4F2EC) unifies dark PPTs, white diagrams, and portrait photos to
    the exact same 166mm architectural width.
  - Synchronized PDF (Chrome + PyMuPDF Bookmarks, 100% Type0 vector fonts) + Word (.docx)
    + Feishu Cloud Docs Markdown.
"""

from __future__ import annotations

import argparse
import base64
import json
import math
import os
import re
import subprocess
import sys
import time
from dataclasses import dataclass
from html import escape
from pathlib import Path
from typing import Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
from layout_spec import PALETTES, MonographGrid, get_grid  # noqa: E402

CN_NUMS = [
    "一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
    "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十",
]
IMG_RE = re.compile(r"\{\{img:([^|}]*)\|([^}]*)\}\}")
IMG_PAIR_RE = re.compile(r"\{\{img-pair:([^|}]*)\|([^}]*)\}\}")
INLINE_RE = re.compile(r"(\*\*.+?\*\*|`[^`]+`|\[[^\]]+\]\([^)]+\)|(?<!\*)\*[^*]+?\*(?!\*))")


@dataclass
class ImageAsset:
    path: str
    filename: str
    width: int
    height: int
    visual_density: str = "high"

    @property
    def is_portrait(self) -> bool:
        return self.height > self.width * 1.02

    @property
    def aspect_ratio(self) -> float:
        return self.width / float(self.height) if self.height else 1.5

    def html_src(self, inline: bool = False) -> str:
        return file_to_data_uri(self.path) if inline else Path(self.path).resolve().as_uri()


def find_chrome() -> Optional[str]:
    import shutil
    candidates = [
        # Windows
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        # macOS
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        # Linux / PATH
        shutil.which("google-chrome"),
        shutil.which("google-chrome-stable"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("microsoft-edge"),
        shutil.which("chrome"),
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def file_to_data_uri(path: str) -> str:
    ext = Path(path).suffix.lower()
    mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp"}.get(
        ext, "application/octet-stream"
    )
    with open(path, "rb") as f:
        return f"data:{mime};base64,{base64.b64encode(f.read()).decode()}"


def load_images(img_dir: Optional[str]) -> List[ImageAsset]:
    if not img_dir or not os.path.isdir(img_dir):
        return []
    from PIL import Image

    density_map: Dict[str, str] = {}
    st_path = Path(img_dir) / "slides_text.json"
    if st_path.is_file():
        try:
            st = json.loads(st_path.read_text(encoding="utf-8"))
            for s in st.get("slides", []):
                fn = s.get("filename")
                if fn and s.get("visual_density"):
                    density_map[fn] = str(s["visual_density"])
        except Exception:
            pass

    exts = {".jpg", ".jpeg", ".png", ".webp"}
    files = sorted(
        [
            f
            for f in Path(img_dir).iterdir()
            if f.is_file() and f.suffix.lower() in exts and not f.name.startswith("_")
        ],
        key=lambda p: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.name.lower())],
    )
    assets: List[ImageAsset] = []
    for f in files:
        with Image.open(f) as im:
            w, h = im.size
        assets.append(
            ImageAsset(
                path=str(f.resolve()),
                filename=f.name,
                width=w,
                height=h,
                visual_density=density_map.get(f.name, "high"),
            )
        )
    return assets


def load_logo_path(logo_arg: str, assets_dir: str, is_dark_bg: bool = False) -> Optional[str]:
    if logo_arg == "none":
        return None
    if logo_arg:
        p = Path(logo_arg)
        return str(p.resolve()) if p.is_file() else None
    fname = "iflytek_logo_horizontal_white.png" if is_dark_bg else "iflytek_logo_horizontal_dark.png"
    p = Path(assets_dir) / fname
    if p.is_file():
        return str(p.resolve())
    fallback = Path(assets_dir) / "iflytek_logo.png"
    return str(fallback.resolve()) if fallback.is_file() else None


def strip_inline(text: str) -> str:
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = re.sub(r"(?<!\*)\*([^*]+?)\*(?!\*)", r"\1", s)
    return s


def _guard_kinsoku_html(s: str) -> str:
    # Prevent Chrome from breaking a line right before a middle dot (·)
    s = re.sub(r"([\u4e00-\u9fff\da-zA-Z》」”])\s*·\s*([\u4e00-\u9fff\da-zA-Z《「“])", "\\1\u2060·\u2060\\2", s)
    return s.replace("·", "\u2060·\u2060")


def inline_md_to_html(text: str) -> str:
    out = []
    for tok in INLINE_RE.split(text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            out.append(f"<strong>{_guard_kinsoku_html(escape(tok[2:-2], quote=False))}</strong>")
        elif tok.startswith("`") and tok.endswith("`"):
            out.append(f"<code>{escape(tok[1:-1], quote=False)}</code>")
        elif tok.startswith("[") and "](" in tok and tok.endswith(")"):
            m = re.match(r"^\[([^\]]+)\]\(([^)]+)\)$", tok)
            if m:
                out.append(f'<a href="{escape(m.group(2), quote=True)}">{_guard_kinsoku_html(escape(m.group(1), quote=False))}</a>')
            else:
                out.append(_guard_kinsoku_html(escape(tok, quote=False)))
        elif tok.startswith("*") and tok.endswith("*"):
            out.append(f"<em>{_guard_kinsoku_html(escape(tok[1:-1], quote=False))}</em>")
        else:
            out.append(_guard_kinsoku_html(escape(tok, quote=False)))
    return "".join(out)


def split_chapter_num_and_title(raw_title: str, seq_index: int) -> Tuple[str, str]:
    t = raw_title.strip()
    m = re.match(r"^(?:第[一二三四五六七八九十百\d]+[章节部分]|(?:[一二三四五六七八九十]+|\d+)[、.．])\s*(.+)$", t)
    clean_title = m.group(1).strip() if m else t
    return f"{seq_index:02d}", clean_title


def split_caption_label(raw_cap: str, fig_seq: int) -> Tuple[str, str]:
    cap = raw_cap.strip()
    m = re.match(r"^(?:图|Fig\.?)\s*(\d+)\s*[：:.\-—]?\s*(.*)$", cap, re.IGNORECASE)
    if m:
        return f"图 {int(m.group(1)):02d}", m.group(2).strip()
    return f"图 {fig_seq:02d}", cap


def compose_cover_meta_line(meta: Dict[str, str]) -> str:
    parts = []
    if meta.get("speaker"):
        parts.append(meta["speaker"].strip())
    if meta.get("date"):
        parts.append(meta["date"].strip())
    elif meta.get("org"):
        parts.append(meta["org"].strip())
    return "  ·  ".join(parts)


def _split_cover_title_lines(title: str) -> List[str]:
    t = title.strip()
    if len(t) <= 13:
        return [t]
    for sep in ("：", "——"):
        idx = t.find(sep)
        if 3 <= idx <= len(t) - 4:
            return [t[: idx + len(sep)].strip(), t[idx + len(sep) :].strip()]
    # Prefer semantic break after Chinese enumeration comma / comma near balance point
    candidates = []
    for sep in ("、", "，"):
        start = 0
        while True:
            idx = t.find(sep, start)
            if idx < 0:
                break
            if 4 <= idx <= len(t) - 4:
                dist = abs((idx + 1) - len(t) * 0.48)
                candidates.append((dist, idx + 1))
            start = idx + 1
    if candidates:
        candidates.sort()
        cut = candidates[0][1]
        return [t[:cut].strip(), t[cut:].strip()]
    for sep in ("与", "及", "对"):
        idx = t.find(sep)
        if 5 <= idx <= len(t) - 4:
            return [t[:idx].strip(), t[idx:].strip()]
    return [t]


def format_cover_title_html(title: str) -> str:
    return "<br/>".join(escape(line) for line in _split_cover_title_lines(title))


def format_cover_title_docx(title: str) -> str:
    return "\n".join(_split_cover_title_lines(title))


def _is_table_sep(line: str) -> bool:
    s = line.strip()
    if "|" not in s:
        return False
    cells = [c.strip() for c in s.strip("|").split("|")]
    return bool(cells) and all(bool(re.fullmatch(r":?-{2,}:?", c)) for c in cells)


def _split_table_row(line: str) -> List[str]:
    return [c.strip() for c in line.strip().strip("|").split("|")]


def _block_start(s: str, next_line: str = "") -> bool:
    return (
        s.startswith("#")
        or s.startswith(">")
        or bool(re.match(r"^[-*]\s+", s))
        or bool(re.match(r"^\d+[.、]\s+", s))
        or s.startswith("{{img:")
        or s.startswith("{{img-pair:")
        or bool(re.match(r"^-{3,}$|^\*{3,}$", s))
        or ("|" in s and _is_table_sep(next_line))
    )


def parse_markdown(md_text: str, images: List[ImageAsset]):
    lines = md_text.replace("\r\n", "\n").split("\n")
    blocks, chapters, used_files = [], [], set()
    cursor, has_ph, fig_seq = [0], [False], [0]

    def next_img() -> Optional[ImageAsset]:
        if cursor[0] < len(images):
            item = images[cursor[0]]
            cursor[0] += 1
            return item
        return None

    def resolve(ref: str) -> Optional[ImageAsset]:
        ref = ref.strip()
        if not ref:
            return next_img()
        if ref.isdigit():
            n = int(ref) - 1
            if 0 <= n < len(images):
                if n >= cursor[0]:
                    cursor[0] = n + 1
                return images[n]
            return None
        for asset in images:
            if asset.filename == ref or Path(asset.filename).stem == Path(ref).stem:
                return asset
        return None

    def fig_block(ref: str, caption: str):
        has_ph[0] = True
        asset = resolve(ref)
        fig_seq[0] += 1
        lbl, body = split_caption_label(caption, fig_seq[0])
        if asset:
            used_files.add(asset.filename)
            return ("figure", asset, lbl, body)
        return ("missing_figure", ref.strip(), caption.strip())

    def pair_block(refs_str: str, caption: str):
        has_ph[0] = True
        refs = [r.strip() for r in refs_str.split(",") if r.strip()]
        resolved = [resolve(r) for r in refs[:2]]
        fig_seq[0] += 1
        lbl, body = split_caption_label(caption, fig_seq[0])
        if len(resolved) == 2 and all(resolved):
            used_files.add(resolved[0].filename)
            used_files.add(resolved[1].filename)
            return ("figure_pair", resolved[0], resolved[1], lbl, body)
        return ("missing_figure", refs_str.strip(), caption.strip())

    i, n = 0, len(lines)
    while i < n:
        s = lines[i].strip()
        nxt = lines[i + 1].strip() if i + 1 < n else ""
        if not s:
            i += 1
            continue

        mp = IMG_PAIR_RE.fullmatch(s)
        if mp:
            blocks.append(pair_block(mp.group(1), mp.group(2)))
            i += 1
            continue
        m = IMG_RE.fullmatch(s)
        if m:
            blocks.append(fig_block(m.group(1), m.group(2)))
            i += 1
            continue
        if s.startswith("# "):
            t = s[2:].strip()
            chapters.append((1, t))
            blocks.append(("h1", t))
            i += 1
            continue
        if s.startswith("## "):
            t = s[3:].strip()
            chapters.append((2, t))
            blocks.append(("h2", t))
            i += 1
            continue
        if s.startswith("### "):
            t = s[4:].strip()
            chapters.append((3, t))
            blocks.append(("h3", t))
            i += 1
            continue
        if "|" in s and i + 1 < n and _is_table_sep(nxt):
            headers = _split_table_row(s)
            i += 2
            rows = []
            while i < n and lines[i].strip() and "|" in lines[i]:
                row = _split_table_row(lines[i])
                while len(row) < len(headers):
                    row.append("")
                rows.append(row[: len(headers)])
                i += 1
            blocks.append(("table", headers, rows))
            continue
        if s.startswith(">"):
            ql = []
            while i < n and lines[i].lstrip().startswith(">"):
                t = lines[i].lstrip()[1:].strip()
                if t:
                    ql.append(t)
                i += 1
            if ql:
                blocks.append(("quote", ql))
            continue
        if re.match(r"^[-*]\s+", s):
            items = []
            while i < n and re.match(r"^[-*]\s+", lines[i].strip()):
                items.append(re.sub(r"^[-*]\s+", "", lines[i].strip()))
                i += 1
            blocks.append(("ul", items))
            continue
        if re.match(r"^\d+[.、]\s+", s):
            items = []
            while i < n and re.match(r"^\d+[.、]\s+", lines[i].strip()):
                items.append(re.sub(r"^\d+[.、]\s+", "", lines[i].strip()))
                i += 1
            blocks.append(("ol", items))
            continue
        if re.match(r"^-{3,}$|^\*{3,}$", s):
            blocks.append(("hr",))
            i += 1
            continue

        pl = []
        while i < n and lines[i].strip():
            cur = lines[i].strip()
            cur_nxt = lines[i + 1].strip() if i + 1 < n else ""
            if pl and _block_start(cur, cur_nxt):
                break
            pl.append(cur)
            i += 1
        text = " ".join(pl)
        if "{{img:" in text:
            parts = IMG_RE.split(text)
            if parts[0].strip():
                blocks.append(("p", parts[0].strip()))
            k = 1
            while k < len(parts):
                blocks.append(fig_block(parts[k], parts[k + 1]))
                if k + 2 < len(parts) and parts[k + 2].strip():
                    blocks.append(("p", parts[k + 2].strip()))
                k += 3
        else:
            blocks.append(("p", text))

    return blocks, chapters, has_ph[0], used_files


def auto_distribute(blocks, images: List[ImageAsset], used_files: set):
    if not images:
        return blocks
    h1_idx = [i for i, b in enumerate(blocks) if b[0] == "h1"]
    if not h1_idx:
        out, n = [], 0
        step = max(1, len(blocks) // (len(images) + 1))
        for idx, b in enumerate(blocks):
            out.append(b)
            if n < len(images) and (idx + 1) % step == 0:
                used_files.add(images[n].filename)
                out.append(("figure", images[n], f"图 {n + 1:02d}", ""))
                n += 1
        while n < len(images):
            used_files.add(images[n].filename)
            out.append(("figure", images[n], f"图 {n + 1:02d}", ""))
            n += 1
        return out
    h1_idx.append(len(blocks))
    per = max(1, len(images) // max(1, len(h1_idx) - 1))
    out, n = [], 0
    for c in range(len(h1_idx) - 1):
        out.extend(blocks[h1_idx[c] : h1_idx[c + 1]])
        for _ in range(min(per, len(images) - n)):
            used_files.add(images[n].filename)
            out.append(("figure", images[n], f"图 {n + 1:02d}", ""))
            n += 1
    while n < len(images):
        used_files.add(images[n].filename)
        out.append(("figure", images[n], f"图 {n + 1:02d}", ""))
        n += 1
    return out


def content_char_count(blocks) -> int:
    total = 0
    for b in blocks:
        t = b[0]
        if t in ("h1", "h2", "h3", "p"):
            total += len(strip_inline(b[1]))
        elif t in ("quote", "ul", "ol"):
            total += sum(len(strip_inline(x)) for x in b[1])
        elif t == "table":
            total += sum(len(strip_inline(c)) for c in b[1])
            total += sum(len(strip_inline(c)) for r in b[2] for c in r)
    return total


def split_parts(blocks, threshold: int = 8, min_chars: int = 5000, per_part: int = 4):
    if threshold <= 0:
        return blocks
    h1_pos = [i for i, b in enumerate(blocks) if b[0] == "h1"]
    if len(h1_pos) < threshold or content_char_count(blocks) < min_chars:
        return blocks
    group_starts = set(h1_pos[::per_part])
    out, part_n = [], 0
    for idx, b in enumerate(blocks):
        if idx in group_starts:
            part_n += 1
            cn = CN_NUMS[part_n - 1] if part_n <= len(CN_NUMS) else str(part_n)
            out.append(("part", f"第{cn}部分"))
        out.append(b)
    return out


# ========== Cover (Balanced Gravity: Logo top-left, Title upper-middle, Meta grounded at bottom) ==========


def generate_cadence_svg(line_color: str, accent_color: str, seed_text: str) -> str:
    seed = sum((i + 1) * ord(ch) for i, ch in enumerate(seed_text or "monograph"))
    phase1 = (seed % 31) * 0.19
    phase2 = ((seed // 7) % 23) * 0.27
    bars = []
    n_lines = 84
    w, h = 680.0, 150.0
    step = w / (n_lines - 1)
    baseline = h * 0.62

    for i in range(n_lines):
        t = i / float(n_lines - 1)
        env = math.sin(math.pi * t) ** 1.35
        wave = 0.52 + 0.28 * math.sin(t * 7.2 + phase1) + 0.20 * math.cos(t * 14.5 + phase2)
        amp_up = max(4.0, env * wave * 74.0)
        amp_dn = max(3.0, env * (0.65 + 0.35 * math.sin(t * 5.0 + phase2)) * 42.0)
        x = round(i * step, 2)
        y1 = round(baseline - amp_up, 2)
        y2 = round(baseline + amp_dn, 2)
        is_peak = i == int(n_lines * 0.62)
        col = accent_color if is_peak else line_color
        sw = "1.1" if is_peak else "0.75"
        op = "0.72" if is_peak else f"{0.42 + 0.45 * env:.2f}"
        bars.append(f'<line x1="{x}" y1="{y1}" x2="{x}" y2="{y2}" stroke="{col}" stroke-width="{sw}" opacity="{op}"/>')

    return (
        f'<svg class="cadence-svg" viewBox="0 0 {int(w)} {int(h)}" preserveAspectRatio="none" '
        f'xmlns="http://www.w3.org/2000/svg">{"".join(bars)}</svg>'
    )


def build_cover_html(
    meta: Dict[str, str],
    grid: MonographGrid,
    palette: Dict[str, str],
    is_dark: bool,
    logo_path: Optional[str],
    cover_image_path: Optional[str],
    inline_images: bool,
) -> Tuple[str, str]:
    logo_src = (
        file_to_data_uri(logo_path)
        if (logo_path and inline_images)
        else (Path(logo_path).resolve().as_uri() if logo_path else "")
    )
    logo_html = f'<img class="cover-logo" src="{logo_src}"/>' if logo_src else ""

    cov_img_src = ""
    if cover_image_path and os.path.isfile(cover_image_path):
        cov_img_src = (
            file_to_data_uri(cover_image_path)
            if inline_images
            else Path(cover_image_path).resolve().as_uri()
        )

    title_html = format_cover_title_html(meta["title"])
    event_text = (meta.get("event") or "").strip()
    meta_line = compose_cover_meta_line(meta)
    meta_parts = []
    if event_text:
        meta_parts.append(f'<div class="cover-event">{escape(event_text)}</div>')
    if meta_line:
        meta_parts.append(f'<div class="cover-meta">{escape(meta_line)}</div>')
    meta_html = f'<div class="cover-meta-block">{"".join(meta_parts)}</div>' if meta_parts else ""

    bg = palette["cover_bg"]
    fg = "#FFFFFF" if is_dark else palette["ink"]
    fg_muted = "rgba(255,255,255,0.68)" if is_dark else palette["muted"]
    line_col = palette["cover_line"]
    accent = "#FFFFFF" if is_dark else palette["brand"]

    if cov_img_src:
        mid_visual = f'<div class="cover-photo"><img src="{cov_img_src}"/></div>'
    else:
        mid_visual = f'<div class="cover-cadence">{generate_cadence_svg(line_col, accent, meta["title"])}</div>'

    css = f"""
.cover {{
  page: coverpage; break-after: page;
  width: 210mm; height: 296.5mm; overflow: hidden;
  background: {bg};
  padding: 24mm {grid.margin_right_mm}mm 26mm {grid.margin_left_mm}mm;
  display: flex; flex-direction: column; justify-content: space-between;
}}
.cover-head {{ min-height: 11mm; }}
.cover-logo {{ width: 33mm; height: auto; display: block; opacity: 0.94; }}
.cover-hero {{
  margin-top: 32mm;
  max-width: 152mm;
}}
.cover-title {{
  font-family: {grid.css_display};
  font-size: 27pt;
  font-weight: 400;
  color: {fg};
  line-height: 1.42;
  letter-spacing: 0.02em;
}}
.cover-foot {{
  margin-top: auto;
  display: flex;
  flex-direction: column;
  gap: 10mm;
}}
.cover-cadence {{
  width: 100%;
  height: 40mm;
}}
.cadence-svg {{ width: 100%; height: 100%; display: block; }}
.cover-photo {{
  width: 100%;
  height: 88mm;
  overflow: hidden;
}}
.cover-photo img {{ width: 100%; height: 100%; object-fit: cover; display: block; }}
.cover-meta-block {{
  display: flex;
  flex-direction: column;
  gap: 3.5pt;
}}
.cover-event {{
  font-family: {grid.css_sans};
  font-size: 9.5pt;
  font-weight: 400;
  color: {fg};
  opacity: 0.78;
  letter-spacing: 0.08em;
}}
.cover-meta {{
  font-family: {grid.css_sans};
  font-size: 9.2pt;
  font-weight: 400;
  color: {fg_muted};
  letter-spacing: 0.1em;
}}
"""
    html = f"""<div class="cover">
  <div class="cover-head">{logo_html}</div>
  <div class="cover-hero">
    <div class="cover-title">{title_html}</div>
  </div>
  <div class="cover-foot">
    {mid_visual}
    {meta_html}
  </div>
</div>"""
    return css, html


# ========== Interior HTML / CSS (High-Density Single Column, Zero Stray Lines, Seamless Matte Mounting) ==========


def blocks_to_html(blocks, inline_images: bool = False) -> str:
    out = []
    h1_seq = 0
    first_h1_after_break = True

    for b in blocks:
        t = b[0]
        if t == "h1":
            h1_seq += 1
            num_lbl, clean_t = split_chapter_num_and_title(b[1], h1_seq)
            cls = "chapter first" if first_h1_after_break else "chapter"
            first_h1_after_break = False
            out.append(
                f'<h1 class="{cls}">'
                f'<span class="ch-num">{escape(num_lbl)}</span>'
                f'<span class="ch-title">{inline_md_to_html(clean_t)}</span>'
                f"</h1>"
            )
        elif t == "h2":
            first_h1_after_break = False
            out.append(f'<h2 class="section">{inline_md_to_html(b[1])}</h2>')
        elif t == "h3":
            first_h1_after_break = False
            out.append(f'<h3 class="sub">{inline_md_to_html(b[1])}</h3>')
        elif t == "p":
            first_h1_after_break = False
            out.append(f"<p>{inline_md_to_html(b[1])}</p>")
        elif t == "figure":
            first_h1_after_break = False
            asset, lbl, cap_body = b[1], b[2], b[3]
            cls = "portrait" if asset.is_portrait else ("landscape low-density" if asset.visual_density == "low" else "landscape")
            cap_inner = f'<span class="fig-idx">{escape(lbl)}</span>' + (
                f'<span class="fig-desc">{escape(cap_body)}</span>' if cap_body else ""
            )
            out.append(
                f'<figure class="plate {cls}">'
                f'<div class="mat"><img src="{asset.html_src(inline_images)}"/></div>'
                f"<figcaption>{cap_inner}</figcaption>"
                "</figure>"
            )
        elif t == "figure_pair":
            first_h1_after_break = False
            a1, a2, lbl, cap_body = b[1], b[2], b[3], b[4]
            cap_inner = f'<span class="fig-idx">{escape(lbl)}</span>' + (
                f'<span class="fig-desc">{escape(cap_body)}</span>' if cap_body else ""
            )
            out.append(
                '<figure class="plate pair">'
                '<div class="mat pair-mat">'
                f'<div class="pair-cell"><img src="{a1.html_src(inline_images)}"/></div>'
                f'<div class="pair-cell"><img src="{a2.html_src(inline_images)}"/></div>'
                "</div>"
                f"<figcaption>{cap_inner}</figcaption>"
                "</figure>"
            )
        elif t == "missing_figure":
            out.append(f'<p class="missing">[图片缺失：{escape(b[1] or b[2])}]</p>')
        elif t == "quote":
            first_h1_after_break = False
            inner = "<br/>".join(inline_md_to_html(x) for x in b[1])
            out.append(f'<blockquote class="pullquote">{inner}</blockquote>')
        elif t == "ul":
            first_h1_after_break = False
            items = "".join(f"<li>{inline_md_to_html(x)}</li>" for x in b[1])
            out.append(f'<ul class="bul">{items}</ul>')
        elif t == "ol":
            first_h1_after_break = False
            items = "".join(f"<li>{inline_md_to_html(x)}</li>" for x in b[1])
            out.append(f'<ol class="ord">{items}</ol>')
        elif t == "table":
            first_h1_after_break = False
            ths = "".join(f"<th>{inline_md_to_html(c)}</th>" for c in b[1])
            trs = [f'<tr>{"".join(f"<td>{inline_md_to_html(c)}</td>" for c in row)}</tr>' for row in b[2]]
            out.append(
                f'<table class="ed-table"><thead><tr>{ths}</tr></thead><tbody>{"".join(trs)}</tbody></table>'
            )
        elif t == "hr":
            out.append('<div class="ornament">· &nbsp; · &nbsp; ·</div>')
        elif t == "part":
            first_h1_after_break = True
            out.append(f'<div class="part-page"><div class="part-label">{escape(b[1])}</div></div>')
    return "\n".join(out)


def build_toc_html(blocks) -> str:
    items, h1_seq = [], 0
    for b in blocks:
        if b[0] == "part":
            items.append(f'<li class="toc-part">{escape(b[1])}</li>')
        elif b[0] == "h1":
            h1_seq += 1
            num_lbl, clean_t = split_chapter_num_and_title(b[1], h1_seq)
            items.append(
                f'<li class="toc-h1"><span class="toc-num">{escape(num_lbl)}</span>'
                f'<span>{escape(strip_inline(clean_t))}</span></li>'
            )
        elif b[0] == "h2":
            items.append(f'<li class="toc-h2">{escape(strip_inline(b[1]))}</li>')
    if not items:
        return ""
    return '<div class="toc-page"><div class="toc-title">目录</div><ul class="toc-list">' + "".join(items) + "</ul></div>"


def build_html(
    blocks,
    meta: Dict[str, str],
    grid: MonographGrid,
    palette: Dict[str, str],
    is_dark_cover: bool,
    logo_path: Optional[str],
    cover_image_path: Optional[str] = None,
    include_toc: bool = False,
    inline_images: bool = False,
) -> str:
    brand = palette["brand"]
    ink = palette["ink"]
    muted = palette["muted"]
    subtle = palette["subtle"]
    rule = palette["rule"]
    mat_bg = palette["mat_bg"]

    cover_css, cover_html = build_cover_html(
        meta, grid, palette, is_dark_cover, logo_path, cover_image_path, inline_images
    )
    toc_html = build_toc_html(blocks) if include_toc else ""

    header_title = meta["title"] if len(meta["title"]) <= 34 else meta["title"][:33] + "…"
    header_css_text = header_title.replace("\\", "\\\\").replace('"', '\\"')

    return f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>{escape(meta["title"])}</title>
<style>
@page {{
  size: A4;
  margin: {grid.margin_top_mm}mm {grid.margin_right_mm}mm {grid.margin_bottom_mm}mm {grid.margin_left_mm}mm;
  @top-left {{
    content: "{header_css_text}";
    font-family: {grid.css_sans};
    font-size: {grid.header_size_pt}pt;
    color: {subtle};
    letter-spacing: 0.04em;
    vertical-align: bottom;
    padding-bottom: 5.5mm;
  }}
  @top-right {{
    content: counter(page);
    font-family: {grid.css_sans};
    font-size: {grid.header_size_pt}pt;
    color: {subtle};
    font-variant-numeric: tabular-nums;
    letter-spacing: 0.08em;
    vertical-align: bottom;
    padding-bottom: 5.5mm;
  }}
}}
@page coverpage {{
  margin: 0;
  @top-left {{ content: none; }}
  @top-right {{ content: none; }}
}}
@page partpage {{
  margin: 0;
  @top-left {{ content: none; }}
  @top-right {{ content: none; }}
}}
@page tocpage {{
  @top-left {{ content: none; }}
  @top-right {{ content: none; }}
}}

* {{ box-sizing: border-box; }}
html {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
body {{
  font-family: {grid.css_serif};
  font-size: {grid.body_size_pt}pt;
  line-height: {grid.line_height};
  color: {ink};
  margin: 0;
  background: #FFFFFF;
  font-kerning: normal;
  line-break: strict;
  word-break: normal;
  overflow-wrap: break-word;
  text-autospace: normal;
  text-spacing-trim: normal;
  hanging-punctuation: allow-end;
}}

{cover_css}

.toc-page {{ page: tocpage; break-after: page; padding-top: 6mm; }}
.toc-title {{ font-family: {grid.css_display}; font-size: 15pt; font-weight: 400; color: {ink}; letter-spacing: 0.35em; margin-bottom: 18px; }}
.toc-list {{ list-style: none; padding: 0; margin: 0; }}
.toc-part {{ font-family: {grid.css_sans}; font-size: 8.4pt; color: {muted}; letter-spacing: 0.14em; margin: 16px 0 6px; }}
.toc-h1 {{ font-family: {grid.css_serif}; font-size: 10pt; color: {ink}; padding: 5.5px 0; display: flex; align-items: baseline; gap: 12px; }}
.toc-num {{ font-family: {grid.css_sans}; font-size: 8.4pt; color: {brand}; min-width: 20px; font-variant-numeric: tabular-nums; }}
.toc-h2 {{ font-size: 9pt; color: {muted}; padding: 3px 0 3px 32px; }}

.part-page {{
  page: partpage; break-before: page; break-after: page;
  width: 210mm; height: 296.5mm; overflow: hidden;
  background: {palette["cover_bg"] if not is_dark_cover else "#FFFFFF"};
  display: flex; align-items: center;
  padding-left: {grid.margin_left_mm}mm;
}}
.part-label {{ font-family: {grid.css_display}; font-size: 22pt; font-weight: 400; color: {ink}; letter-spacing: 0.22em; }}

/* Chapter Heading — crisp single baseline, ZERO stray lines or sidebars */
h1.chapter {{
  display: flex;
  align-items: baseline;
  gap: 10px;
  margin: 26px 0 11px;
  font-weight: 400;
  break-after: avoid; page-break-after: avoid; break-inside: avoid;
}}
h1.chapter.first {{ margin-top: 2px; }}
.ch-num {{
  font-family: {grid.css_sans};
  font-size: 10pt;
  font-weight: 700;
  color: {brand};
  letter-spacing: 0.08em;
  font-variant-numeric: tabular-nums;
  flex-shrink: 0;
}}
.ch-title {{
  font-family: {grid.css_display};
  font-size: {grid.h1_size_pt}pt;
  color: {ink};
  line-height: 1.4;
  letter-spacing: 0.015em;
}}

/* Subheadings — pure typographic weight & whitespace */
h2.section {{
  font-family: {grid.css_display};
  font-size: {grid.h2_size_pt}pt;
  font-weight: 400;
  line-height: 1.45;
  color: {ink};
  margin: 18px 0 7px;
  break-after: avoid; page-break-after: avoid; break-inside: avoid;
}}
h3.sub {{
  font-family: {grid.css_display};
  font-size: {grid.h3_size_pt}pt;
  font-weight: 400;
  line-height: 1.45;
  color: {muted};
  margin: 13px 0 5px;
  break-after: avoid; page-break-after: avoid; break-inside: avoid;
}}

/* High-Density Comfortable Reading Paragraphs */
p {{
  text-indent: {grid.first_line_indent_em}em;
  margin: 0 0 {grid.para_after_pt}pt;
  text-align: justify; text-justify: inter-ideograph; text-wrap: pretty;
  orphans: 2; widows: 2;
}}
p.missing {{ color: {brand}; text-indent: 0; font-family: {grid.css_sans}; font-size: 8.5pt; }}
strong {{ font-weight: 600; color: {ink}; }}
code {{ font-family: {grid.css_mono}; font-size: 0.88em; color: {ink}; padding: 0 2px; }}
a {{ color: {ink}; text-decoration: none; border-bottom: 0.5pt solid {muted}; }}

/* Pull-Quote — serene literary indentation, ZERO border lines or grey boxes */
blockquote.pullquote {{
  margin: 14px 0 16px;
  padding: 0 14px 0 22px;
  font-family: {grid.css_serif};
  font-size: {grid.quote_size_pt}pt;
  line-height: 1.78;
  color: {muted};
  text-align: justify; text-wrap: pretty;
  break-inside: avoid; page-break-inside: avoid;
}}

/* Seamless Warm-Linen Exhibition Plate (ZERO borders, full 166mm architectural alignment) */
figure.plate {{
  margin: 15px 0 17px;
  width: 100%;
  break-inside: avoid; page-break-inside: avoid;
}}
.mat {{
  background: {mat_bg};
  padding: {grid.mat_pad_y_mm}mm {grid.mat_pad_x_mm}mm;
  display: flex;
  justify-content: center;
  align-items: center;
}}
figure.plate.landscape .mat img {{
  display: block;
  max-width: 100%;
  max-height: {grid.img_landscape_max_h_mm}mm;
  width: auto; height: auto;
}}
figure.plate.landscape.low-density .mat img {{
  max-height: {grid.img_low_density_max_h_mm}mm;
}}
figure.plate.portrait .mat img {{
  display: block;
  max-width: 68%;
  max-height: {grid.img_portrait_max_h_mm}mm;
  width: auto; height: auto;
}}
.pair-mat {{ gap: 5.5mm; }}
.pair-cell {{ flex: 1; display: flex; justify-content: center; align-items: center; }}
.pair-cell img {{
  display: block;
  max-width: 100%;
  max-height: {grid.img_pair_max_h_mm}mm;
  width: auto; height: auto;
}}
figure.plate figcaption {{
  margin-top: 6px;
  font-family: {grid.css_sans};
  font-size: {grid.caption_size_pt}pt;
  line-height: 1.5;
  color: {muted};
  display: flex;
  align-items: baseline;
  gap: 8px;
}}
.fig-idx {{
  color: {brand};
  font-weight: 600;
  letter-spacing: 0.06em;
  font-variant-numeric: tabular-nums;
  flex-shrink: 0;
}}
.fig-desc {{ color: {muted}; }}

/* Lists */
ul.bul, ol.ord {{ margin: 6px 0 10px; padding-left: 1.6em; }}
ul.bul li, ol.ord li {{ margin: 3px 0; text-align: justify; text-justify: inter-ideograph; orphans: 2; widows: 2; }}
ul.bul li::marker {{ color: {subtle}; }}
ol.ord li::marker {{ font-family: {grid.css_sans}; font-size: 0.88em; color: {muted}; }}

/* Pure Three-Line Table */
table.ed-table {{
  width: 100%; border-collapse: collapse; margin: 14px 0 16px;
  font-family: {grid.css_sans}; font-size: 8.8pt; line-height: 1.56;
}}
table.ed-table thead {{ display: table-header-group; }}
table.ed-table tr {{ break-inside: avoid; page-break-inside: avoid; }}
table.ed-table th {{
  font-weight: 600; color: {ink}; text-align: left; padding: 6px 7px;
  border-top: 0.85pt solid {ink}; border-bottom: 0.5pt solid {ink};
}}
table.ed-table td {{ color: {ink}; padding: 6px 7px; border-bottom: 0.4pt solid {rule}; vertical-align: top; }}
table.ed-table tbody tr:last-child td {{ border-bottom: 0.85pt solid {ink}; }}

.ornament {{ text-align: center; color: {subtle}; font-size: 10pt; margin: 16px 0; letter-spacing: 0.4em; }}
</style>
</head>
<body>

{cover_html}
{toc_html}
{blocks_to_html(blocks, inline_images=inline_images)}
</body>
</html>
'''


# ========== Feishu Cloud Docs Markdown Builder ==========


def blocks_to_markdown(blocks, meta: Dict[str, str], img_rel: str) -> str:
    out = []
    meta_line = compose_cover_meta_line(meta)
    if meta_line:
        out.append(f"> {meta_line}")
        out.append("")
    for b in blocks:
        t = b[0]
        if t == "h1":
            out.append(f"# {b[1]}")
        elif t == "h2":
            out.append(f"## {b[1]}")
        elif t == "h3":
            out.append(f"### {b[1]}")
        elif t == "p":
            out.append(b[1])
        elif t == "figure":
            asset, lbl, cap = b[1], b[2], b[3]
            out.append(f"![{f'{lbl} {cap}'.strip()}]({img_rel}/{asset.filename})")
        elif t == "figure_pair":
            a1, a2, lbl, cap = b[1], b[2], b[3], b[4]
            full_cap = f"{lbl} {cap}".strip()
            out.append(f"![{full_cap}]({img_rel}/{a1.filename})")
            out.append(f"![{full_cap}]({img_rel}/{a2.filename})")
        elif t == "missing_figure":
            out.append(f"[图片缺失：{b[1] or b[2]}]")
        elif t == "quote":
            out.append("\n".join(f"> {x}" for x in b[1]))
        elif t == "ul":
            out.append("\n".join(f"- {x}" for x in b[1]))
        elif t == "ol":
            out.append("\n".join(f"{idx + 1}. {x}" for idx, x in enumerate(b[1])))
        elif t == "table":
            out.append("| " + " | ".join(b[1]) + " |")
            out.append("| " + " | ".join("---" for _ in b[1]) + " |")
            for row in b[2]:
                out.append("| " + " | ".join(row) + " |")
        elif t == "hr":
            out.append("---")
        elif t == "part":
            out.append(f"---\n\n# {b[1]}")
        out.append("")
    return "\n".join(out).rstrip() + "\n"


# ========== Word (.docx) Synchronized Clean Builder ==========


def _set_run_font(run, font_name: str, size_pt: Optional[float] = None, color_hex: Optional[str] = None, bold=None, italic=None):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), font_name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if color_hex:
        run.font.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def _add_formatted_runs(p, text: str, grid: MonographGrid, palette: Dict[str, str], font_override: Optional[str] = None, size_pt: Optional[float] = None, base_color: Optional[str] = None):
    sz = size_pt or grid.body_size_pt
    col = base_color or palette["ink"]
    fn = font_override or grid.docx_serif
    for tok in INLINE_RE.split(text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            _set_run_font(p.add_run(tok[2:-2]), fn, sz, palette["ink"], bold=True)
        elif tok.startswith("`") and tok.endswith("`"):
            _set_run_font(p.add_run(tok[1:-1]), grid.docx_mono, sz * 0.88, palette["ink"])
        elif tok.startswith("[") and "](" in tok and tok.endswith(")"):
            m = re.match(r"^\[([^\]]+)\]\(([^)]+)\)$", tok)
            _set_run_font(p.add_run(m.group(1) if m else tok), fn, sz, palette["ink"])
        elif tok.startswith("*") and tok.endswith("*"):
            _set_run_font(p.add_run(tok[1:-1]), fn, sz, col, italic=True)
        else:
            _set_run_font(p.add_run(tok), fn, sz, col)


def _set_outline_level(p, level: int):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), str(level))
    p._p.get_or_add_pPr().append(ol)


def _add_page_field(p, field_name: str, font_name: str, size_pt: float, color_hex: str):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    for ftype, txt in (("begin", None), (None, f" {field_name} "), ("separate", None), ("end", None)):
        r = p.add_run()
        _set_run_font(r, font_name, size_pt, color_hex)
        if ftype:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), ftype)
            r._r.append(el)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = txt
            r._r.append(el)


def _set_cell_margins(cell, top=60, bottom=60, left=80, right=80):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    cell._tc.get_or_add_tcPr().append(tcMar)


def _set_cell_borders(cell, **sides):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, spec in sides.items():
        el = OxmlElement(f"w:{side}")
        if spec is None:
            el.set(qn("w:val"), "none")
        else:
            val, sz, color = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color.lstrip("#"))
        tcBorders.append(el)


def _set_cell_shading(cell, fill_hex: str):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex.lstrip("#"))
    cell._tc.get_or_add_tcPr().append(shd)


def _set_cell_valign(cell, valign: str = "center"):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), valign)
    cell._tc.get_or_add_tcPr().append(va)


def _set_row_height(row, mm_val: float, rule: str = "exact"):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    trH = OxmlElement("w:trHeight")
    trH.set(qn("w:val"), str(int(round(mm_val * 56.6929))))
    trH.set(qn("w:hRule"), rule)
    row._tr.get_or_add_trPr().append(trH)


def _set_row_cant_split(row):
    from docx.oxml import OxmlElement

    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def _set_row_header(row):
    from docx.oxml import OxmlElement

    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def _remove_table_borders(table):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    table._tbl.tblPr.append(borders)


def _calc_docx_img_size_mm(asset: ImageAsset, max_w_mm: float, max_h_mm: float) -> Tuple[float, float]:
    w_mm = max_w_mm
    h_mm = w_mm / asset.aspect_ratio
    if h_mm > max_h_mm:
        h_mm = max_h_mm
        w_mm = h_mm * asset.aspect_ratio
    return w_mm, h_mm


def build_docx(
    blocks,
    meta: Dict[str, str],
    grid: MonographGrid,
    palette: Dict[str, str],
    is_dark_cover: bool,
    logo_path: Optional[str],
    cover_image_path: Optional[str],
    docx_path: str,
    include_toc: bool = False,
):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    doc = Document()
    doc.core_properties.title = meta["title"]
    doc.core_properties.author = meta.get("speaker") or meta.get("org") or ""

    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(grid.margin_top_mm)
    sec.bottom_margin = Mm(grid.margin_bottom_mm)
    sec.left_margin = Mm(grid.margin_left_mm)
    sec.right_margin = Mm(grid.margin_right_mm)
    sec.header_distance = Mm(10)
    sec.footer_distance = Mm(10)
    sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = grid.docx_serif
    rFonts = normal.element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), grid.docx_serif)
    normal.font.size = Pt(grid.body_size_pt)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(grid.para_after_pt)
    normal.paragraph_format.line_spacing = grid.line_height
    normal.paragraph_format.widow_control = True

    # Airy running header (ZERO border line!) — title left, PAGE right
    hdr_p = sec.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hdr_p.paragraph_format.tab_stops.add_tab_stop(Mm(grid.content_width_mm), WD_TAB_ALIGNMENT.RIGHT)
    ht = meta["title"] if len(meta["title"]) <= 34 else meta["title"][:33] + "…"
    _set_run_font(hdr_p.add_run(ht + "\t"), grid.docx_sans, grid.header_size_pt, palette["subtle"])
    _add_page_field(hdr_p, "PAGE", grid.docx_sans, grid.header_size_pt, palette["subtle"])

    CENTER = WD_ALIGN_PARAGRAPH.CENTER
    JUSTIFY = WD_ALIGN_PARAGRAPH.JUSTIFY
    content_w = grid.content_width_mm
    content_h = grid.content_height_mm - 8.0
    meta_line = compose_cover_meta_line(meta)

    # ===== Balanced Cover (Logo top-left, Title upper-middle, Meta grounded at bottom) =====
    cover_tbl = doc.add_table(rows=3, cols=1)
    cover_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover_tbl.autofit = False
    _remove_table_borders(cover_tbl)
    for row in cover_tbl.rows:
        row.cells[0].width = Mm(content_w)
        _set_row_cant_split(row)
        _set_cell_shading(row.cells[0], palette["cover_bg"])

    _set_row_height(cover_tbl.rows[0], 30.0, "exact")
    _set_row_height(cover_tbl.rows[1], max(125.0, content_h - 108.0), "exact")
    _set_row_height(cover_tbl.rows[2], 74.0, "exact")

    fg = "FFFFFF" if is_dark_cover else palette["ink"]
    fg_muted = "C4CDD6" if is_dark_cover else palette["muted"]

    c0 = cover_tbl.rows[0].cells[0]
    _set_cell_valign(c0, "top")
    _set_cell_margins(c0, top=180, bottom=60, left=180, right=180)
    if logo_path:
        c0.paragraphs[0].add_run().add_picture(logo_path, width=Mm(33))

    c1 = cover_tbl.rows[1].cells[0]
    _set_cell_valign(c1, "top")
    _set_cell_margins(c1, top=720, bottom=80, left=180, right=180)
    pt = c1.paragraphs[0]
    pt.paragraph_format.space_after = Pt(0)
    pt.paragraph_format.line_spacing = 1.4
    _set_run_font(pt.add_run(format_cover_title_docx(meta["title"])), grid.docx_display, 26.0, fg, bold=False)

    c2 = cover_tbl.rows[2].cells[0]
    _set_cell_valign(c2, "bottom")
    _set_cell_margins(c2, top=60, bottom=220, left=180, right=180)
    event_text = (meta.get("event") or "").strip()
    if cover_image_path and os.path.isfile(cover_image_path):
        pi = c2.paragraphs[0]
        pi.alignment = CENTER
        pi.paragraph_format.space_after = Pt(12)
        pi.add_run().add_picture(cover_image_path, width=Mm(content_w - 8))
        if event_text:
            pe = c2.add_paragraph()
            pe.paragraph_format.space_after = Pt(3)
            _set_run_font(pe.add_run(event_text), grid.docx_sans, 9.5, fg)
        if meta_line:
            pm = c2.add_paragraph()
            _set_run_font(pm.add_run(meta_line), grid.docx_sans, 9.2, fg_muted)
    else:
        first_p = c2.paragraphs[0]
        if event_text:
            first_p.paragraph_format.space_after = Pt(3 if meta_line else 0)
            _set_run_font(first_p.add_run(event_text), grid.docx_sans, 9.5, fg)
            if meta_line:
                pm = c2.add_paragraph()
                _set_run_font(pm.add_run(meta_line), grid.docx_sans, 9.2, fg_muted)
        elif meta_line:
            _set_run_font(first_p.add_run(meta_line), grid.docx_sans, 9.2, fg_muted)

    doc.add_page_break()
    at_page_top = True

    def ensure_page_break():
        nonlocal at_page_top
        if not at_page_top:
            doc.add_page_break()
            at_page_top = True

    if include_toc:
        p_tt = doc.add_paragraph()
        p_tt.paragraph_format.space_after = Pt(14)
        _set_run_font(p_tt.add_run("目  录"), grid.docx_display, 15.0, palette["ink"], bold=False)
        h1_toc = 0
        for b in blocks:
            if b[0] == "h1":
                h1_toc += 1
                num_lbl, clean_t = split_chapter_num_and_title(b[1], h1_toc)
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(4)
                _set_run_font(p.add_run(f"{num_lbl}   "), grid.docx_sans, 8.4, palette["brand"])
                _set_run_font(p.add_run(strip_inline(clean_t)), grid.docx_serif, 10.0, palette["ink"])
        at_page_top = False
        ensure_page_break()

    indent_pt = grid.body_size_pt * grid.first_line_indent_em
    h1_seq = 0
    first_h1_after_break = True

    for b in blocks:
        t = b[0]
        if t == "part":
            ensure_page_break()
            ptbl = doc.add_table(rows=1, cols=1)
            ptbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            ptbl.autofit = False
            _remove_table_borders(ptbl)
            ptbl.rows[0].cells[0].width = Mm(content_w)
            _set_row_height(ptbl.rows[0], max(210.0, content_h - 10.0), "exact")
            _set_row_cant_split(ptbl.rows[0])
            cell = ptbl.rows[0].cells[0]
            _set_cell_valign(cell, "center")
            _set_run_font(cell.paragraphs[0].add_run(b[1]), grid.docx_display, 22.0, palette["ink"], bold=False)
            at_page_top = False
            ensure_page_break()
            first_h1_after_break = True

        elif t == "h1":
            h1_seq += 1
            num_lbl, clean_t = split_chapter_num_and_title(b[1], h1_seq)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2 if first_h1_after_break else 20)
            p.paragraph_format.space_after = Pt(9)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.keep_together = True
            _set_outline_level(p, 0)
            _set_run_font(p.add_run(f"{num_lbl}  "), grid.docx_sans, 10.0, palette["brand"], bold=True)
            _set_run_font(p.add_run(strip_inline(clean_t)), grid.docx_display, grid.h1_size_pt, palette["ink"], bold=False)
            at_page_top = False
            first_h1_after_break = False

        elif t == "h2":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.keep_together = True
            _set_outline_level(p, 1)
            _set_run_font(p.add_run(strip_inline(b[1])), grid.docx_display, grid.h2_size_pt, palette["ink"], bold=False)
            at_page_top = False
            first_h1_after_break = False

        elif t == "h3":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.keep_together = True
            _set_outline_level(p, 2)
            _set_run_font(p.add_run(strip_inline(b[1])), grid.docx_display, grid.h3_size_pt, palette["muted"], bold=False)
            at_page_top = False
            first_h1_after_break = False

        elif t == "p":
            p = doc.add_paragraph()
            p.alignment = JUSTIFY
            p.paragraph_format.first_line_indent = Pt(indent_pt)
            p.paragraph_format.space_after = Pt(grid.para_after_pt)
            p.paragraph_format.line_spacing = grid.line_height
            p.paragraph_format.widow_control = True
            _add_formatted_runs(p, b[1], grid, palette)
            at_page_top = False
            first_h1_after_break = False

        elif t == "figure":
            asset, lbl, cap_body = b[1], b[2], b[3]
            mtbl = doc.add_table(rows=1, cols=1)
            mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            mtbl.autofit = False
            _remove_table_borders(mtbl)
            _set_row_cant_split(mtbl.rows[0])
            mc = mtbl.rows[0].cells[0]
            mc.width = Mm(content_w)
            _set_cell_shading(mc, palette["mat_bg"])
            _set_cell_margins(mc, top=320, bottom=320, left=340, right=340)
            max_w = (content_w - 14.0) * (0.68 if asset.is_portrait else 1.0)
            max_h = grid.img_portrait_max_h_mm if asset.is_portrait else grid.img_landscape_max_h_mm
            w_mm, _ = _calc_docx_img_size_mm(asset, max_w, max_h)
            pi = mc.paragraphs[0]
            pi.alignment = CENTER
            pi.paragraph_format.space_after = Pt(0)
            pi.paragraph_format.keep_with_next = True
            pi.add_run().add_picture(asset.path, width=Mm(w_mm))

            cp = doc.add_paragraph()
            cp.paragraph_format.space_before = Pt(4)
            cp.paragraph_format.space_after = Pt(11)
            cp.paragraph_format.line_spacing = 1.45
            _set_run_font(cp.add_run(lbl), grid.docx_sans, grid.caption_size_pt, palette["brand"], bold=True)
            if cap_body:
                _set_run_font(cp.add_run("  " + cap_body), grid.docx_sans, grid.caption_size_pt, palette["muted"])
            at_page_top = False
            first_h1_after_break = False

        elif t == "figure_pair":
            a1, a2, lbl, cap_body = b[1], b[2], b[3], b[4]
            mtbl = doc.add_table(rows=1, cols=2)
            mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            mtbl.autofit = False
            _remove_table_borders(mtbl)
            _set_row_cant_split(mtbl.rows[0])
            col_w = content_w / 2.0
            for idx, asset in enumerate((a1, a2)):
                mc = mtbl.rows[0].cells[idx]
                mc.width = Mm(col_w)
                _set_cell_valign(mc, "center")
                _set_cell_shading(mc, palette["mat_bg"])
                _set_cell_margins(mc, top=300, bottom=300, left=200, right=200)
                w_mm, _ = _calc_docx_img_size_mm(asset, col_w - 10.0, grid.img_pair_max_h_mm)
                pi = mc.paragraphs[0]
                pi.alignment = CENTER
                pi.paragraph_format.space_after = Pt(0)
                pi.paragraph_format.keep_with_next = True
                pi.add_run().add_picture(asset.path, width=Mm(w_mm))

            cp = doc.add_paragraph()
            cp.paragraph_format.space_before = Pt(4)
            cp.paragraph_format.space_after = Pt(11)
            _set_run_font(cp.add_run(lbl), grid.docx_sans, grid.caption_size_pt, palette["brand"], bold=True)
            if cap_body:
                _set_run_font(cp.add_run("  " + cap_body), grid.docx_sans, grid.caption_size_pt, palette["muted"])
            at_page_top = False
            first_h1_after_break = False

        elif t == "missing_figure":
            p = doc.add_paragraph()
            _set_run_font(p.add_run(f"[图片缺失：{b[1] or b[2]}]"), grid.docx_sans, 8.5, palette["brand"])
            at_page_top = False

        elif t == "quote":
            for idx, line in enumerate(b[1]):
                p = doc.add_paragraph()
                p.alignment = JUSTIFY
                p.paragraph_format.left_indent = Mm(7)
                p.paragraph_format.right_indent = Mm(5)
                p.paragraph_format.space_before = Pt(7 if idx == 0 else 0)
                p.paragraph_format.space_after = Pt(9 if idx == len(b[1]) - 1 else 4)
                p.paragraph_format.line_spacing = 1.76
                _add_formatted_runs(p, line, grid, palette, font_override=grid.docx_serif, size_pt=grid.quote_size_pt, base_color=palette["muted"])
            at_page_top = False
            first_h1_after_break = False

        elif t == "ul":
            for idx, it in enumerate(b[1]):
                p = doc.add_paragraph()
                p.alignment = JUSTIFY
                p.paragraph_format.left_indent = Mm(6)
                p.paragraph_format.first_line_indent = Mm(-3.5)
                p.paragraph_format.space_after = Pt(3 if idx < len(b[1]) - 1 else grid.para_after_pt)
                p.paragraph_format.line_spacing = grid.line_height
                p.paragraph_format.widow_control = True
                _set_run_font(p.add_run("·  "), grid.docx_sans, grid.body_size_pt, palette["subtle"], bold=True)
                _add_formatted_runs(p, it, grid, palette)
            at_page_top = False
            first_h1_after_break = False

        elif t == "ol":
            for idx, it in enumerate(b[1], 1):
                p = doc.add_paragraph()
                p.alignment = JUSTIFY
                p.paragraph_format.left_indent = Mm(7)
                p.paragraph_format.first_line_indent = Mm(-4.8)
                p.paragraph_format.space_after = Pt(3 if idx < len(b[1]) else grid.para_after_pt)
                p.paragraph_format.line_spacing = grid.line_height
                p.paragraph_format.widow_control = True
                _set_run_font(p.add_run(f"{idx}. "), grid.docx_sans, grid.body_size_pt * 0.88, palette["muted"])
                _add_formatted_runs(p, it, grid, palette)
            at_page_top = False
            first_h1_after_break = False

        elif t == "table":
            headers, rows = b[1], b[2]
            ncols = len(headers)
            col_w = content_w / float(max(1, ncols))
            tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            _remove_table_borders(tbl)
            _set_row_header(tbl.rows[0])
            _set_row_cant_split(tbl.rows[0])
            for j, htext in enumerate(headers):
                cell = tbl.rows[0].cells[j]
                cell.width = Mm(col_w)
                _set_cell_borders(cell, top=("single", 7, palette["ink"]), bottom=("single", 4, palette["ink"]))
                _set_cell_margins(cell, top=65, bottom=65, left=65, right=65)
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.45
                _set_run_font(p.add_run(strip_inline(htext)), grid.docx_sans, 8.8, palette["ink"], bold=True)
            for ri, rdata in enumerate(rows):
                row_obj = tbl.rows[ri + 1]
                _set_row_cant_split(row_obj)
                is_last = ri == len(rows) - 1
                b_spec = ("single", 7, palette["ink"]) if is_last else ("single", 2, palette["rule"])
                for j, ctext in enumerate(rdata):
                    cell = row_obj.cells[j]
                    cell.width = Mm(col_w)
                    _set_cell_borders(cell, bottom=b_spec)
                    _set_cell_margins(cell, top=60, bottom=60, left=65, right=65)
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.48
                    _add_formatted_runs(p, ctext, grid, palette, font_override=grid.docx_sans, size_pt=8.8)
            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(6)
            sp.paragraph_format.line_spacing = 0.4
            at_page_top = False
            first_h1_after_break = False

        elif t == "hr":
            p = doc.add_paragraph()
            p.alignment = CENTER
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(10)
            _set_run_font(p.add_run("·   ·   ·"), grid.docx_sans, 10.0, palette["subtle"])
            at_page_top = False

    Path(docx_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(docx_path)


# ========== PDF Rendering & PyMuPDF Bookmark Injection ==========


def html_to_pdf(chrome: str, html_path: str, pdf_path: str, timeout: int = 120) -> int:
    url = Path(html_path).resolve().as_uri()
    pdf_abs = str(Path(pdf_path).resolve())
    Path(pdf_abs).parent.mkdir(parents=True, exist_ok=True)
    if os.path.exists(pdf_abs):
        os.remove(pdf_abs)
    proc = subprocess.Popen(
        [
            chrome, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
            "--allow-file-access-from-files", f"--print-to-pdf={pdf_abs}", url,
        ],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    try:
        proc.wait(timeout=60)
    except subprocess.TimeoutExpired:
        pass
    # Fast path: Chrome already exited and flushed the PDF
    if proc.poll() is not None and os.path.exists(pdf_abs):
        size = os.path.getsize(pdf_abs)
        if size > 0:
            return size
    start, last, stable = time.time(), -1, 0
    while time.time() - start < timeout:
        if os.path.exists(pdf_abs):
            size = os.path.getsize(pdf_abs)
            if size > 0 and size == last:
                stable += 1
                if stable >= 2:
                    return size
            else:
                stable = 0
            last = size
        time.sleep(0.25)
    raise TimeoutError("PDF generation timed out.")


def inject_pdf_outline_and_meta(pdf_path: str, blocks, meta: Dict[str, str], skip_pages: int = 1):
    import fitz

    has_parts = any(x[0] == "part" for x in blocks)
    headings, h1_seq = [], 0
    for b in blocks:
        if b[0] == "part":
            headings.append((1, b[1], b[1]))
        elif b[0] == "h1":
            h1_seq += 1
            num_lbl, clean_t = split_chapter_num_and_title(b[1], h1_seq)
            headings.append((2 if has_parts else 1, f"{num_lbl} {strip_inline(clean_t)}", strip_inline(clean_t)))
        elif b[0] == "h2":
            t = strip_inline(b[1])
            headings.append((3 if has_parts else 2, t, t))

    doc = fitz.open(pdf_path)
    page_texts = [re.sub(r"\s+", "", doc[i].get_text("text")) for i in range(len(doc))]

    toc, cursor_page = [], min(skip_pages, max(0, len(doc) - 1))
    for level, display, search_text in headings:
        key = re.sub(r"\s+", "", search_text)
        if not key:
            continue
        found = None
        for pi in range(cursor_page, len(doc)):
            if key in page_texts[pi]:
                found = pi
                break
        if found is None:
            for pi in range(skip_pages, len(doc)):
                if key[:12] in page_texts[pi]:
                    found = pi
                    break
        if found is not None:
            cursor_page = found
            level = 1 if not toc else min(level, toc[-1][0] + 1)
            toc.append([level, display, found + 1])

    if toc:
        doc.set_toc(toc)
    doc.set_metadata(
        {
            "title": meta.get("title", ""),
            "author": meta.get("speaker") or meta.get("org") or "",
            "creator": "transcript-layout v4.0",
        }
    )
    tmp_out = pdf_path + ".post.pdf"
    doc.save(tmp_out, deflate=True, garbage=1)
    doc.close()
    os.replace(tmp_out, pdf_path)
    return len(toc)


def docx_to_pdf_via_word(docx_path: str, pdf_path: str) -> int:
    script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docx_to_pdf.ps1")
    r = subprocess.run(
        [
            "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
            "-File", script,
            "-DocxPath", str(Path(docx_path).resolve()),
            "-PdfPath", str(Path(pdf_path).resolve()),
        ],
        capture_output=True, text=True, timeout=180,
    )
    if r.returncode != 0:
        raise RuntimeError(f"Word COM PDF export failed:\n{r.stdout}\n{r.stderr}")
    return os.path.getsize(pdf_path)


def main():
    t0 = time.perf_counter()
    ap = argparse.ArgumentParser(description="Clean Archival Monograph Builder v4.0 (PDF-first; optional DOCX / Feishu MD)")
    ap.add_argument("--markdown", required=True)
    ap.add_argument("--images", default="")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--docx", default="", help="Optional: also emit Word .docx when requested")
    ap.add_argument("--md", default="", help="Optional: also emit Feishu Markdown .md when requested")
    ap.add_argument("--md-images-rel", default="images")
    ap.add_argument("--title", required=True)
    ap.add_argument("--event", default="", help="Optional conference/forum/event name shown on cover")
    ap.add_argument("--speaker", default="")
    ap.add_argument("--date", default="")
    ap.add_argument("--org", default="")
    ap.add_argument("--logo", default="")
    ap.add_argument("--cover-image", default="")
    ap.add_argument("--theme", default="archival", choices=list(PALETTES.keys()))
    ap.add_argument("--toc", action="store_true", help="Force-enable Table of Contents page")
    ap.add_argument("--no-toc", action="store_true", help="Force-disable Table of Contents even for >20-page monographs")
    ap.add_argument("--part-threshold", type=int, default=8)
    ap.add_argument("--no-parts", action="store_true")
    ap.add_argument("--pdf-engine", default="chrome", choices=["chrome", "word"])
    ap.add_argument("--inline-images", action="store_true")
    ap.add_argument("--keep-html", action="store_true")
    ap.add_argument("--fidelity-report", default="", help="Optional path to fidelity_report.json for audit")
    ap.add_argument("--manifest", default="")
    args = ap.parse_args()

    grid = get_grid()
    palette = PALETTES[args.theme]
    is_dark_cover = args.theme == "slate"
    assets_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")

    print(f"Monograph v4.0 (166mm full measure, PDF-first) | Theme: {args.theme} | PDF: {args.pdf_engine}")
    images = load_images(args.images)
    logo_path = load_logo_path(args.logo, assets_dir, is_dark_bg=is_dark_cover)
    cover_img = str(Path(args.cover_image).resolve()) if (args.cover_image and os.path.isfile(args.cover_image)) else None

    md_raw = Path(args.markdown).read_text(encoding="utf-8")
    blocks, chapters, has_ph, used_files = parse_markdown(md_raw, images)
    if not has_ph and images:
        blocks = auto_distribute(blocks, images, used_files)
    blocks = split_parts(blocks, threshold=0 if args.no_parts else args.part_threshold)

    # Default NO printed TOC page (even for 200-page monographs — navigate via PDF sidebar bookmarks!)
    include_toc = bool(args.toc) and not bool(args.no_toc)

    meta = {
        "title": args.title,
        "event": args.event,
        "speaker": args.speaker,
        "date": args.date,
        "org": args.org,
    }

    if args.pdf_engine == "word" and not args.docx:
        print("ERROR: --pdf-engine word requires --docx path.", file=sys.stderr)
        sys.exit(1)

    if args.docx:
        build_docx(blocks, meta, grid, palette, is_dark_cover, logo_path, cover_img, args.docx, include_toc=include_toc)
        print(f"  DOCX: {args.docx} ({os.path.getsize(args.docx) / 1024:.1f} KB)")

    if args.md:
        md_text = blocks_to_markdown(blocks, meta, args.md_images_rel)
        Path(args.md).parent.mkdir(parents=True, exist_ok=True)
        Path(args.md).write_text(md_text, encoding="utf-8")
        print(f"  MD  : {args.md} ({os.path.getsize(args.md) / 1024:.1f} KB)")

    html_size_kb, bookmarks = 0.0, 0
    if args.pdf_engine == "word":
        size = docx_to_pdf_via_word(args.docx, args.pdf)
        print(f"  PDF : {args.pdf} ({size / 1024 / 1024:.2f} MB, via Word COM)")
    else:
        html = build_html(
            blocks, meta, grid, palette, is_dark_cover, logo_path,
            cover_image_path=cover_img, include_toc=include_toc, inline_images=args.inline_images,
        )
        html_path = os.path.splitext(args.pdf)[0] + "_tmp.html"
        Path(html_path).parent.mkdir(parents=True, exist_ok=True)
        Path(html_path).write_text(html, encoding="utf-8")
        html_size_kb = round(os.path.getsize(html_path) / 1024.0, 1)

        chrome = find_chrome()
        if not chrome:
            print("ERROR: Chrome/Edge not found.", file=sys.stderr)
            sys.exit(1)
        html_to_pdf(chrome, html_path, args.pdf)
        bookmarks = inject_pdf_outline_and_meta(args.pdf, blocks, meta, skip_pages=2 if include_toc else 1)
        if not args.keep_html and os.path.exists(html_path):
            os.remove(html_path)
        size = os.path.getsize(args.pdf)
        elapsed = time.perf_counter() - t0
        print(f"  PDF : {args.pdf} ({size / 1024 / 1024:.2f} MB, {bookmarks} bookmarks, {elapsed:.2f}s)")

    manifest_path = args.manifest or (os.path.splitext(args.pdf)[0] + ".manifest.json")
    manifest = {
        "version": "5.3",
        "grid": grid.name,
        "theme": args.theme,
        "pdf_engine": args.pdf_engine,
        "include_toc": include_toc,
        "meta": meta,
        "inputs": {
            "markdown": str(Path(args.markdown).resolve()),
            "images_dir": str(Path(args.images).resolve()) if args.images else "",
            "cover_image": cover_img or "",
            "fidelity_report": str(Path(args.fidelity_report).resolve()) if (args.fidelity_report and os.path.isfile(args.fidelity_report)) else "",
            "total_images": len(images),
            "used_images": sorted(used_files),
            "unused_images": sorted(set(a.filename for a in images) - used_files),
        },
        "outputs": {
            "pdf": str(Path(args.pdf).resolve()),
            "docx": str(Path(args.docx).resolve()) if args.docx else "",
            "md": str(Path(args.md).resolve()) if args.md else "",
        },
        "stats": {
            "html_kb": html_size_kb,
            "bookmarks": bookmarks,
            "chars": content_char_count(blocks),
            "blocks": len(blocks),
            "headings": len(chapters),
        },
    }
    Path(manifest_path).write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
