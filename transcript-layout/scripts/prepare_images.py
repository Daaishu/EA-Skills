#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
High-speed multi-source image & slide-text preparation pipeline for transcript-layout v4.0.

Supported sources:
  1. Directory of photos/screenshots (auto-detects misnamed .txt images via magic bytes)
  2. Single image file
  3. PPTX / PPT deck (auto-sanitizes broken svgBlip before safe PowerPoint COM export;
     never closes user's open PowerPoint; extracts exact per-slide text into slides_text.json)
  4. PDF file (parallel multi-core direct-to-JPEG rendering + exact text extraction)
  5. DOCX file (extracts embedded images in document order)

Outputs:
  - img_001.jpg .. img_NNN.jpg (normalized, EXIF-corrected, optional --rectify-screen)
  - images_manifest.json (dimensions, orientation, file size)
  - slides_text.json (exact per-slide text, role_hint, needs_vision flag for zero-hallucination glossary)
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from collections import deque
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Optional, Tuple

IMG_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff", ".tif"}
SVG_BLIP_EXT_RE = re.compile(
    r"<a:ext\b[^>]*96DAC541-7B7A-43D3-8B79-37D633B846F1[^>]*>.*?</a:ext>",
    re.DOTALL | re.IGNORECASE,
)


def detect_magic_image_ext(path: Path) -> Optional[str]:
    try:
        with open(path, "rb") as f:
            head = f.read(16)
    except OSError:
        return None
    if head.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if head.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if len(head) >= 12 and head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return ".webp"
    if head.startswith(b"BM"):
        return ".bmp"
    if head.startswith((b"II*\x00", b"MM\x00*")):
        return ".tiff"
    return None


def detect_source(source: str) -> str:
    p = Path(source)
    if p.is_dir():
        return "dir"
    ext = p.suffix.lower()
    if ext in (".pptx", ".ppt"):
        return "pptx"
    if ext == ".pdf":
        return "pdf"
    if ext == ".docx":
        return "docx"
    if ext in IMG_EXTS or (p.is_file() and detect_magic_image_ext(p)):
        return "file"
    raise ValueError(f"Unsupported source: {source}")


def natural_sort_key(path: Path):
    parts = re.split(r"(\d+)", path.name.lower())
    return [int(p) if p.isdigit() else p for p in parts]


def classify_slide_role(slide_index: int, total_slides: int, text: str) -> str:
    """Conservatively classify obvious cover / pure repeated TOC / thank-you end slides without dropping real content."""
    clean = re.sub(r"\s+", " ", text or "").strip()
    compact = re.sub(r"[\s·•\-—:：,.，。!！?？\d]", "", clean)
    if slide_index == 1 and len(clean) < 130 and not re.search(r"[1一][、.．]", clean):
        return "cover"
    if slide_index == total_slides and len(compact) <= 10 and any(
        k in compact for k in ("谢谢", "感谢", "致谢", "敬请指正", "Thank", "QA")
    ):
        return "thanks"
    if re.match(r"^(目录|CATALOGUE|CONTENTS)\b", clean, re.IGNORECASE) and len(clean) < 120:
        return "toc"
    return "content"


def _render_pdf_page_worker(args_tuple) -> Tuple[dict, dict]:
    idx, pdf_path, out_path, max_width, max_height, quality, total_pages = args_tuple
    import fitz
    from PIL import Image

    doc = fitz.open(pdf_path)
    try:
        page = doc[idx - 1]
        text = page.get_text("text").strip()
        rect = page.rect
        scale_w = max_width / float(rect.width) if rect.width > 0 else 2.0
        scale_h = max_height / float(rect.height) if rect.height > 0 else 2.0
        zoom = min(max(scale_w, 1.0), scale_w, scale_h)
        # Ensure sharp rendering even for small-point PDFs
        zoom = max(1.0, min(scale_w, scale_h))
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        img.save(out_path, "JPEG", quality=quality, optimize=True, progressive=True)
        fw, fh = img.size
    finally:
        doc.close()

    ratio = round(fw / float(fh), 3) if fh else 1.0
    orient = "portrait" if fh > fw * 1.05 else ("landscape" if fw > fh * 1.05 else "square")
    img_rec = {
        "index": idx,
        "filename": os.path.basename(out_path),
        "source": f"page_{idx:03d}",
        "width": fw,
        "height": fh,
        "aspect_ratio": ratio,
        "orientation": orient,
        "size_kb": round(os.path.getsize(out_path) / 1024.0, 1),
    }
    role = classify_slide_role(idx, total_pages, text)
    text_rec = {
        "index": idx,
        "filename": os.path.basename(out_path),
        "source_page": idx,
        "text": text,
        "char_count": len(re.sub(r"\s+", "", text)),
        "role_hint": role,
        "needs_vision": len(re.sub(r"\s+", "", text)) < 8 and role == "content",
    }
    return img_rec, text_rec


def process_pdf_parallel(
    pdf_path: str,
    out_dir: Path,
    max_width: int,
    max_height: int,
    quality: int,
) -> Tuple[List[dict], List[dict]]:
    import fitz

    doc = fitz.open(pdf_path)
    total = len(doc)
    doc.close()
    if total == 0:
        return [], []

    tasks = [
        (i, pdf_path, str(out_dir / f"img_{i:03d}.jpg"), max_width, max_height, quality, total)
        for i in range(1, total + 1)
    ]
    workers = min(os.cpu_count() or 4, 8, total)
    img_recs: List[dict] = []
    txt_recs: List[dict] = []
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(_render_pdf_page_worker, t) for t in tasks]
        for fut in as_completed(futs):
            ir, tr = fut.result()
            img_recs.append(ir)
            txt_recs.append(tr)
    img_recs.sort(key=lambda r: r["index"])
    txt_recs.sort(key=lambda r: r["index"])
    return img_recs, txt_recs


def extract_pptx_texts(pptx_path: str, include_hidden: bool = False) -> List[dict]:
    """Extract visible slide texts (paragraphs + tables) directly from PPTX in ~0.1s."""
    try:
        from pptx import Presentation
    except ImportError:
        return []
    prs = Presentation(pptx_path)
    visible_rows: List[Tuple[int, str]] = []
    for orig_idx, slide in enumerate(prs.slides, 1):
        hidden = slide._element.get("show") == "0"
        if hidden and not include_hidden:
            continue
        chunks: List[str] = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = "\n".join(p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip())
                if t:
                    chunks.append(t)
            if sh.has_table:
                for row in sh.table.rows:
                    rt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                    if rt:
                        chunks.append(rt)
        visible_rows.append((orig_idx, "\n".join(chunks).strip()))

    total = len(visible_rows)
    out: List[dict] = []
    for seq, (orig_idx, text) in enumerate(visible_rows, 1):
        role = classify_slide_role(seq, total, text)
        out.append(
            {
                "index": seq,
                "filename": f"img_{seq:03d}.jpg",
                "source_page": orig_idx,
                "text": text,
                "char_count": len(re.sub(r"\s+", "", text)),
                "role_hint": role,
                "needs_vision": len(re.sub(r"\s+", "", text)) < 8 and role == "content",
            }
        )
    return out


def _sanitize_pptx_for_com(pptx_path: str) -> Tuple[str, bool]:
    """
    Create a fast ASCII temp copy if path has non-ASCII chars or contains a16:svgBlip
    (which can crash PowerPoint COM Slide.Export; stripping svgBlip uses the built-in PNG fallback).
    """
    needs_clean = False
    try:
        pptx_path.encode("ascii")
    except UnicodeEncodeError:
        needs_clean = True

    has_svg_blip = False
    if pptx_path.lower().endswith(".pptx"):
        try:
            with zipfile.ZipFile(pptx_path, "r") as zin:
                for name in zin.namelist():
                    if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                        if b"96DAC541-7B7A-43D3-8B79-37D633B846F1" in zin.read(name):
                            has_svg_blip = True
                            break
        except zipfile.BadZipFile:
            pass

    if not needs_clean and not has_svg_blip:
        return pptx_path, False

    fd, tmp_path = tempfile.mkstemp(prefix="tl_pptx_", suffix=Path(pptx_path).suffix)
    os.close(fd)
    if not has_svg_blip:
        shutil.copy2(pptx_path, tmp_path)
        return tmp_path, True

    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/slides/slide") and item.filename.endswith(".xml"):
                if b"96DAC541-7B7A-43D3-8B79-37D633B846F1" in data:
                    s = data.decode("utf-8", errors="ignore")
                    s = SVG_BLIP_EXT_RE.sub("", s)
                    data = s.encode("utf-8")
            zout.writestr(item, data)
    return tmp_path, True


def extract_docx_images(docx_path: str, raw_dir: str) -> List[str]:
    os.makedirs(raw_dir, exist_ok=True)
    paths = []
    with zipfile.ZipFile(docx_path, "r") as z:
        media = sorted(
            [n for n in z.namelist() if n.startswith("word/media/") and Path(n).suffix.lower() in IMG_EXTS],
            key=lambda s: natural_sort_key(Path(s)),
        )
        for i, name in enumerate(media, 1):
            ext = Path(name).suffix.lower()
            out = os.path.join(raw_dir, f"docx_{i:03d}{ext}")
            with open(out, "wb") as f:
                f.write(z.read(name))
            paths.append(out)
    return paths


def find_powershell() -> Optional[str]:
    for exe in [
        "powershell",
        os.path.join(
            os.environ.get("SystemRoot", r"C:\Windows"),
            "System32",
            "WindowsPowerShell",
            "v1.0",
            "powershell.exe",
        ),
    ]:
        try:
            r = subprocess.run(
                [exe, "-NoProfile", "-Command", "$PSVersionTable.PSVersion.Major"],
                capture_output=True,
                text=True,
                timeout=30,
            )
            if r.returncode == 0:
                return exe
        except (OSError, subprocess.SubprocessError):
            continue
    return None


def find_soffice() -> Optional[str]:
    for c in [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]:
        if c and os.path.isfile(c):
            return c
    return None


def export_pptx_via_libreoffice(
    pptx_path: str,
    out_dir: Path,
    max_width: int,
    max_height: int,
    quality: int,
) -> Optional[Tuple[List[dict], List[dict]]]:
    """Cross-platform fast PPTX -> PDF (single call) -> parallel PyMuPDF JPEGs."""
    soffice = find_soffice()
    if not soffice:
        return None
    tmp_dir = tempfile.mkdtemp(prefix="tl_lo_")
    try:
        r = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp_dir, str(Path(pptx_path).resolve())],
            capture_output=True,
            text=True,
            timeout=180,
        )
        pdfs = list(Path(tmp_dir).glob("*.pdf"))
        if r.returncode != 0 or not pdfs:
            return None
        return process_pdf_parallel(str(pdfs[0]), out_dir, max_width, max_height, quality)
    except Exception:
        return None
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def export_pptx_slides(pptx_path: str, raw_dir: str, include_hidden: bool = False, width: int = 1600) -> List[str]:
    os.makedirs(raw_dir, exist_ok=True)
    script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pptx_export.ps1")
    shell = find_powershell()
    if not shell:
        raise RuntimeError(
            "PowerShell not found. Export slides manually to a folder and re-run with --source <folder>."
        )
    safe_pptx, is_temp = _sanitize_pptx_for_com(str(Path(pptx_path).resolve()))
    ascii_raw = tempfile.mkdtemp(prefix="tl_slides_")
    try:
        cmd = [
            shell,
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            script,
            "-PptxPath",
            safe_pptx,
            "-OutputDir",
            ascii_raw,
            "-Width",
            str(width),
        ]
        if include_hidden:
            cmd.append("-IncludeHidden")
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=600)
        if result.returncode != 0:
            raise RuntimeError(
                f"PPTX export failed:\nSTDOUT: {result.stdout}\nSTDERR: {result.stderr}\n"
                "Fallback: export PPTX slides manually to PNG/JPG in a folder and re-run with --source <folder>."
            )
        if result.stdout.strip():
            print(result.stdout.strip())
        files = sorted(Path(ascii_raw).glob("slide_*.png"), key=natural_sort_key)
        if not files:
            raise RuntimeError("No slides exported from PPTX.")
        moved = []
        for f in files:
            dst = Path(raw_dir) / f.name
            shutil.move(str(f), str(dst))
            moved.append(str(dst))
        return moved
    finally:
        if is_temp and os.path.exists(safe_pptx):
            try:
                os.remove(safe_pptx)
            except OSError:
                pass
        shutil.rmtree(ascii_raw, ignore_errors=True)


def collect_from_dir(source_dir: str, sort_by: str = "name") -> List[str]:
    entries = []
    for f in Path(source_dir).iterdir():
        if not f.is_file() or f.name.startswith("_") or f.name.startswith("."):
            continue
        if f.suffix.lower() in IMG_EXTS:
            entries.append(f)
        elif f.suffix.lower() in ("", ".txt", ".bin", ".dat") and detect_magic_image_ext(f):
            entries.append(f)
    if sort_by == "mtime":
        entries.sort(key=lambda f: f.stat().st_mtime)
    else:
        entries.sort(key=natural_sort_key)
    return [str(f) for f in entries]


def _trim_uniform_border(img):
    from PIL import ImageChops

    w, h = img.size
    if w < 100 or h < 100:
        return img
    corners = [img.getpixel((4, 4)), img.getpixel((w - 5, 4)), img.getpixel((4, h - 5)), img.getpixel((w - 5, h - 5))]
    if all(max(c[:3]) < 24 for c in corners):
        bg = img.copy()
        bg.paste((0, 0, 0), [0, 0, w, h])
        diff = ImageChops.difference(img, bg)
        bbox = diff.point(lambda p: 255 if p > 22 else 0).getbbox()
        if bbox:
            bw, bh = bbox[2] - bbox[0], bbox[3] - bbox[1]
            if bw >= w * 0.45 and bh >= h * 0.45 and (bw < w * 0.96 or bh < h * 0.96):
                return img.crop(bbox)
    return img


def _rectify_conference_screen(pil_img):
    """
    RANSAC 4-corner perspective rectification + LED cool-blue cast neutralization
    for auditorium projection-screen photos. Falls back gracefully if no bright screen detected.
    """
    try:
        import numpy as np
        from PIL import Image, ImageFilter
    except ImportError:
        return pil_img

    arr = np.array(pil_img)
    H, W, _ = arr.shape
    R = arr[:, :, 0].astype(np.int16)
    G = arr[:, :, 1].astype(np.int16)
    B = arr[:, :, 2].astype(np.int16)
    raw_mask = (B > 125) & (G > 115) & ((B - R) >= 0)
    if raw_mask.mean() < 0.10:
        return pil_img

    # Downsampled 4-connected largest component
    step = 4
    small = raw_mask[::step, ::step]
    sh, sw = small.shape
    visited = np.zeros_like(small, dtype=bool)
    best: List[Tuple[int, int]] = []
    for r in range(sh):
        for c in range(sw):
            if small[r, c] and not visited[r, c]:
                q = deque([(r, c)])
                visited[r, c] = True
                comp = [(r, c)]
                while q:
                    cr, cc = q.popleft()
                    for dr, dc in ((-1, 0), (1, 0), (0, -1), (0, 1)):
                        nr, nc = cr + dr, cc + dc
                        if 0 <= nr < sh and 0 <= nc < sw and small[nr, nc] and not visited[nr, nc]:
                            visited[nr, nc] = True
                            q.append((nr, nc))
                            comp.append((nr, nc))
                if len(comp) > len(best):
                    best = comp
    if len(best) < sh * sw * 0.08:
        return pil_img

    keep_small = np.zeros_like(small, dtype=bool)
    for r, c in best:
        keep_small[r, c] = True
    dil = keep_small.copy()
    for dr in (-2, -1, 0, 1, 2):
        for dc in (-2, -1, 0, 1, 2):
            shifted = np.zeros_like(keep_small)
            r0, r1 = max(0, dr), sh + min(0, dr)
            c0, c1 = max(0, dc), sw + min(0, dc)
            shifted[r0:r1, c0:c1] = keep_small[r0 - dr : r1 - dr, c0 - dc : c1 - dc]
            dil |= shifted
    cc_mask = raw_mask & np.repeat(np.repeat(dil, step, axis=0), step, axis=1)[:H, :W]

    ys_all, xs_all = np.where(cc_mask)
    xmin, xmax = int(xs_all.min()), int(xs_all.max())
    ymin, ymax = int(ys_all.min()), int(ys_all.max())
    bw, bh = xmax - xmin, ymax - ymin
    if bw < W * 0.35 or bh < H * 0.30:
        return pil_img

    def ransac_line(xs, ys, prefer="none", tol=2.5, iters=500):
        n = len(xs)
        if n < 20:
            return None
        rng = np.random.default_rng(42)
        best_score, best_inl = -1e9, None
        for _ in range(iters):
            i, j = rng.integers(0, n, size=2)
            if abs(xs[j] - xs[i]) < 40:
                continue
            a = (ys[j] - ys[i]) / (xs[j] - xs[i])
            if abs(a) > 0.35:
                continue
            b = ys[i] - a * xs[i]
            resid = ys - (a * xs + b)
            inl = np.abs(resid) <= tol
            cnt = int(inl.sum())
            if cnt < 20:
                continue
            score = float(cnt)
            if prefer == "high_y":
                score -= int((resid > tol * 2.5).sum()) * 4.0
            elif prefer == "low_y":
                score -= int((resid < -tol * 2.5).sum()) * 4.0
            if score > best_score:
                best_score, best_inl = score, inl
        if best_inl is None:
            return None
        xi, yi = xs[best_inl], ys[best_inl]
        a, b = np.linalg.lstsq(np.vstack([xi, np.ones(len(xi))]).T, yi, rcond=None)[0]
        return float(a), float(b)

    top_x, top_y, bot_x, bot_y = [], [], [], []
    for x in range(xmin + int(bw * 0.05), xmax - int(bw * 0.05), 2):
        col = np.where(cc_mask[:, x])[0]
        if len(col) > 20:
            top_x.append(x)
            top_y.append(col[0])
            bot_x.append(x)
            bot_y.append(col[-1])

    left_y, left_x, right_y, right_x = [], [], [], []
    for y in range(ymin + int(bh * 0.12), ymax - int(bh * 0.18), 2):
        row = np.where(cc_mask[y, :])[0]
        if len(row) > 40:
            left_y.append(y)
            left_x.append(row[0])
            right_y.append(y)
            right_x.append(row[-1])

    lt = ransac_line(np.array(top_x, float), np.array(top_y, float), prefer="low_y")
    lb = ransac_line(np.array(bot_x, float), np.array(bot_y, float), prefer="high_y")
    ll = ransac_line(np.array(left_y, float), np.array(left_x, float), prefer="low_y")
    lr = ransac_line(np.array(right_y, float), np.array(right_x, float), prefer="high_y")
    if not all((lt, lb, ll, lr)):
        return pil_img

    def ix(ah, bh_, av, bv):
        x = (av * bh_ + bv) / (1.0 - av * ah)
        return np.array([x, ah * x + bh_], dtype=float)

    tl, tr, br, bl = ix(*lt, *ll), ix(*lt, *lr), ix(*lb, *lr), ix(*lb, *ll)

    def bilerp(u, v):
        return tuple(((tl * (1 - u) + tr * u) * (1 - v) + (bl * (1 - u) + br * u) * v).tolist())

    src_pts = [bilerp(0.005, 0.006), bilerp(0.995, 0.006), bilerp(0.995, 0.994), bilerp(0.005, 0.994)]
    out_w, out_h = 1500, 844
    dst_pts = [(0, 0), (out_w, 0), (out_w, out_h), (0, out_h)]
    M, rhs = [], []
    for (x, y), (u, v) in zip(dst_pts, src_pts):
        M.append([x, y, 1, 0, 0, 0, -u * x, -u * y])
        rhs.append(u)
        M.append([0, 0, 0, x, y, 1, -v * x, -v * y])
        rhs.append(v)
    coeffs = tuple(np.linalg.solve(np.array(M, float), np.array(rhs, float)).tolist())
    warped = pil_img.transform((out_w, out_h), Image.Transform.PERSPECTIVE, coeffs, resample=Image.Resampling.BICUBIC)

    # Neutralize cool-blue LED cast from clean top margin strip
    warr = np.array(warped, dtype=np.float32)
    strip = warr[6:26, int(out_w * 0.05) : int(out_w * 0.60), :]
    lum = 0.299 * strip[:, :, 0] + 0.587 * strip[:, :, 1] + 0.114 * strip[:, :, 2]
    bright = strip[lum > 140]
    if len(bright) >= 150:
        wp = np.percentile(bright, 80, axis=0)
        target = np.array([251.0, 250.0, 247.0], dtype=np.float32)
        gains = np.clip(target / np.maximum(wp - 10.0, 80.0), 0.95, 1.55)
        warr = np.clip((warr - 10.0) * gains[None, None, :], 0, 255)
    res = Image.fromarray(warr.astype(np.uint8)).filter(ImageFilter.UnsharpMask(radius=1.0, percent=35, threshold=4))
    return res


def compress_one(task: Tuple[int, str, str, int, int, int, bool, bool]) -> dict:
    idx, src_path, out_path, max_width, max_height, quality, trim_borders, rectify_screen = task
    from PIL import Image, ImageOps

    with Image.open(src_path) as raw:
        img = ImageOps.exif_transpose(raw)
        if img.mode in ("RGBA", "LA", "P"):
            img = img.convert("RGBA")
            bg = Image.new("RGB", img.size, (255, 255, 255))
            bg.paste(img, mask=img.split()[-1])
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        if rectify_screen:
            img = _rectify_conference_screen(img)
        elif trim_borders:
            img = _trim_uniform_border(img)
        w, h = img.size
        scale = min(1.0, max_width / float(w), max_height / float(h))
        if scale < 1.0:
            img = img.resize((max(1, int(round(w * scale))), max(1, int(round(h * scale)))), Image.Resampling.LANCZOS)
        img.save(out_path, "JPEG", quality=quality, optimize=True, progressive=True)
        fw, fh = img.size

    ratio = round(fw / float(fh), 3) if fh else 1.0
    orient = "portrait" if fh > fw * 1.05 else ("landscape" if fw > fh * 1.05 else "square")
    return {
        "index": idx,
        "filename": os.path.basename(out_path),
        "source": os.path.basename(src_path),
        "width": fw,
        "height": fh,
        "aspect_ratio": ratio,
        "orientation": orient,
        "size_kb": round(os.path.getsize(out_path) / 1024.0, 1),
    }


def main():
    t0 = time.perf_counter()
    ap = argparse.ArgumentParser(description="High-speed image & slide-text preparation for transcript-layout v4.0")
    ap.add_argument("--source", required=True, help="Source: directory / image / .pptx / .pdf / .docx")
    ap.add_argument("--output", required=True, help="Output directory for normalized JPEGs")
    ap.add_argument("--max-width", type=int, default=1500)
    ap.add_argument("--max-height", type=int, default=1800)
    ap.add_argument("--quality", type=int, default=86)
    ap.add_argument("--sort", default="name", choices=["name", "mtime"])
    ap.add_argument("--include-hidden", action="store_true", help="Include hidden PPTX slides")
    ap.add_argument("--trim-borders", action="store_true", help="Auto-trim dark projector letterbox borders")
    ap.add_argument("--rectify-screen", action="store_true", help="4-corner perspective rectify conference screen photos")
    ap.add_argument("--reverse", action="store_true", help="Reverse extracted image order (e.g., reverse-chronological photo notes)")
    ap.add_argument("--skip-dividers", action="store_true", help="Skip pure cover / repeated TOC / blank thank-you divider pages")
    ap.add_argument("--no-clean", action="store_true", help="Do not delete old img_*.jpg before writing")
    args = ap.parse_args()

    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)
    if not args.no_clean:
        for old in out_dir.glob("img_*.jpg"):
            try:
                old.unlink()
            except OSError:
                pass

    src_type = detect_source(args.source)
    print(f"Source type: {src_type}")

    records: List[dict] = []
    slides_text: List[dict] = []
    raw_dir = str(out_dir / "_raw")

    if src_type == "pdf":
        print("Rendering PDF pages in parallel + extracting text...")
        records, slides_text = process_pdf_parallel(
            args.source, out_dir, args.max_width, args.max_height, args.quality
        )
    elif src_type == "pptx" and not args.include_hidden and find_soffice():
        print("Converting PPTX via LibreOffice headless -> parallel PyMuPDF...")
        slides_text = extract_pptx_texts(args.source, include_hidden=False)
        lo_res = export_pptx_via_libreoffice(args.source, out_dir, args.max_width, args.max_height, args.quality)
        if lo_res is not None:
            records, pdf_txts = lo_res
            if not slides_text or len(slides_text) != len(records):
                slides_text = pdf_txts
        else:
            print("LibreOffice conversion failed; falling back to safe PowerPoint COM...")
            raw_files = export_pptx_slides(args.source, raw_dir, include_hidden=False, width=args.max_width)
            tasks = [
                (i, rf, str(out_dir / f"img_{i:03d}.jpg"), args.max_width, args.max_height, args.quality, args.trim_borders, args.rectify_screen)
                for i, rf in enumerate(raw_files, 1)
            ]
            with ThreadPoolExecutor(max_workers=min(os.cpu_count() or 4, 8, len(tasks))) as ex:
                records = sorted([f.result() for f in as_completed([ex.submit(compress_one, t) for t in tasks])], key=lambda r: r["index"])
            shutil.rmtree(raw_dir, ignore_errors=True)
    else:
        if src_type == "dir":
            raw_files = collect_from_dir(args.source, sort_by=args.sort)
        elif src_type == "file":
            raw_files = [args.source]
        elif src_type == "pptx":
            print("Exporting PPTX slides via safe PowerPoint COM (SVG-protected) + extracting text...")
            slides_text = extract_pptx_texts(args.source, include_hidden=args.include_hidden)
            raw_files = export_pptx_slides(args.source, raw_dir, include_hidden=args.include_hidden, width=args.max_width)
        elif src_type == "docx":
            print("Extracting embedded DOCX images...")
            raw_files = extract_docx_images(args.source, raw_dir)
        else:
            raise ValueError(f"Unknown type: {src_type}")

        if args.reverse:
            raw_files = list(reversed(raw_files))

        if not raw_files:
            print("ERROR: no images found", file=sys.stderr)
            sys.exit(1)

        tasks = [
            (
                i,
                rf,
                str(out_dir / f"img_{i:03d}.jpg"),
                args.max_width,
                args.max_height,
                args.quality,
                args.trim_borders,
                args.rectify_screen,
            )
            for i, rf in enumerate(raw_files, 1)
        ]
        workers = min(os.cpu_count() or 4, 8, len(tasks))
        with ThreadPoolExecutor(max_workers=workers) as ex:
            futs = [ex.submit(compress_one, t) for t in tasks]
            for fut in as_completed(futs):
                records.append(fut.result())
        records.sort(key=lambda r: r["index"])
        if os.path.isdir(raw_dir):
            shutil.rmtree(raw_dir, ignore_errors=True)

        if not slides_text:
            # Non-text image sources (photos / DOCX photos) all flagged for parallel vision OCR
            for r in records:
                slides_text.append(
                    {
                        "index": r["index"],
                        "filename": r["filename"],
                        "source_page": r["index"],
                        "text": "",
                        "char_count": 0,
                        "role_hint": "content",
                        "needs_vision": True,
                    }
                )

    if args.skip_dividers and slides_text:
        keep_indices = {s["index"] for s in slides_text if s.get("role_hint") == "content"}
        if keep_indices and len(keep_indices) < len(records):
            skipped = [s["source_page"] for s in slides_text if s["index"] not in keep_indices]
            new_recs, new_txts = [], []
            tmp_renames = []
            seq = 0
            for r, st in zip(records, slides_text):
                old_p = out_dir / r["filename"]
                if r["index"] not in keep_indices:
                    if old_p.exists():
                        old_p.unlink()
                    continue
                seq += 1
                tmp_p = out_dir / f"_keep_{seq:03d}.jpg"
                if old_p.exists():
                    old_p.rename(tmp_p)
                tmp_renames.append((tmp_p, out_dir / f"img_{seq:03d}.jpg"))
                r2 = dict(r, index=seq, filename=f"img_{seq:03d}.jpg")
                st2 = dict(st, index=seq, filename=f"img_{seq:03d}.jpg")
                new_recs.append(r2)
                new_txts.append(st2)
            for tp, fp in tmp_renames:
                if tp.exists():
                    tp.rename(fp)
            records, slides_text = new_recs, new_txts
            print(f"Skipped {len(skipped)} pure cover/TOC/thanks divider page(s): {skipped}")

    manifest = {
        "source": str(Path(args.source).resolve()),
        "source_type": src_type,
        "count": len(records),
        "images": records,
    }
    (out_dir / "images_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    slides_meta = {
        "source": str(Path(args.source).resolve()),
        "source_type": src_type,
        "count": len(slides_text),
        "needs_vision_indices": [s["index"] for s in slides_text if s.get("needs_vision")],
        "content_indices": [s["index"] for s in slides_text if s.get("role_hint") == "content"],
        "slides": slides_text,
    }
    (out_dir / "slides_text.json").write_text(json.dumps(slides_meta, ensure_ascii=False, indent=2), encoding="utf-8")

    elapsed = time.perf_counter() - t0
    print(
        f"Done in {elapsed:.2f}s: {len(records)} JPEGs -> {out_dir} "
        f"(content={len(slides_meta['content_indices'])}, needs_vision={len(slides_meta['needs_vision_indices'])})"
    )


if __name__ == "__main__":
    main()
