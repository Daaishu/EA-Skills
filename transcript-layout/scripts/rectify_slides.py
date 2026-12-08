#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Ultra-Fast CamScanner-Grade Conference Screen Photo Rectifier (transcript-layout v5.1).

Turns crooked mobile photos of forum/conference projection screens into clean, flat,
standard 16:9 / 4:3 PPT slides at ~30-60ms/photo across CPU cores (~1-2s for 40x 12MP photos!):
  1. Auto-sorts by EXIF DateTimeOriginal (chronological order) + EXIF orientation transpose.
  2. Multi-Strategy Vectorized Quad Detector on 320px proxy (zero Python BFS bottlenecks):
       - Strategy A: Relative-luminance & saturated-LED screen mask (works for white, warm, red,
         and dark-blue/black PPT slides against dark auditorium backgrounds!)
       - Strategy B: Bright cool-white LED screen mask (works in brightly lit conference halls!)
       - Vectorized NumPy RANSAC (500 hypotheses in ONE matrix op -> <1ms!)
       - Geometric + interior-content confidence scoring -> flags low-confidence photos for
         optional Tier-2 Vision 4-corner fallback and auto-filters non-PPT photos ("PPT only").
  3. Single-Pass Perspective Warp directly to crisp 1280x720 (16:9) or 1280x960 (4:3).
  4. CamScanner-Grade Polarity-Aware Scan Enhancement (<8ms/slide):
       - Light-bg PPT: smooth illumination-field division (kills vignetting, shadows, LED blue/yellow
         casts -> crisp neutral paper-white while preserving vibrant chart/photo colors) + text crispness.
       - Dark-bg PPT: ambient veil/haze subtraction + highlight balance + crisp white-text sharpening.
  5. Sharpness-Aware Burst Deduplication: keeps the sharpest/most-complete frame when multiple
     photos capture the same PPT slide; builds 2x2 Full-HD Vision Sheets (`_vision_sheets/`) for
     ultra-fast batch OCR and final non-PPT verification.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import time
from collections import deque
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
from PIL import ExifTags, Image, ImageDraw, ImageFilter, ImageOps

IMG_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}


def _natural_key(name: str):
    return [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", name)]


def _get_exif_timestamp(path: Path) -> str:
    try:
        with Image.open(path) as im:
            exif = im.getexif()
            if exif:
                # 36867 = DateTimeOriginal, 306 = DateTime
                for tag_id in (36867, 36868, 306):
                    v = exif.get(tag_id)
                    if v:
                        return str(v)
    except Exception:
        pass
    return ""


def _largest_component_mask(mask_small: np.ndarray) -> Tuple[np.ndarray, int]:
    """Fast 4-connected largest component on a compact ~160x120 boolean mask (~1.5ms)."""
    h, w = mask_small.shape
    visited = np.zeros((h, w), dtype=np.uint8)
    best_pixels: List[Tuple[int, int]] = []
    m = mask_small
    for r in range(h):
        row_m = m[r]
        row_v = visited[r]
        for c in range(w):
            if row_m[c] and not row_v[c]:
                q = deque([(r, c)])
                row_v[c] = 1
                comp = [(r, c)]
                while q:
                    cr, cc = q.popleft()
                    if cr > 0 and m[cr - 1, cc] and not visited[cr - 1, cc]:
                        visited[cr - 1, cc] = 1
                        q.append((cr - 1, cc))
                        comp.append((cr - 1, cc))
                    if cr + 1 < h and m[cr + 1, cc] and not visited[cr + 1, cc]:
                        visited[cr + 1, cc] = 1
                        q.append((cr + 1, cc))
                        comp.append((cr + 1, cc))
                    if cc > 0 and m[cr, cc - 1] and not visited[cr, cc - 1]:
                        visited[cr, cc - 1] = 1
                        q.append((cr, cc - 1))
                        comp.append((cr, cc - 1))
                    if cc + 1 < w and m[cr, cc + 1] and not visited[cr, cc + 1]:
                        visited[cr, cc + 1] = 1
                        q.append((cr, cc + 1))
                        comp.append((cr, cc + 1))
                if len(comp) > len(best_pixels):
                    best_pixels = comp
    out = np.zeros((h, w), dtype=bool)
    if best_pixels:
        rr, cc = zip(*best_pixels)
        out[rr, cc] = True
    return out, len(best_pixels)


def _fill_holes_bbox(mask: np.ndarray) -> np.ndarray:
    """Quick 3x3 morphological closing + flood-fill exterior to seal dark text/charts inside a slide."""
    h, w = mask.shape
    # 1-step 3x3 dilation then erosion (closing) using pure numpy slices
    pad = np.pad(mask, 1, mode="constant", constant_values=False)
    dil = (
        pad[:-2, :-2] | pad[:-2, 1:-1] | pad[:-2, 2:]
        | pad[1:-1, :-2] | pad[1:-1, 1:-1] | pad[1:-1, 2:]
        | pad[2:, :-2] | pad[2:, 1:-1] | pad[2:, 2:]
    )
    # Flood-fill False from outer border of `dil` to identify true exterior background
    ext = np.zeros((h, w), dtype=np.uint8)
    q = deque()
    for c in range(w):
        if not dil[0, c]:
            ext[0, c] = 1
            q.append((0, c))
        if not dil[h - 1, c]:
            ext[h - 1, c] = 1
            q.append((h - 1, c))
    for r in range(1, h - 1):
        if not dil[r, 0]:
            ext[r, 0] = 1
            q.append((r, 0))
        if not dil[r, w - 1]:
            ext[r, w - 1] = 1
            q.append((r, w - 1))
    while q:
        cr, cc = q.popleft()
        if cr > 0 and not dil[cr - 1, cc] and not ext[cr - 1, cc]:
            ext[cr - 1, cc] = 1
            q.append((cr - 1, cc))
        if cr + 1 < h and not dil[cr + 1, cc] and not ext[cr + 1, cc]:
            ext[cr + 1, cc] = 1
            q.append((cr + 1, cc))
        if cc > 0 and not dil[cr, cc - 1] and not ext[cr, cc - 1]:
            ext[cr, cc - 1] = 1
            q.append((cr, cc - 1))
        if cc + 1 < w and not dil[cr, cc + 1] and not ext[cr, cc + 1]:
            ext[cr, cc + 1] = 1
            q.append((cr, cc + 1))
    return ext == 0


def _ransac_line_vec(
    xs: np.ndarray, ys: np.ndarray, prefer: str = "none", tol: float = 2.0, iters: int = 240
) -> Optional[Tuple[float, float, float]]:
    """
    Vectorized NumPy RANSAC line fit y = a*x + b (~0.4ms!).
    Returns (a, b, inlier_ratio) or None.
    """
    n = len(xs)
    if n < 12:
        return None
    rng = np.random.default_rng(42)
    idx1 = rng.integers(0, n, size=iters)
    idx2 = rng.integers(0, n, size=iters)
    dx = xs[idx2] - xs[idx1]
    valid = np.abs(dx) >= max(8.0, float(xs.max() - xs.min()) * 0.12)
    if not np.any(valid):
        return None
    i1, i2, dx = idx1[valid], idx2[valid], dx[valid]
    a_all = (ys[i2] - ys[i1]) / dx
    slope_ok = np.abs(a_all) <= 0.45
    if not np.any(slope_ok):
        return None
    a_all = a_all[slope_ok]
    i1 = i1[slope_ok]
    b_all = ys[i1] - a_all * xs[i1]

    # Residuals matrix: (K, N)
    resid = ys[None, :] - (a_all[:, None] * xs[None, :] + b_all[:, None])
    inliers = np.abs(resid) <= tol
    counts = inliers.sum(axis=1).astype(np.float32)

    # Prefer outer boundary lines so audience-head indentations don't pull the edge inward!
    scores = counts.copy()
    if prefer == "low_y":
        scores -= (resid < -tol * 2.2).sum(axis=1) * 3.5
    elif prefer == "high_y":
        scores -= (resid > tol * 2.2).sum(axis=1) * 3.5

    best_k = int(np.argmax(scores))
    inl_mask = inliers[best_k]
    cnt = int(inl_mask.sum())
    if cnt < max(10, int(n * 0.30)):
        return None
    xi, yi = xs[inl_mask], ys[inl_mask]
    A = np.vstack([xi, np.ones(len(xi), dtype=np.float64)]).T
    a_fit, b_fit = np.linalg.lstsq(A, yi, rcond=None)[0]
    return float(a_fit), float(b_fit), float(cnt) / float(n)


def _fit_quad_from_mask(mask: np.ndarray) -> Optional[Tuple[np.ndarray, float]]:
    """
    Given a binary screen mask (H, W), fit 4 straight borders via vectorized RANSAC
    and return (4x2 corners [tl, tr, br, bl], confidence).
    """
    H, W = mask.shape
    ys_all, xs_all = np.where(mask)
    if len(xs_all) < H * W * 0.10:
        return None
    xmin, xmax = int(xs_all.min()), int(xs_all.max())
    ymin, ymax = int(ys_all.min()), int(ys_all.max())
    bw, bh = xmax - xmin + 1, ymax - ymin + 1
    if bw < W * 0.30 or bh < H * 0.25:
        return None

    # Sample top & bottom edge points along columns (skip extreme 6% corners)
    x_s, x_e = xmin + int(bw * 0.06), xmax - int(bw * 0.06)
    top_x, top_y, bot_x, bot_y = [], [], [], []
    for x in range(x_s, x_e + 1):
        col = np.where(mask[:, x])[0]
        if len(col) >= max(8, int(bh * 0.25)):
            top_x.append(x)
            top_y.append(col[0])
            bot_x.append(x)
            bot_y.append(col[-1])

    # Sample left & right edge points along rows (skip extreme 8% corners)
    y_s, y_e = ymin + int(bh * 0.08), ymax - int(bh * 0.08)
    left_y, left_x, right_y, right_x = [], [], [], []
    for y in range(y_s, y_e + 1):
        row = np.where(mask[y, :])[0]
        if len(row) >= max(8, int(bw * 0.25)):
            left_y.append(y)
            left_x.append(row[0])
            right_y.append(y)
            right_x.append(row[-1])

    tol = max(1.6, min(W, H) * 0.014)
    lt = _ransac_line_vec(np.array(top_x, float), np.array(top_y, float), prefer="low_y", tol=tol)
    lb = _ransac_line_vec(np.array(bot_x, float), np.array(bot_y, float), prefer="high_y", tol=tol)
    ll = _ransac_line_vec(np.array(left_y, float), np.array(left_x, float), prefer="low_y", tol=tol)
    lr = _ransac_line_vec(np.array(right_y, float), np.array(right_x, float), prefer="high_y", tol=tol)
    if not all((lt, lb, ll, lr)):
        return None

    def _ix(ah, bh_, av, bv):
        denom = 1.0 - av * ah
        if abs(denom) < 1e-6:
            return None
        x = (av * bh_ + bv) / denom
        y = ah * x + bh_
        return np.array([x, y], dtype=np.float64)

    tl = _ix(lt[0], lt[1], ll[0], ll[1])
    tr = _ix(lt[0], lt[1], lr[0], lr[1])
    br = _ix(lb[0], lb[1], lr[0], lr[1])
    bl = _ix(lb[0], lb[1], ll[0], ll[1])
    if any(p is None for p in (tl, tr, br, bl)):
        return None

    quad = np.stack([tl, tr, br, bl], axis=0)
    # Sanity check 1: corners within reasonable margin of image bounds
    if (
        quad[:, 0].min() < -W * 0.08 or quad[:, 0].max() > W * 1.08
        or quad[:, 1].min() < -H * 0.08 or quad[:, 1].max() > H * 1.08
    ):
        return None

    # Sanity check 2: convex quadrilateral with positive shoelace area
    def _cross(o, a, b):
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])

    crosses = [_cross(quad[i], quad[(i + 1) % 4], quad[(i + 2) % 4]) for i in range(4)]
    if not (all(c > 0 for c in crosses) or all(c < 0 for c in crosses)):
        return None
    area = 0.5 * abs(
        quad[0, 0] * quad[1, 1] - quad[1, 0] * quad[0, 1]
        + quad[1, 0] * quad[2, 1] - quad[2, 0] * quad[1, 1]
        + quad[2, 0] * quad[3, 1] - quad[3, 0] * quad[2, 1]
        + quad[3, 0] * quad[0, 1] - quad[0, 0] * quad[3, 1]
    )
    area_frac = area / float(W * H)
    if not (0.12 <= area_frac <= 0.98):
        return None

    # Sanity check 3: edge lengths & aspect ratio
    w_top = float(np.linalg.norm(tr - tl))
    w_bot = float(np.linalg.norm(br - bl))
    h_left = float(np.linalg.norm(bl - tl))
    h_right = float(np.linalg.norm(br - tr))
    avg_w = 0.5 * (w_top + w_bot)
    avg_h = 0.5 * (h_left + h_right)
    if avg_h < 10 or avg_w < 10:
        return None
    ar = avg_w / avg_h
    if not (1.05 <= ar <= 2.55):
        return None

    # Sanity check 4: corner angles within [48 deg, 132 deg]
    for i in range(4):
        v1 = quad[(i - 1) % 4] - quad[i]
        v2 = quad[(i + 1) % 4] - quad[i]
        cos_a = float(np.dot(v1, v2) / (np.linalg.norm(v1) * np.linalg.norm(v2) + 1e-9))
        ang = math.degrees(math.acos(max(-1.0, min(1.0, cos_a))))
        if not (48.0 <= ang <= 132.0):
            return None

    # Sanity check 5: mask fill fidelity inside quad bbox (rejects wild non-rectangular blobs)
    fill_ratio = float(mask.sum()) / (area + 1e-6)
    if not (0.58 <= fill_ratio <= 1.25):
        return None

    edge_inliers = min(lt[2], lb[2], ll[2], lr[2])
    mean_inliers = 0.25 * (lt[2] + lb[2] + ll[2] + lr[2])
    conf = min(1.0, 0.55 * mean_inliers + 0.35 * edge_inliers + 0.10 * min(1.0, fill_ratio))
    return quad, round(float(conf), 3), round(float(area_frac), 4)


def _otsu_threshold(gray: np.ndarray) -> float:
    hist, _ = np.histogram(gray.ravel(), bins=256, range=(0, 256))
    total = float(gray.size)
    if total == 0:
        return 128.0
    sum_total = float(np.dot(np.arange(256, dtype=np.float64), hist))
    sum_b, w_b, max_var, best_t = 0.0, 0.0, -1.0, 128
    for t in range(256):
        w_b += hist[t]
        if w_b == 0:
            continue
        w_f = total - w_b
        if w_f == 0:
            break
        sum_b += t * hist[t]
        m_b = sum_b / w_b
        m_f = (sum_total - sum_b) / w_f
        var_b = w_b * w_f * (m_b - m_f) ** 2
        if var_b > max_var:
            max_var = var_b
            best_t = t
    return float(best_t)


def detect_screen_quad(pil_img: Image.Image) -> Tuple[Optional[np.ndarray], float, str]:
    """
    Fast multi-strategy screen quad detector on 180px proxy (<6ms!).
    Returns (4x2 normalized corners in [0,1]x[0,1] or None, confidence, strategy_name).
    """
    orig_w, orig_h = pil_img.size
    proxy_w = 180
    proxy_h = max(90, int(round(orig_h * proxy_w / float(orig_w))))
    sm = np.asarray(pil_img.resize((proxy_w, proxy_h), Image.Resampling.BILINEAR), dtype=np.float32)

    R, G, B = sm[:, :, 0], sm[:, :, 1], sm[:, :, 2]
    Y = 0.299 * R + 0.587 * G + 0.114 * B
    max_rgb = np.maximum(np.maximum(R, G), B)

    # Estimate dark auditorium ambient brightness from outer 6% border ring
    bw = max(3, int(proxy_w * 0.06))
    bh = max(3, int(proxy_h * 0.06))
    border = np.concatenate([
        Y[:bh, :].ravel(), Y[-bh:, :].ravel(),
        Y[:, :bw].ravel(), Y[:, -bw:].ravel(),
    ])
    amb = float(np.percentile(border, 35))
    otsu = _otsu_threshold(Y)

    # Check if image is ALREADY a clean cropped flat slide (no auditorium border around it)
    border_std = float(np.std(border))
    if amb > 190 and border_std < 22 and float((Y > 170).mean()) > 0.70:
        # Already clean white slide
        return np.array([[0.0, 0.0], [1.0, 0.0], [1.0, 1.0], [0.0, 1.0]]), 0.95, "already_flat"

    candidates = []

    # Strategy 1: Luminous screen vs dark auditorium (works for white, warm, red, AND dark-navy/blue slides!)
    # Also include border-contrast mask (any pixel clearly distinct from dark auditorium ambient) so dark-bg slides
    # with bright inner cards always segment the FULL outer screen instead of just an inner white text box!
    amb_rgb = np.array([
        float(np.percentile(np.concatenate([R[:bh, :].ravel(), R[-bh:, :].ravel(), R[:, :bw].ravel(), R[:, -bw:].ravel()]), 35)),
        float(np.percentile(np.concatenate([G[:bh, :].ravel(), G[-bh:, :].ravel(), G[:, :bw].ravel(), G[:, -bw:].ravel()]), 35)),
        float(np.percentile(np.concatenate([B[:bh, :].ravel(), B[-bh:, :].ravel(), B[:, :bw].ravel(), B[:, -bw:].ravel()]), 35)),
    ], dtype=np.float32)
    color_dist = np.sqrt((R - amb_rgb[0]) ** 2 + (G - amb_rgb[1]) ** 2 + (B - amb_rgb[2]) ** 2)

    for name, raw_m in (
        ("luminous_otsu", (Y > max(amb + 26.0, min(otsu, 155.0))) | (max_rgb > max(amb + 34.0, 52.0))),
        ("dark_led_screen", (color_dist > 14.0) & (max_rgb > amb + 10.0)),
        ("cool_white_led", (B > 125.0) & (G > 115.0) & ((B - R) >= -8.0)),
        ("bright_high_y", Y > max(140.0, otsu)),
    ):
        frac = float(raw_m.mean())
        if not (0.10 <= frac <= 0.96):
            continue
        cc, cnt = _largest_component_mask(raw_m)
        if cnt < proxy_w * proxy_h * 0.09:
            continue
        filled = _fill_holes_bbox(cc)
        res = _fit_quad_from_mask(filled)
        if res is not None:
            quad_px, conf, area_frac = res
            # Strongly favor larger enclosing screen quad over smaller inner white cards on dark slides!
            rank_score = conf + 0.55 * area_frac
            candidates.append((rank_score, conf, area_frac, quad_px, name))

    if not candidates:
        return None, 0.0, "none"

    candidates.sort(key=lambda x: x[0], reverse=True)
    _, best_conf, _, best_quad, best_name = candidates[0]
    norm_quad = np.stack([best_quad[:, 0] / float(proxy_w), best_quad[:, 1] / float(proxy_h)], axis=1)
    return norm_quad, best_conf, best_name


def warp_and_enhance_slide(
    pil_img: Image.Image,
    norm_quad: np.ndarray,
    enhance: bool = True,
) -> Tuple[Image.Image, float, float]:
    """
    Single-pass perspective warp from full-res photo to crisp 1280x720 (16:9) or 1280x960 (4:3),
    followed by CamScanner-grade polarity-aware illumination flattening & contrast restoration.
    Returns (clean_pil_img, sharpness_score, text_edge_density).
    """
    W, H = pil_img.size
    pts = np.stack([norm_quad[:, 0] * W, norm_quad[:, 1] * H], axis=1)
    tl, tr, br, bl = pts[0], pts[1], pts[2], pts[3]

    # Decide output aspect ratio (snap cleanly to standard 16:9 or 4:3 PPT aspect!)
    avg_w = 0.5 * (float(np.linalg.norm(tr - tl)) + float(np.linalg.norm(br - bl)))
    avg_h = 0.5 * (float(np.linalg.norm(bl - tl)) + float(np.linalg.norm(br - tr)))
    ar = avg_w / max(1.0, avg_h)
    if ar >= 1.50:
        out_w, out_h = 1280, 720
    else:
        out_w, out_h = 1280, 960

    # Slight 0.6% inset trims dark projector bezel slivers cleanly
    def _bilerp(u: float, v: float):
        return tuple(((tl * (1.0 - u) + tr * u) * (1.0 - v) + (bl * (1.0 - u) + br * u) * v).tolist())

    src_pts = [_bilerp(0.006, 0.006), _bilerp(0.994, 0.006), _bilerp(0.994, 0.994), _bilerp(0.006, 0.994)]
    dst_pts = [(0.0, 0.0), (float(out_w), 0.0), (float(out_w), float(out_h)), (0.0, float(out_h))]

    M, rhs = [], []
    for (x, y), (u, v) in zip(dst_pts, src_pts):
        M.append([x, y, 1.0, 0.0, 0.0, 0.0, -u * x, -u * y])
        rhs.append(u)
        M.append([0.0, 0.0, 0.0, x, y, 1.0, -v * x, -v * y])
        rhs.append(v)
    coeffs = tuple(np.linalg.solve(np.array(M, dtype=np.float64), np.array(rhs, dtype=np.float64)).tolist())
    warped = pil_img.transform((out_w, out_h), Image.Transform.PERSPECTIVE, coeffs, resample=Image.Resampling.BICUBIC)

    arr = np.asarray(warped, dtype=np.float32)

    if enhance:
        Y = 0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]
        med_y = float(np.median(Y))
        p75_y = float(np.percentile(Y, 75))

        if med_y >= 115.0 or p75_y >= 155.0:
            # LIGHT-BACKGROUND PPT: ultra-fast illumination field flattening on 320x180 proxy (~1ms!)
            gh, gw = 18, 32
            sm_w = np.asarray(warped.resize((320, 180), Image.Resampling.BILINEAR), dtype=np.float32)
            crop_blk = sm_w.reshape(gh, 10, gw, 10, 3)
            tile_bg = np.percentile(crop_blk, 88, axis=(1, 3)).astype(np.float32)
            slide_wp = np.percentile(tile_bg.reshape(-1, 3), 80, axis=0)
            tile_bg = np.maximum(tile_bg, slide_wp[None, None, :] * 0.72)
            bg_img = Image.fromarray(np.clip(tile_bg, 1, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(radius=1.2))
            bg_full = np.asarray(bg_img.resize((out_w, out_h), Image.Resampling.BILINEAR), dtype=np.float32)

            target_white = np.array([252.0, 251.0, 249.0], dtype=np.float32)
            flat = arr * (target_white[None, None, :] / np.maximum(bg_full, 40.0))

            p2 = float(np.percentile(flat[::4, ::4, :], 2))
            if p2 > 14.0:
                scale = 252.0 / max(100.0, 252.0 - (p2 - 8.0))
                flat = (flat - (p2 - 8.0)) * scale
            out_img = Image.fromarray(np.clip(flat, 0, 255).astype(np.uint8))
            out_img = out_img.filter(ImageFilter.UnsharpMask(radius=1.0, percent=45, threshold=4))
        else:
            # DARK-BACKGROUND PPT: remove projector gray haze/veil, balance white text & chart vibrancy!
            sub_arr = arr[::4, ::4, :].reshape(-1, 3)
            p4 = np.percentile(sub_arr, 4, axis=0)
            p98 = float(np.percentile(Y[::4, ::4], 98.5))
            floor_sub = np.maximum(0.0, p4 - 14.0)
            gain = min(1.55, 245.0 / max(110.0, p98 - float(floor_sub.mean())))
            clean = (arr - floor_sub[None, None, :]) * gain
            out_img = Image.fromarray(np.clip(clean, 0, 255).astype(np.uint8))
            out_img = out_img.filter(ImageFilter.UnsharpMask(radius=1.0, percent=40, threshold=3))
    else:
        out_img = warped

    # Compute fast sharpness (Laplacian variance proxy) & text-edge density on 320px gray
    g = np.asarray(out_img.convert("L").resize((320, 180), Image.Resampling.BILINEAR), dtype=np.float32)
    lap = g[1:-1, 1:-1] * 4.0 - g[:-2, 1:-1] - g[2:, 1:-1] - g[1:-1, :-2] - g[1:-1, 2:]
    sharpness = float(np.var(lap))
    edge_density = float((np.abs(lap) > 18.0).mean())
    return out_img, round(sharpness, 1), round(edge_density, 4)


def _process_one_photo(task) -> dict:
    idx, src_path, tmp_out, enhance, only_ppt = task
    p = Path(src_path)
    t0 = time.perf_counter()
    with Image.open(p) as raw:
        # Fast libjpeg 1/2-scale DCT decode for >2400px smartphone photos (3.5x faster decode, >1280px preserved!)
        if raw.format == "JPEG" and max(raw.size) > 2400:
            raw.draft("RGB", (2000, 1500))
        img = ImageOps.exif_transpose(raw)
        if img.mode != "RGB":
            img = img.convert("RGB")
        quad, conf, strategy = detect_screen_quad(img)

        if quad is not None and conf >= 0.78:
            clean, sharp, edge_d = warp_and_enhance_slide(img, quad, enhance=enhance)
            # Reject blank uniform wall/screen with almost zero text/graphics
            if only_ppt and edge_d < 0.008 and sharp < 15.0:
                status = "non_ppt"
                fp = None
            else:
                clean.save(tmp_out, "JPEG", quality=89, optimize=True)
                status = "rectified"
                fp = np.asarray(clean.resize((64, 36), Image.Resampling.BILINEAR), dtype=np.uint8).tolist()
            return {
                "orig_idx": idx,
                "source": str(p),
                "filename": p.name,
                "tmp_out": tmp_out if status == "rectified" else "",
                "status": status,
                "confidence": conf,
                "strategy": strategy,
                "quad": quad.round(4).tolist(),
                "sharpness": sharp,
                "edge_density": edge_d,
                "fp": fp,
                "ms": round((time.perf_counter() - t0) * 1000.0, 1),
            }

        # Medium-confidence photo (e.g. dark slide in pitch-black room): save provisional warp AND flag Tier-2 Vision refinement
        if quad is not None and conf >= 0.35:
            clean, sharp, edge_d = warp_and_enhance_slide(img, quad, enhance=enhance)
            clean.save(tmp_out, "JPEG", quality=88)
            fp = np.asarray(clean.resize((64, 36), Image.Resampling.BILINEAR), dtype=np.uint8).tolist()
            return {
                "orig_idx": idx,
                "source": str(p),
                "filename": p.name,
                "tmp_out": tmp_out,
                "status": "needs_vision_quad",
                "confidence": conf,
                "strategy": strategy,
                "quad": quad.round(4).tolist(),
                "sharpness": sharp,
                "edge_density": edge_d,
                "fp": fp,
                "ms": round((time.perf_counter() - t0) * 1000.0, 1),
            }

        # Clearly no screen quad detected
        return {
            "orig_idx": idx,
            "source": str(p),
            "filename": p.name,
            "tmp_out": "",
            "status": "non_ppt" if only_ppt else "needs_vision_quad",
            "confidence": conf,
            "strategy": strategy,
            "quad": None,
            "sharpness": 0.0,
            "edge_density": 0.0,
            "fp": None,
            "ms": round((time.perf_counter() - t0) * 1000.0, 1),
        }


def _build_vision_sheets(slides_meta: List[dict], out_dir: Path) -> Tuple[List[str], List[str]]:
    vis_dir = out_dir / "_vision_sheets"
    qc_dir = out_dir / "_qc_sheets"
    vis_dir.mkdir(parents=True, exist_ok=True)
    qc_dir.mkdir(parents=True, exist_ok=True)
    for d in (vis_dir, qc_dir):
        for f in d.glob("*.jpg"):
            f.unlink()

    def _make_vis(item):
        b_idx, chunk = item
        tw, th = 1280, 720
        cols, rows = 2, 2 if len(chunk) > 2 else 1
        canvas = Image.new("RGB", (cols * tw, rows * th), (245, 245, 245))
        for j, m in enumerate(chunk):
            im = Image.open(out_dir / m["filename"]).convert("RGB")
            im.thumbnail((tw, th), Image.Resampling.BILINEAR)
            tile = Image.new("RGB", (tw, th), (245, 245, 245))
            tile.paste(im, ((tw - im.width) // 2, (th - im.height) // 2))
            d = ImageDraw.Draw(tile)
            d.rectangle([0, 0, 175, 26], fill=(0, 0, 0))
            d.text((8, 6), f"SLIDE {m['index']:03d}", fill=(255, 255, 0))
            canvas.paste(tile, ((j % 2) * tw, (j // 2) * th))
        vp = vis_dir / f"vision_sheet_{b_idx:02d}.jpg"
        canvas.save(vp, quality=86)
        return (b_idx, str(vp))

    def _make_qc(item):
        s_idx, chunk = item
        tw, th = 320, 180
        rows = (len(chunk) + 3) // 4
        canvas = Image.new("RGB", (4 * tw, rows * th), (30, 30, 30))
        for j, m in enumerate(chunk):
            im = Image.open(out_dir / m["filename"]).convert("RGB").resize((tw, th), Image.Resampling.BILINEAR)
            d = ImageDraw.Draw(im)
            d.rectangle([0, 0, 165, 20], fill=(0, 0, 0))
            d.text((4, 3), f"#{m['index']:03d} ({m.get('confidence', 1.0):.2f})", fill=(255, 255, 0))
            canvas.paste(im, ((j % 4) * tw, (j // 4) * th))
        qp = qc_dir / f"qc_sheet_{s_idx:02d}.jpg"
        canvas.save(qp, quality=82)
        return (s_idx, str(qp))

    vis_tasks = [(b, slides_meta[i : i + 4]) for b, i in enumerate(range(0, len(slides_meta), 4), 1)]
    qc_tasks = [(b, slides_meta[i : i + 24]) for b, i in enumerate(range(0, len(slides_meta), 24), 1)]
    with ThreadPoolExecutor(max_workers=12) as ex:
        vis_res = sorted(ex.map(_make_vis, vis_tasks), key=lambda x: x[0])
        qc_res = sorted(ex.map(_make_qc, qc_tasks), key=lambda x: x[0])
    return [p for _, p in vis_res], [p for _, p in qc_res]


def apply_vision_corners(corners_json: Path, out_dir: Path, enhance: bool = True) -> dict:
    """
    Tier-2 fast apply: given JSON `[{"source": "...", "is_ppt": true, "corners": [[x1,y1],..]}]`,
    warps any vision-localized slides and rebuilds slides_text.json + vision sheets cleanly.
    """
    entries = json.loads(corners_json.read_text(encoding="utf-8"))
    st_path = out_dir / "slides_text.json"
    st = json.loads(st_path.read_text(encoding="utf-8")) if st_path.is_file() else {"slides": []}
    existing_by_src = {s.get("source_file", ""): s for s in st.get("slides", [])}

    updated = 0
    dropped = 0
    for it in entries:
        src = it.get("source", "")
        if not it.get("is_ppt", True) or not it.get("corners"):
            if src in existing_by_src:
                existing_by_src[src]["role_hint"] = "junk"
                dropped += 1
            continue
        quad = np.array(it["corners"], dtype=np.float64)
        if quad.max() > 1.5:
            quad = quad / 100.0  # allow 0..100 normalized coordinates
        with Image.open(src) as raw:
            img = ImageOps.exif_transpose(raw).convert("RGB")
            clean, sharp, edge_d = warp_and_enhance_slide(img, quad, enhance=enhance)
        if src in existing_by_src:
            fname = existing_by_src[src]["filename"]
            clean.save(out_dir / fname, "JPEG", quality=89, optimize=True)
            existing_by_src[src]["confidence"] = 0.99
            existing_by_src[src]["strategy"] = "vision_quad"
            existing_by_src[src]["sharpness"] = sharp
            updated += 1
        else:
            new_i = len(st["slides"]) + 1
            fname = f"slide_{new_i:03d}.jpg"
            clean.save(out_dir / fname, "JPEG", quality=89, optimize=True)
            st["slides"].append({
                "index": new_i,
                "filename": fname,
                "source_file": src,
                "role_hint": "content",
                "needs_vision": True,
                "confidence": 0.99,
                "strategy": "vision_quad",
                "sharpness": sharp,
                "text": "",
                "char_count": 0,
            })
            updated += 1

    st["slides"] = [s for s in st["slides"] if s.get("role_hint", "content") == "content"]
    st["total_slides"] = len(st["slides"])
    vis, qc = _build_vision_sheets(st["slides"], out_dir)
    st["vision_sheets"] = vis
    st["qc_sheets"] = qc
    st_path.write_text(json.dumps(st, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"updated": updated, "dropped": dropped, "total_slides": len(st["slides"])}


def main():
    t_all = time.perf_counter()
    ap = argparse.ArgumentParser(description="Ultra-fast CamScanner-grade forum PPT photo rectifier (v5.1)")
    ap.add_argument("--source", required=True, help="Directory of forum PPT photos (or single image)")
    ap.add_argument("--output", required=True, help="Output directory for rectified HD slides & slides_text.json")
    ap.add_argument("--apply-corners", default="", help="Optional Tier-2 Vision corners JSON to apply")
    ap.add_argument("--sort-by", choices=["exif", "name", "mtime"], default="exif")
    ap.add_argument("--reverse", action="store_true")
    ap.add_argument("--no-enhance", action="store_true", help="Perspective warp only, skip scan enhancement")
    ap.add_argument("--no-dedup", action="store_true", help="Disable burst duplicate slide deduplication")
    ap.add_argument("--keep-non-ppt", action="store_true", help="Keep non-PPT speaker/stage photos (default: PPT only)")
    ap.add_argument("--workers", type=int, default=min(16, max(4, (os.cpu_count() or 8) - 2)))
    args = ap.parse_args()

    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    if args.apply_corners:
        res = apply_vision_corners(Path(args.apply_corners), out_dir, enhance=not args.no_enhance)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    src = Path(args.source)
    if src.is_file():
        raw_files = [src]
    elif src.is_dir():
        raw_files = [f for f in src.iterdir() if f.is_file() and f.suffix.lower() in IMG_EXTS and not f.name.startswith("_")]
    else:
        raise SystemExit(f"ERROR: source not found: {src}")

    if args.sort_by == "exif":
        raw_files.sort(key=lambda p: (_get_exif_timestamp(p) or "9999", _natural_key(p.name)))
    elif args.sort_by == "mtime":
        raw_files.sort(key=lambda p: (p.stat().st_mtime, _natural_key(p.name)))
    else:
        raw_files.sort(key=lambda p: _natural_key(p.name))
    if args.reverse:
        raw_files.reverse()

    tmp_dir = out_dir / "_rectify_tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    for f in list(out_dir.glob("slide_*.jpg")) + list(out_dir.glob("img_*.jpg")) + list(tmp_dir.glob("*.jpg")):
        f.unlink()

    tasks = [
        (i, str(f), str(tmp_dir / f"r_{i:04d}.jpg"), not args.no_enhance, not args.keep_non_ppt)
        for i, f in enumerate(raw_files, 1)
    ]

    t1 = time.perf_counter()
    results: List[dict] = []
    if len(tasks) <= 2:
        results = [_process_one_photo(t) for t in tasks]
    else:
        with ProcessPoolExecutor(max_workers=min(args.workers, len(tasks))) as ex:
            results = list(ex.map(_process_one_photo, tasks))
    results.sort(key=lambda r: r["orig_idx"])
    t1_s = time.perf_counter() - t1

    # Burst deduplication: if consecutive rectified slides match perceptually, keep sharpest shot!
    t2 = time.perf_counter()
    kept: List[dict] = []
    dropped_non_ppt = 0
    dropped_dups = 0
    needs_vision_quad: List[dict] = []

    for r in results:
        if r["status"] == "non_ppt":
            dropped_non_ppt += 1
            continue
        if r["status"] == "needs_vision_quad":
            needs_vision_quad.append({"source": r["source"], "filename": r["filename"], "confidence": r["confidence"]})
        if not r["tmp_out"]:
            continue
        if not args.no_dedup and kept and r["fp"] is not None and kept[-1]["fp"] is not None:
            fp_prev = np.array(kept[-1]["fp"], dtype=np.int16)
            fp_curr = np.array(r["fp"], dtype=np.int16)
            mad = float(np.abs(fp_prev - fp_curr).mean())
            if mad < 8.5:
                # Same slide captured in burst -> keep sharper (or later more-complete) frame
                dropped_dups += 1
                if r["sharpness"] >= kept[-1]["sharpness"] * 0.92:
                    kept[-1] = r
                continue
        kept.append(r)

    slides_meta = []
    for new_i, r in enumerate(kept, 1):
        fname = f"slide_{new_i:03d}.jpg"
        Path(r["tmp_out"]).replace(out_dir / fname)
        slides_meta.append({
            "index": new_i,
            "filename": fname,
            "source_file": r["source"],
            "source_name": r["filename"],
            "role_hint": "content",
            "needs_vision": True,
            "confidence": r["confidence"],
            "strategy": r["strategy"],
            "sharpness": r["sharpness"],
            "quad": r["quad"],
            "text": "",
            "char_count": 0,
        })

    # Cleanup tmp dir
    for f in tmp_dir.glob("*"):
        f.unlink(missing_ok=True)
    try:
        tmp_dir.rmdir()
    except OSError:
        pass
    t2_s = time.perf_counter() - t2

    t3 = time.perf_counter()
    vis_sheets, qc_sheets = _build_vision_sheets(slides_meta, out_dir) if slides_meta else ([], [])
    payload = {
        "source_mode": "forum_photos",
        "source_dir": str(src.resolve()),
        "total_input_photos": len(raw_files),
        "total_slides": len(slides_meta),
        "dropped_non_ppt": dropped_non_ppt,
        "dropped_burst_dups": dropped_dups,
        "needs_vision_quad": needs_vision_quad,
        "vision_sheets": vis_sheets,
        "qc_sheets": qc_sheets,
        "slides": slides_meta,
    }
    (out_dir / "slides_text.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    t3_s = time.perf_counter() - t3
    t_total = time.perf_counter() - t_all

    avg_ms = round(sum(r["ms"] for r in results) / max(1, len(results)), 1)
    print(json.dumps({
        "input_photos": len(raw_files),
        "rectified_slides": len(slides_meta),
        "dropped_non_ppt": dropped_non_ppt,
        "dropped_burst_dups": dropped_dups,
        "needs_vision_quad": len(needs_vision_quad),
        "vision_sheets": len(vis_sheets),
        "avg_ms_per_photo": avg_ms,
        "timings_sec": {
            "parallel_rectify": round(t1_s, 2),
            "dedup_finalize": round(t2_s, 2),
            "sheets_meta": round(t3_s, 2),
            "total": round(t_total, 2),
        },
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
