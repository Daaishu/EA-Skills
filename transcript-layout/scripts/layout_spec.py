#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Clean Archival Monograph Design System (transcript-layout v3.1).

Built for long conference transcripts and keynote papers with heterogeneous
embedded images (dark/light PPT slides, charts, field photos):
  - High-density, fatigue-free single reading column:
      A4 (210 x 297 mm), margins Top 21mm / Bottom 20mm / Left 22mm / Right 22mm
      -> 166mm content width (~44 CJK chars/line at 10pt STSong, line-height 1.80)
  - Zero stray decorative lines:
      * No header rule, no chapter side/top lines, no quote bar, no image borders.
      * Hierarchy relies purely on typography (STZhongsong + STSong + Microsoft YaHei),
        whitespace rhythm, and seamless warm-linen matte mounting (#F4F2EC) for images.
  - Balanced Archival Cover:
      * Warm cotton paper (#F5F3EE), official horizontal logo top-left,
        title anchored upper-middle flush-left, speaker & date grounded cleanly
        near the bottom above the subtle acoustic cadence motif.
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Dict

PALETTES: Dict[str, Dict[str, str]] = {
    "archival": {
        "brand": "#162D47",       # 品牌深靛（仅用于横版 Logo、章号与图号）
        "cover_bg": "#F5F3EE",    # 档案馆暖棉纸封面底色
        "cover_line": "#D6D1C5",  # 封面极细声律刻线
        "mat_bg": "#F4F2EC",      # 无边框暖麻哑光图版衬底
        "ink": "#1C1B19",         # 暖炭墨正文
        "muted": "#66625B",       # 暖石灰引文/图注
        "subtle": "#99948B",      # 眉题与页码
        "rule": "#E4E0D8",        # 仅用于三线表内细线
    },
    "slate": {
        "brand": "#162D47",
        "cover_bg": "#14263B",    # 深靛精装封面（配反白横版 Logo）
        "cover_line": "#354B63",
        "mat_bg": "#F3F4F6",
        "ink": "#1C1E21",
        "muted": "#646A73",
        "subtle": "#949AA3",
        "rule": "#E2E5EA",
    },
}


@dataclass(frozen=True)
class MonographGrid:
    name: str = "monograph"
    # Balanced high-density A4 margins (mm) — 166mm full reading width (~44 CJK chars/line)
    margin_top_mm: float = 21.0
    margin_bottom_mm: float = 20.0
    margin_left_mm: float = 22.0
    margin_right_mm: float = 22.0
    # Typography (pt)
    body_size_pt: float = 10.0
    line_height: float = 1.80
    para_after_pt: float = 6.5
    first_line_indent_em: float = 2.0
    h1_size_pt: float = 15.0
    h2_size_pt: float = 11.4
    h3_size_pt: float = 10.2
    quote_size_pt: float = 9.8
    caption_size_pt: float = 8.4
    header_size_pt: float = 7.8
    # Seamless matte mounting geometry (mm)
    mat_pad_x_mm: float = 6.5
    mat_pad_y_mm: float = 6.0
    img_landscape_max_h_mm: float = 102.0
    img_low_density_max_h_mm: float = 68.0
    img_portrait_max_h_mm: float = 114.0
    img_pair_max_h_mm: float = 84.0
    # Cross-OS static print fonts (Windows: STZhongsong/STSong/YaHei | macOS: Songti SC/PingFang SC | Linux: Noto CJK)
    css_display: str = '"STZhongsong", "Songti SC", "Noto Serif CJK SC", "Source Han Serif SC", "STSong", serif'
    css_serif: str = '"STSong", "Songti SC", "Noto Serif CJK SC", "Source Han Serif SC", "SimSun", serif'
    css_sans: str = '"Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "Source Han Sans SC", sans-serif'
    css_mono: str = '"Cascadia Mono", "SF Mono", "Consolas", monospace'
    docx_display: str = "华文中宋"
    docx_serif: str = "华文宋体"
    docx_sans: str = "Microsoft YaHei"
    docx_mono: str = "Consolas"

    @property
    def content_width_mm(self) -> float:
        return 210.0 - self.margin_left_mm - self.margin_right_mm

    @property
    def content_height_mm(self) -> float:
        return 297.0 - self.margin_top_mm - self.margin_bottom_mm


def _has_windows_font(substrings) -> bool:
    fonts_dir = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "Fonts")
    if not os.path.isdir(fonts_dir):
        return False
    names = {f.lower() for f in os.listdir(fonts_dir)}
    return any(any(s.lower() in n for n in names) for s in substrings)


def get_grid(name: str = "monograph") -> MonographGrid:
    import sys
    if sys.platform == "darwin":
        return MonographGrid(name=name, docx_display="Songti SC", docx_serif="Songti SC", docx_sans="PingFang SC")
    if sys.platform != "win32":
        return MonographGrid(name=name, docx_display="Noto Serif CJK SC", docx_serif="Noto Serif CJK SC", docx_sans="Noto Sans CJK SC")
    display_docx = "华文中宋" if _has_windows_font(("stzhongsong", "stzhongs")) else "STSong"
    serif_docx = "华文宋体" if _has_windows_font(("stsong",)) else "宋体"
    return MonographGrid(
        name=name,
        docx_display=display_docx,
        docx_serif=serif_docx,
        docx_sans="Microsoft YaHei",
    )


# Chinese line-breaking forbidden punctuation sets (GB/T 15834 & W3C CLREQ)
NO_LINE_START = set("，。、！？；：）》」』】〕〉’”％‰℃·")
NO_LINE_END = set("（《「『【〔〈‘“")
