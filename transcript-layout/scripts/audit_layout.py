#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Deterministic publication-grade layout auditor for transcript-layout v3.0.

Validates PDF + DOCX + Feishu Markdown against strict Chinese typography,
Swiss-Tufte grid alignment, and OOXML integrity gates, and renders PNG preview
snapshots for mandatory visual inspection.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
from layout_spec import NO_LINE_END, NO_LINE_START, get_grid  # noqa: E402


class AuditReport:
    def __init__(self):
        self.items: List[Tuple[str, str, str]] = []
        self.metrics: Dict[str, object] = {}

    def error(self, scope: str, msg: str):
        self.items.append(("ERROR", scope, msg))

    def warn(self, scope: str, msg: str):
        self.items.append(("WARN", scope, msg))

    def ok(self, scope: str, msg: str):
        self.items.append(("OK", scope, msg))

    @property
    def errors(self):
        return [x for x in self.items if x[0] == "ERROR"]

    @property
    def warnings(self):
        return [x for x in self.items if x[0] == "WARN"]


def norm_key(text: str) -> str:
    s = (text or "").replace("\u2060", "").replace("\ufeff", "")
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = re.sub(r"(?<!\*)\*([^*]+?)\*(?!\*)", r"\1", s)
    return re.sub(r"\s+", "", s)


def extract_expected_units(md_path: Path):
    raw = md_path.read_text(encoding="utf-8").replace("\r\n", "\n")
    headings, paragraphs = [], []
    for line in raw.split("\n"):
        s = line.strip()
        if not s or re.fullmatch(r"-{3,}|\*{3,}", s):
            continue
        if re.search(r"\{\{img(?:-pair)?:[^|}]*\|[^}]*\}\}", s):
            continue
        if s.startswith("# "):
            headings.append((1, norm_key(s[2:])))
        elif s.startswith("## "):
            headings.append((2, norm_key(s[3:])))
        elif s.startswith("### "):
            headings.append((3, norm_key(s[4:])))
        elif s.startswith("|") and re.fullmatch(r"[|\s:\-]+", s):
            continue
        elif s.startswith("|"):
            paragraphs.extend([norm_key(c) for c in s.strip("|").split("|") if norm_key(c)])
        elif s.startswith(">"):
            k = norm_key(s.lstrip(">").strip())
            if k:
                paragraphs.append(k)
        elif re.match(r"^[-*]\s+", s):
            k = norm_key(re.sub(r"^[-*]\s+", "", s))
            if k:
                paragraphs.append(k)
        elif re.match(r"^\d+[.、]\s+", s):
            k = norm_key(re.sub(r"^\d+[.、]\s+", "", s))
            if k:
                paragraphs.append(k)
        else:
            k = norm_key(s)
            if len(k) >= 4:
                paragraphs.append(k)
    return headings, paragraphs


def check_pdf(
    rep: AuditReport,
    pdf_path: Path,
    headings: List[Tuple[int, str]],
    paragraphs: List[str],
    meta: Dict[str, str],
    include_toc: bool = False,
):
    import fitz

    scope = "PDF"
    if not pdf_path.is_file():
        rep.error(scope, f"PDF not found: {pdf_path}")
        return

    doc = fitz.open(str(pdf_path))
    n_pages = len(doc)
    rep.metrics["pdf_pages"] = n_pages
    if n_pages == 0:
        rep.error(scope, "PDF has 0 pages")
        doc.close()
        return

    grid = get_grid()
    top_pt = grid.margin_top_mm * 72.0 / 25.4
    bottom_pt = grid.margin_bottom_mm * 72.0 / 25.4

    blank_pages, bad_start, bad_end, runts = [], [], [], []
    orphaned_headings, fig_cap_splits, img_overflow = [], [], []
    raw_table_pipes, missing_markers = 0, 0

    heading_keys = set()
    for _, k in headings:
        if len(k) >= 2:
            heading_keys.add(k)
            stripped = re.sub(r"^(?:第[一二三四五六七八九十百\d]+[章节部分]|(?:[一二三四五六七八九十]+|\d+)[、.．])", "", k)
            if len(stripped) >= 2:
                heading_keys.add(stripped)

    all_body_text_parts = []
    # Auto-detect multi-page TOC end so long monographs with 30+ TOC entries never false-flag page 3
    body_start_page = 1
    if include_toc:
        body_start_page = 2
        for pi_probe in range(1, min(6, n_pages)):
            p_lines = [ln.strip() for ln in doc[pi_probe].get_text("text").splitlines() if ln.strip()]
            # Body pages contain at least one prose paragraph (>48 chars) not in heading_keys
            has_prose = any(len(norm_key(ln)) >= 48 and norm_key(ln) not in heading_keys for ln in p_lines)
            if has_prose:
                body_start_page = pi_probe
                break
    prev_ended_with_img = False

    for pi in range(n_pages):
        page = doc[pi]
        pw, ph = page.rect.width, page.rect.height
        images_on_page = page.get_image_info(xrefs=True)
        d = page.get_text("dict")

        content_lines = []
        for blk in d.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                txt = "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip()
                if not txt:
                    continue
                x0, y0, x1, y1 = ln["bbox"]
                if pi >= body_start_page:
                    if y1 < top_pt - 3 or y0 > ph - bottom_pt + 3:
                        continue
                    if y0 > ph - bottom_pt - 16 and re.fullmatch(r"[—\-–\s]*\d+(\s*/\s*\d+)?[—\-–\s]*", txt):
                        continue
                content_lines.append((y0, y1, x0, x1, txt))

        content_lines.sort(key=lambda t: (round(t[0], 1), round(t[2], 1)))
        if not content_lines and not images_on_page:
            blank_pages.append(pi + 1)

        if pi == 1 and not include_toc and len(content_lines) <= 2 and not images_on_page:
            joined = "".join(x[4] for x in content_lines)
            if meta.get("date") and meta["date"] in joined and len(joined) < 40:
                rep.error(scope, f"Page 2 appears to be cover overflow: “{joined}”")

        is_part_page = (
            pi >= body_start_page
            and not images_on_page
            and len(content_lines) <= 2
            and any(re.fullmatch(r"第[一二三四五六七八九十]+部分|PART\s*\d+", x[4]) for x in content_lines)
        )

        if pi >= body_start_page and not is_part_page:
            for y0, y1, x0, x1, txt in content_lines:
                if "[图片缺失" in txt:
                    missing_markers += 1
                if re.search(r"\|\s*---+\s*\|", txt):
                    raw_table_pipes += 1
                all_body_text_parts.append(norm_key(txt))

                if txt[0] in NO_LINE_START and not (txt[0].isascii() and len(txt) > 1 and txt[1].isdigit()):
                    bad_start.append(f"p{pi + 1}: “{txt[:16]}”")
                if txt[-1] in NO_LINE_END and len(txt) > 1:
                    bad_end.append(f"p{pi + 1}: “{txt[-16:]}”")
                if len(txt) <= 2 and re.fullmatch(r"[\u4e00-\u9fff][。！？；，”’》」』）】]?", txt):
                    if norm_key(txt) not in heading_keys and not re.fullmatch(r"[一二三四五六七八九十]+", txt):
                        runts.append(f"p{pi + 1}: “{txt}”")

            if content_lines and pi < n_pages - 1:
                last_y0, last_y1, _, _, last_txt = content_lines[-1]
                has_img_below = any(im["bbox"][1] > last_y1 - 2 for im in images_on_page)
                if not has_img_below and norm_key(last_txt) in heading_keys:
                    orphaned_headings.append(f"p{pi + 1}: “{last_txt[:24]}”")

            real_imgs = [
                im for im in images_on_page
                if (im["bbox"][2] - im["bbox"][0]) >= 24 and (im["bbox"][3] - im["bbox"][1]) >= 24
            ]
            if prev_ended_with_img and content_lines:
                first_y0, _, _, _, first_txt = content_lines[0]
                has_img_above = any(im["bbox"][3] <= first_y0 + 6 for im in real_imgs)
                if not has_img_above and re.match(r"^(图\s*\d+|Fig\.?\s*\d+)", first_txt):
                    fig_cap_splits.append(f"p{pi}→p{pi + 1}: caption “{first_txt[:22]}” separated from image")

            if real_imgs:
                max_img_y1 = max(im["bbox"][3] for im in real_imgs)
                max_txt_y1 = max((t[1] for t in content_lines), default=0)
                prev_ended_with_img = max_img_y1 > max_txt_y1 + 2
                for im in real_imgs:
                    ix0, iy0, ix1, iy1 = im["bbox"]
                    if ix0 < -2 or ix1 > pw + 2 or iy0 < -2 or iy1 > ph + 2:
                        img_overflow.append(f"p{pi + 1}: bbox out of A4 page")
            else:
                prev_ended_with_img = False
        else:
            prev_ended_with_img = False

    full_pdf_text = "".join(all_body_text_parts)
    pos, missing_paras = 0, 0
    for pkey in paragraphs:
        probe = pkey[:28]
        idx = full_pdf_text.find(probe, pos)
        if idx < 0:
            idx = full_pdf_text.find(probe)
        if idx < 0:
            missing_paras += 1
        else:
            pos = max(pos, idx + len(probe))

    unembedded_fonts, embedded_fonts = set(), set()
    for pi in range(n_pages):
        for f in doc[pi].get_fonts(full=True):
            ext, ftype, basefont = f[1], f[2], f[3]
            if ftype == "Type3":
                continue
            clean_name = basefont.split("+")[-1] if basefont else "?"
            if ext and ext != "n/a":
                embedded_fonts.add(clean_name)
            else:
                unembedded_fonts.add(clean_name)

    toc = doc.get_toc()
    pdf_meta = doc.metadata or {}
    doc.close()

    rep.metrics.update(
        {
            "pdf_pages": n_pages,
            "pdf_blank_pages": len(blank_pages),
            "pdf_missing_paragraphs": missing_paras,
            "pdf_missing_figures": missing_markers,
            "pdf_raw_table_pipes": raw_table_pipes,
            "pdf_kinsoku_start_violations": len(bad_start),
            "pdf_kinsoku_end_violations": len(bad_end),
            "pdf_runt_lines": len(runts),
            "pdf_orphaned_headings": len(orphaned_headings),
            "pdf_fig_cap_splits": len(fig_cap_splits),
            "pdf_img_overflows": len(img_overflow),
            "pdf_unembedded_fonts": len(unembedded_fonts),
            "pdf_bookmarks": len(toc),
            "pdf_has_title_meta": bool(pdf_meta.get("title")),
        }
    )

    if blank_pages:
        rep.error(scope, f"Blank pages detected: {blank_pages}")
    else:
        rep.ok(scope, f"Zero blank pages ({n_pages} total pages)")
    if missing_paras:
        rep.error(scope, f"{missing_paras}/{len(paragraphs)} paragraphs missing from PDF body")
    else:
        rep.ok(scope, f"All {len(paragraphs)} content paragraphs present in PDF")
    if missing_markers:
        rep.error(scope, f"{missing_markers} missing-figure placeholder(s)")
    if raw_table_pipes:
        rep.error(scope, f"{raw_table_pipes} unrendered Markdown table pipe line(s)")
    if bad_start:
        rep.error(scope, f"Kinsoku line-start violations ({len(bad_start)}): " + "; ".join(bad_start[:5]))
    if bad_end:
        rep.error(scope, f"Kinsoku line-end violations ({len(bad_end)}): " + "; ".join(bad_end[:5]))
    if not bad_start and not bad_end:
        rep.ok(scope, "Chinese line-break rules (避头尾禁则): 0 violations")
    if runts:
        rep.warn(scope, f"Single-char runt lines ({len(runts)}): " + "; ".join(runts[:5]))
    if orphaned_headings:
        rep.error(scope, f"Orphaned headings at page bottom ({len(orphaned_headings)}): " + "; ".join(orphaned_headings[:5]))
    else:
        rep.ok(scope, "Zero orphaned headings at page bottom")
    if fig_cap_splits:
        rep.error(scope, f"Figure-caption splits ({len(fig_cap_splits)}): " + "; ".join(fig_cap_splits[:4]))
    else:
        rep.ok(scope, "Zero figure-caption cross-page splits")
    if img_overflow:
        rep.error(scope, f"Image page overflow ({len(img_overflow)}): " + "; ".join(img_overflow[:4]))
    if unembedded_fonts:
        rep.error(scope, f"Unembedded fonts: {', '.join(sorted(unembedded_fonts))}")
    else:
        rep.ok(scope, f"All fonts embedded ({len(embedded_fonts)} font(s))")
    if len(headings) >= 2 and not toc:
        rep.error(scope, "Missing PDF bookmarks/outline")
    elif toc:
        rep.ok(scope, f"PDF bookmarks present ({len(toc)} entries)")
    if not pdf_meta.get("title"):
        rep.warn(scope, "PDF metadata /Title is empty")


def check_docx(rep: AuditReport, docx_path: Path, headings: List[Tuple[int, str]]):
    scope = "DOCX"
    if not docx_path.is_file():
        rep.error(scope, f"DOCX not found: {docx_path}")
        return

    grid = get_grid()
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    with zipfile.ZipFile(str(docx_path), "r") as z:
        xml_bytes = z.read("word/document.xml")
        hdr_ftr_xml = ""
        has_header = False
        for n in z.namelist():
            if n.startswith("word/header"):
                has_header = True
                hdr_ftr_xml += z.read(n).decode("utf-8", errors="ignore")
            elif n.startswith("word/footer"):
                hdr_ftr_xml += z.read(n).decode("utf-8", errors="ignore")

    root = ET.fromstring(xml_bytes)

    pgMar = root.find(".//w:sectPr/w:pgMar", ns)
    if pgMar is not None:
        t2m = lambda v: int(v) / 56.6929
        got = {k: t2m(pgMar.attrib.get(f"{{{ns['w']}}}{k}", 0)) for k in ("top", "bottom", "left", "right")}
        exp = {"top": grid.margin_top_mm, "bottom": grid.margin_bottom_mm, "left": grid.margin_left_mm, "right": grid.margin_right_mm}
        diff = round(max(abs(got[k] - exp[k]) for k in exp), 2)
        rep.metrics["docx_margin_max_diff_mm"] = diff
        if diff > 1.2:
            rep.error(scope, f"Page margins differ from grid spec by {diff} mm")
        else:
            rep.ok(scope, f"Page margins match PDF grid within {diff} mm")

    total_runs, runs_with_ea = 0, 0
    for r in root.findall(".//w:r", ns):
        txt = "".join(t.text or "" for t in r.findall("w:t", ns))
        if not txt.strip():
            continue
        total_runs += 1
        rFonts = r.find("w:rPr/w:rFonts", ns)
        if rFonts is not None and rFonts.attrib.get(f"{{{ns['w']}}}eastAsia"):
            runs_with_ea += 1
    ea_ratio = round((runs_with_ea / total_runs * 100.0), 1) if total_runs else 100.0
    rep.metrics["docx_eastasia_font_coverage_pct"] = ea_ratio
    if runs_with_ea < total_runs:
        rep.error(scope, f"w:eastAsia missing on {total_runs - runs_with_ea}/{total_runs} runs ({ea_ratio}%)")
    else:
        rep.ok(scope, f"100% of text runs ({total_runs}) explicitly declare w:eastAsia")

    outline_count = len(root.findall(".//w:pPr/w:outlineLvl", ns))
    keep_next_count = len(root.findall(".//w:pPr/w:keepNext", ns))
    rep.metrics["docx_outline_headings"] = outline_count
    rep.metrics["docx_keep_next_count"] = keep_next_count
    if len(headings) >= 1 and outline_count == 0:
        rep.error(scope, "DOCX headings lack w:outlineLvl")
    elif outline_count:
        rep.ok(scope, f"DOCX outline headings present ({outline_count})")
    if len(headings) >= 1 and keep_next_count == 0:
        rep.error(scope, "DOCX lacks w:keepNext")
    else:
        rep.ok(scope, f"DOCX keepNext rules present ({keep_next_count})")

    body = root.find("w:body", ns)
    prev_br, double_breaks = False, 0
    if body is not None:
        for child in list(body):
            tag = child.tag.split("}")[-1]
            if tag == "p":
                txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
                has_br = any(br.attrib.get(f"{{{ns['w']}}}type") == "page" for br in child.findall(".//w:br", ns))
                has_draw = bool(child.findall(".//w:drawing", ns))
                if has_br and not txt and not has_draw:
                    if prev_br:
                        double_breaks += 1
                    prev_br = True
                elif txt or has_draw:
                    prev_br = False
            elif tag == "tbl":
                prev_br = False
    rep.metrics["docx_double_page_breaks"] = double_breaks
    if double_breaks:
        rep.error(scope, f"Consecutive double page breaks detected ({double_breaks})")
    else:
        rep.ok(scope, "Zero consecutive double page breaks")

    has_page_field = "PAGE" in hdr_ftr_xml
    rep.metrics["docx_has_header"] = has_header
    rep.metrics["docx_has_page_number"] = has_page_field
    if not has_header:
        rep.error(scope, "DOCX missing running header")
    if not has_page_field:
        rep.error(scope, "DOCX missing PAGE number field")
    if has_header and has_page_field:
        rep.ok(scope, "DOCX running header & PAGE field present")


def check_feishu_md(rep: AuditReport, md_path: Path):
    scope = "MD"
    if not md_path.is_file():
        rep.error(scope, f"Feishu Markdown not found: {md_path}")
        return
    txt = md_path.read_text(encoding="utf-8")
    leftover = len(re.findall(r"\{\{img(?:-pair)?:", txt))
    missing = txt.count("[图片缺失")
    links = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", txt)
    rep.metrics["md_image_links"] = len(links)
    if leftover:
        rep.error(scope, f"{leftover} unresolved placeholder(s) left in Feishu MD")
    if missing:
        rep.error(scope, f"{missing} missing-figure marker(s) in Feishu MD")
    if not leftover and not missing:
        rep.ok(scope, f"Feishu Markdown clean ({len(links)} image link(s))")


def check_fidelity(rep: AuditReport, fidelity_path: Path):
    scope = "FIDELITY"
    if not fidelity_path.is_file():
        return
    data = json.loads(fidelity_path.read_text(encoding="utf-8"))
    ret = float(data.get("overall_retention_pct", 0.0))
    unverified_nums = data.get("unverified_numbers", [])
    missing_slides = data.get("missing_content_slides", [])
    ai_cliches = data.get("ai_cliches", [])
    failed_chunks = data.get("failed_chunks", [])
    rep.metrics["fidelity_retention_pct"] = ret
    rep.metrics["fidelity_unverified_numbers"] = len(unverified_nums)
    rep.metrics["fidelity_missing_slides"] = len(missing_slides)
    if ret < 85.0:
        rep.error(scope, f"Verbatim retention too low ({ret:.1f}% < 85%); possible over-condensation")
    else:
        rep.ok(scope, f"Verbatim retention {ret:.1f}% (>= 85% threshold)")
    if unverified_nums:
        rep.error(scope, f"Potential hallucinated number(s) not in raw audio or slides: {', '.join(unverified_nums[:8])}")
    else:
        rep.ok(scope, "Zero unverified/hallucinated numbers")
    if missing_slides:
        rep.error(scope, f"Content slide(s) dropped: {missing_slides[:10]}")
    else:
        rep.ok(scope, f"100% content slides placed monotonically ({data.get('placed_slides_count', 0)} slides)")
    if ai_cliches:
        rep.error(scope, f"Forbidden AI filler phrases detected: {', '.join(ai_cliches)}")
    if failed_chunks:
        rep.error(scope, f"Unresolved failing chunk(s): {failed_chunks}")


def render_snapshots(pdf_path: Path, out_dir: Path, max_pages: int = 8) -> List[str]:
    from concurrent.futures import ThreadPoolExecutor
    import fitz

    out_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    n = len(doc)
    doc.close()
    picks = list(range(n)) if n <= max_pages else sorted({0, 1, 2, n // 2, n - 2, n - 1} & set(range(n)))

    def _one(pi: int) -> str:
        d = fitz.open(str(pdf_path))
        try:
            pix = d[pi].get_pixmap(matrix=fitz.Matrix(150 / 72.0, 150 / 72.0), alpha=False)
            out = out_dir / f"{pdf_path.stem}_p{pi + 1:02d}.png"
            pix.save(str(out))
            return str(out)
        finally:
            d.close()

    with ThreadPoolExecutor(max_workers=min(6, len(picks) or 1)) as ex:
        files = list(ex.map(_one, picks))
    return files


def main():
    ap = argparse.ArgumentParser(description="Audit layout & verbatim fidelity for PDF (and optional DOCX / Feishu MD)")
    ap.add_argument("--manifest", default="")
    ap.add_argument("--markdown", default="")
    ap.add_argument("--pdf", default="")
    ap.add_argument("--docx", default="")
    ap.add_argument("--md", default="")
    ap.add_argument("--fidelity-report", default="")
    ap.add_argument("--date", default="")
    ap.add_argument("--toc", action="store_true")
    ap.add_argument("--snapshots", action="store_true")
    ap.add_argument("--snapshots-dir", default="")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    meta: Dict[str, str] = {"date": args.date}
    include_toc = args.toc
    md_src, pdf_path, docx_path, feishu_md = args.markdown, args.pdf, args.docx, args.md
    fidelity_report = args.fidelity_report
    unused_images: List[str] = []

    if args.manifest:
        m = json.loads(Path(args.manifest).read_text(encoding="utf-8"))
        include_toc = m.get("include_toc", include_toc)
        meta = m.get("meta", meta)
        md_src = md_src or m.get("inputs", {}).get("markdown", "")
        pdf_path = pdf_path or m.get("outputs", {}).get("pdf", "")
        docx_path = docx_path or m.get("outputs", {}).get("docx", "")
        feishu_md = feishu_md or m.get("outputs", {}).get("md", "")
        fidelity_report = fidelity_report or m.get("inputs", {}).get("fidelity_report", "")
        unused_images = m.get("inputs", {}).get("unused_images", [])

    rep = AuditReport()
    headings, paragraphs = extract_expected_units(Path(md_src)) if md_src and os.path.isfile(md_src) else ([], [])

    if unused_images:
        rep.warn("IMAGES", f"{len(unused_images)} image(s) in images/ not placed: {', '.join(unused_images[:6])}")

    if fidelity_report:
        check_fidelity(rep, Path(fidelity_report))
    if pdf_path:
        check_pdf(rep, Path(pdf_path), headings, paragraphs, meta, include_toc=include_toc)
    if docx_path:
        check_docx(rep, Path(docx_path), headings)
    if feishu_md:
        check_feishu_md(rep, Path(feishu_md))

    snaps = []
    if args.snapshots and pdf_path and os.path.isfile(pdf_path):
        sdir = Path(args.snapshots_dir) if args.snapshots_dir else Path(pdf_path).parent / ".layout-preview"
        snaps = render_snapshots(Path(pdf_path), sdir)
        rep.ok("SNAPSHOTS", f"Rendered {len(snaps)} preview PNGs -> {sdir}")

    result = {
        "passed": len(rep.errors) == 0,
        "error_count": len(rep.errors),
        "warning_count": len(rep.warnings),
        "metrics": rep.metrics,
        "snapshots": snaps,
        "items": [{"level": l, "scope": s, "message": msg} for l, s, msg in rep.items],
    }

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        for level, scope, msg in rep.items:
            print(f"{level:5} [{scope:9}] {msg}")
        print(f"\nSummary: {len(rep.errors)} error(s), {len(rep.warnings)} warning(s) -> {'PASS' if not rep.errors else 'FAIL'}")

    return 0 if not rep.errors else 1


if __name__ == "__main__":
    sys.exit(main())
