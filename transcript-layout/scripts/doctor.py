#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cross-platform environment self-check for transcript-layout v5.0.

Checks (100% offline, zero external API calls):
  - OS, CPU cores, Python runtime & packages (PIL, PyMuPDF, PyAV, numpy, python-docx, python-pptx)
  - Headless PDF browser (Chrome / Edge / Chromium)
  - PPTX converters (LibreOffice soffice | Windows PowerPoint COM)
  - Video / Feishu Cloud Doc toolchain (PyAV, ffmpeg, Node.js, iflytek-feishu-api)
  - CJK static print fonts on current OS
"""

from __future__ import annotations

import importlib.util
import json
import os
import platform
import shutil
import sys
from pathlib import Path

REQUIRED_MODULES = {
    "PIL": "Pillow",
    "fitz": "PyMuPDF",
}
OPTIONAL_MODULES = {
    "av": "PyAV (video slides)",
    "numpy": "numpy",
    "docx": "python-docx",
    "lxml": "lxml",
    "pptx": "python-pptx",
}


def find_browser():
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        shutil.which("google-chrome"),
        shutil.which("google-chrome-stable"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("microsoft-edge"),
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def find_pptx_converter():
    for c in [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]:
        if c and os.path.isfile(c):
            return ("libreoffice", c)
    for c in [
        r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE",
    ]:
        if os.path.isfile(c):
            return ("powerpoint_com", c)
    return ("none", None)


def find_ffmpeg():
    for c in [
        os.environ.get("FFMPEG_PATH", ""),
        shutil.which("ffmpeg"),
        str(Path.home() / "WorkBuddy" / "Chat Games" / "output" / "tools" / "ffmpeg.exe"),
        r"C:\ffmpeg\bin\ffmpeg.exe",
        "/usr/local/bin/ffmpeg",
        "/opt/homebrew/bin/ffmpeg",
        "/usr/bin/ffmpeg",
    ]:
        if c and os.path.isfile(c):
            return c
    return None


def find_feishu_api():
    for c in [
        os.environ.get("IFLYTEK_SKILL_ROOT", ""),
        str(Path.home() / ".workbuddy" / "skills" / "iflytek-feishu-api"),
        str(Path.home() / ".gemini" / "config" / "skills" / "iflytek-feishu-api"),
    ]:
        if c and (Path(c) / "scripts" / "lib" / "client.cjs").is_file():
            return c
    return None


def check_fonts():
    if sys.platform == "win32":
        fonts_dir = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "Fonts"
        if not fonts_dir.is_dir():
            return {}
        files = {f.name.lower() for f in fonts_dir.iterdir() if f.is_file()}
        return {
            "STZhongsong": any("stzhongs" in f for f in files),
            "STSong": any("stsong" in f for f in files),
            "Microsoft YaHei": any("msyh" in f for f in files),
            "SimSun": any("simsun" in f for f in files),
        }
    if sys.platform == "darwin":
        return {"Songti SC (macOS)": True, "PingFang SC (macOS)": True}
    fc = shutil.which("fc-list")
    if fc:
        import subprocess
        out = subprocess.run([fc, ":lang=zh"], capture_output=True, text=True).stdout
        return {
            "Noto Serif CJK": "Noto Serif CJK" in out or "Source Han Serif" in out,
            "Noto Sans CJK": "Noto Sans CJK" in out or "Source Han Sans" in out,
        }
    return {}


def find_best_python():
    """Probe local Python installs so agents immediately pick an interpreter with PIL+fitz without failing on pip."""
    import glob
    import subprocess
    cands = [sys.executable, shutil.which("python"), shutil.which("python3")]
    local_app = os.environ.get("LOCALAPPDATA", "")
    if local_app:
        cands.extend(sorted(glob.glob(os.path.join(local_app, "Programs", "Python", "Python*", "python.exe")), reverse=True))
    for p in ("C:/Python312/python.exe", "C:/Python311/python.exe", "C:/Python310/python.exe"):
        if os.path.isfile(p):
            cands.append(p)
    seen = set()
    best = None
    best_score = -1
    for c in cands:
        if not c or c in seen or not os.path.isfile(c):
            continue
        seen.add(c)
        try:
            r = subprocess.run(
                [c, "-c", "import importlib.util as u; mods=['PIL','fitz','av','numpy','docx']; print(','.join(m for m in mods if u.find_spec(m)))"],
                capture_output=True, text=True, timeout=6,
            )
            if r.returncode == 0:
                have = [m for m in r.stdout.strip().split(",") if m]
                score = (10 if "PIL" in have else 0) + (10 if "fitz" in have else 0) + len(have)
                if score > best_score:
                    best_score = score
                    best = {"executable": c, "modules": have}
        except Exception:
            continue
    return best


def main():
    req = {pkg: importlib.util.find_spec(mod) is not None for mod, pkg in REQUIRED_MODULES.items()}
    opt = {pkg: importlib.util.find_spec(mod) is not None for mod, pkg in OPTIONAL_MODULES.items()}
    missing = [pkg for pkg, ok in req.items() if not ok]
    best_py = find_best_python() if (missing or not opt.get("PyAV (video slides)")) else {"executable": sys.executable, "modules": [m for m, p in {**REQUIRED_MODULES, **OPTIONAL_MODULES}.items() if importlib.util.find_spec(m)]}

    browser = find_browser()
    pptx_kind, pptx_bin = find_pptx_converter()
    ffmpeg_bin = find_ffmpeg()
    node_bin = shutil.which("node")
    feishu_root = find_feishu_api()
    fonts = check_fonts()

    skill_dir = Path(__file__).resolve().parent.parent
    logo_ok = (skill_dir / "assets" / "iflytek_logo_horizontal_dark.png").is_file()
    ready = (not missing) and bool(browser)
    minutes_ready = bool(opt.get("PyAV (video slides)")) and bool(opt.get("numpy"))
    feishu_ready = bool(node_bin) and bool(feishu_root)

    result = {
        "version": "5.2",
        "ready": ready,
        "minutes_video_ready": minutes_ready,
        "feishu_doc_ready": feishu_ready,
        "os": f"{platform.system()} {platform.release()} ({os.cpu_count() or 1} cores)",
        "python": {"executable": sys.executable, "version": sys.version.split()[0], "required": req, "optional": opt, "missing": missing, "recommended_python": best_py},
        "pdf_browser": browser,
        "pptx_converter": {"kind": pptx_kind, "path": pptx_bin},
        "ffmpeg": ffmpeg_bin,
        "node": node_bin,
        "iflytek_feishu_api": feishu_root,
        "fonts": fonts,
        "assets": {"default_logo": logo_ok},
    }

    if "--json" in sys.argv:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"transcript-layout v5.2 doctor -> {'READY' if ready else 'NOT READY'} | minutes_video={'OK' if minutes_ready else 'MISSING av/numpy'} | feishu_doc={'OK' if feishu_ready else 'MISSING node/api'}")
        print(f"  OS/CPU : {result['os']}")
        print(f"  Python : {result['python']['executable']} ({result['python']['version']})")
        if best_py and best_py["executable"] != sys.executable:
            print(f"  Switch : USE {best_py['executable']} (has {', '.join(best_py['modules'])}) instead of running pip!")
        print(f"  Core   : {req} | Optional: {opt}")
        if missing:
            print(f"  Install: \"{sys.executable}\" -m pip install {' '.join(missing)}")
        print(f"  Browser: {browser or 'NOT FOUND'}")
        print(f"  PPTX   : {pptx_kind} ({pptx_bin or 'not installed'})")
        print(f"  Video  : PyAV={opt.get('PyAV (video slides)')} | ffmpeg={ffmpeg_bin or 'optional'}")
        print(f"  Feishu : node={node_bin or 'NOT FOUND'} | api={feishu_root or 'NOT FOUND'}")
        print(f"  Fonts  : {', '.join(k for k, v in fonts.items() if v) or 'system default'}")

    return 0 if ready else 1


if __name__ == "__main__":
    sys.exit(main())
