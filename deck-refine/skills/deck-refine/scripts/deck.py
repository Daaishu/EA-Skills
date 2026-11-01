#!/usr/bin/env python3
"""deck — one entry point for the deck-refine skill.

  deck doctor                         environment check (+ installs fonts from ../fonts)
  deck inspect IN.pptx [--slides 2,5] condensed structure: shapes, text, sizes, colours, fonts, flags
  deck sheet IN.pptx [--out sheet.jpg] numbered contact sheet of every slide (low dpi)
  deck render IN.pptx [--slides 2,5] [--dpi 110] [--out dir]   full-size PNG/JPG per slide
  deck slim IN.pptx --keep 1,9,14 --out OUT.pptx   keep only some slides (+drop orphaned media)
  deck brand IN.pptx --out KITDIR     pull masters' background/logo, theme colours, title geometry
  deck verify ORIG.pptx NEW.pptx [--level L1|L2] [--scenario hall|briefing|keynote|default]
"""
import sys, os, re, json, glob, math, shutil, zipfile, argparse, tempfile, subprocess, unicodedata, colorsys
from collections import Counter, defaultdict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deckkit import *  # noqa
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
PLUGIN_ROOT = os.path.dirname(os.path.dirname(SKILL_DIR))

WIN_SAFE = {'微软雅黑', 'Microsoft YaHei', 'Microsoft YaHei UI', '等线', 'DengXian', '等线 Light', 'DengXian Light', '微软雅黑 Light', 'Microsoft YaHei Light', 'Microsoft YaHei UI Light',
            '黑体', 'SimHei', '宋体', 'SimSun', '新宋体', 'NSimSun', '仿宋', 'FangSong', '楷体', 'KaiTi',
            'Arial', 'Arial Black', 'Calibri', 'Calibri Light', 'Cambria', 'Segoe UI', 'Segoe UI Semibold',
            'Segoe UI Light', 'Bahnschrift', 'Bahnschrift SemiBold', 'Bahnschrift Light', 'Times New Roman',
            'Consolas', 'Georgia', 'Tahoma', 'Verdana', 'Symbol', 'Wingdings', 'Impact', 'Trebuchet MS'}

SCENARIOS = {  # minimum readable sizes (pt): body text, notes/sources
    'hall': (20, 10),       # 展厅大屏
    'briefing': (16, 9),    # 中心组报告讲解
    'keynote': (18, 9),     # 大会论坛主旨报告（备注/来源本就是给会后看的，小而统一）
    'default': (14, 9),
}


# ================================================================== helpers
def parse_slides(s):
    if not s:
        return None
    out = []
    for part in s.split(','):
        if '-' in part:
            a, b = part.split('-'); out += list(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return out


def find_office_wrapper():
    pats = [os.path.expanduser('~/.claude/skills/**/pptx/scripts/office/soffice.py'),
            '/mnt/skills/**/pptx/scripts/office/soffice.py']
    for p in pats:
        hits = glob.glob(p, recursive=True)
        if hits:
            return hits[0]
    return None


def run_soffice(args, timeout=900):
    w = find_office_wrapper()
    if w:
        sys.path.insert(0, os.path.dirname(os.path.dirname(w)))
        try:
            from office.soffice import run_soffice as rs
            return rs(args, capture_output=True, timeout=timeout)
        except Exception:
            pass
    prof = tempfile.mkdtemp(prefix='lo_profile_')
    env = dict(os.environ, SAL_USE_VCLPLUGIN='svp')
    return subprocess.run(['soffice', '-env:UserInstallation=file://' + prof] + list(args),
                          capture_output=True, env=env, timeout=timeout)


def to_pdf(pptx, outdir):
    os.makedirs(outdir, exist_ok=True)
    run_soffice(['--headless', '--convert-to', 'pdf', '--outdir', outdir, pptx])
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + '.pdf')
    if not os.path.exists(pdf):
        sys.exit('render failed: LibreOffice produced no PDF for %s' % pptx)
    return pdf


def slide_order_parts(deck):
    return ['ppt/slides/slide%d.xml' % n for n in deck.slide_numbers()]


# ------------------------------------------------------------------ theme colour resolution
class Palette:
    def __init__(self, deck, master_part):
        self.colors = {}
        mrels = deck.rels(master_part)
        theme = [deck.resolve(master_part, t) for t in mrels.values() if 'theme' in t]
        if theme:
            th = deck.tree(theme[0]).getroot()
            cs = th.find('.//' + A + 'clrScheme')
            if cs is not None:
                for el in cs:
                    k = etree.QName(el).localname
                    c = el[0]
                    v = c.get('lastClr') or c.get('val')
                    if v and len(v) == 6:
                        self.colors[k] = v.upper()
        cm = deck.tree(master_part).getroot().find(P + 'clrMap')
        self.map = dict(cm.attrib) if cm is not None else {}

    def resolve(self, el):
        """a:srgbClr / a:schemeClr element -> (rgb tuple, alpha 0..1)."""
        if el.tag == A + 'srgbClr':
            rgb = hex_rgb(el.get('val'))
        elif el.tag == A + 'schemeClr':
            k = el.get('val')
            k = self.map.get(k, k)
            k = {'bg1': 'lt1', 'tx1': 'dk1', 'bg2': 'lt2', 'tx2': 'dk2'}.get(k, k)
            rgb = hex_rgb(self.colors.get(k, '000000'))
        elif el.tag == A + 'sysClr':
            rgb = hex_rgb(el.get('lastClr') or '000000')
        else:
            return None, 1.0
        alpha = 1.0
        h, l, s = colorsys.rgb_to_hls(*(v / 255 for v in rgb))
        changed = False
        for m in el:
            n = etree.QName(m).localname; v = int(m.get('val', '100000')) / 100000
            if n == 'alpha':
                alpha = v
            elif n == 'lumMod':
                l *= v; changed = True
            elif n == 'lumOff':
                l += v; changed = True
            elif n == 'shade':
                l *= v; changed = True
            elif n == 'tint':
                l = l + (1 - l) * (1 - v); changed = True
        if changed:
            rgb = tuple(int(round(c * 255)) for c in colorsys.hls_to_rgb(h, max(0, min(1, l)), s))
        return rgb, alpha


def chain(deck, slide_part):
    rels = deck.rels(slide_part)
    layout = [deck.resolve(slide_part, t) for t in rels.values() if 'slideLayout' in t][0]
    lrels = deck.rels(layout)
    master = [deck.resolve(layout, t) for t in lrels.values() if 'slideMaster' in t][0]
    return layout, master


def fill_of(el, pal):
    """Fill of a shape as (rgb, alpha) or ('pic', path) or None."""
    spPr = el.find(P + 'spPr')
    if spPr is None:
        return None
    sf = spPr.find(A + 'solidFill')
    if sf is not None and len(sf):
        return pal.resolve(sf[0])
    gf = spPr.find(A + 'gradFill')
    if gf is not None:
        cols = [pal.resolve(gs[0]) for gs in gf.iter(A + 'gs') if len(gs)]
        if cols:
            rgb = tuple(sum(c[0][i] for c in cols) / len(cols) for i in range(3))
            return rgb, sum(c[1] for c in cols) / len(cols)
    return None


def page_background(deck, slide_part, pal, frac_box):
    """Approximate colour behind a fractional region of the slide from slide/layout/master backgrounds."""
    layout, master = chain(deck, slide_part)
    sw, sh = slide_size(deck)
    for part in (slide_part, layout, master):
        t = deck.tree(part)
        # full-slide pictures (drawn backgrounds)
        best = None
        for el, box, _ in walk(t):
            if el.tag == P + 'pic' and box and box[2] * box[3] >= 0.85 * sw * sh:
                best = el
        if best is not None and part != slide_part:
            try:
                return image_luma(deck.image_of(part, best), frac_box), 'image'
            except Exception:
                pass
        bg = t.getroot().find(P + 'cSld/' + P + 'bg')
        if bg is not None:
            bgPr = bg.find(P + 'bgPr')
            if bgPr is not None:
                sf = bgPr.find(A + 'solidFill')
                if sf is not None:
                    return pal.resolve(sf[0])[0], 'solid'
                bf = bgPr.find(A + 'blipFill')
                if bf is not None:
                    rid = bf.find(A + 'blip').get(R + 'embed')
                    try:
                        return image_luma(deck.path(deck.resolve(part, deck.rels(part)[rid])), frac_box), 'image'
                    except Exception:
                        pass
            ref = bg.find(P + 'bgRef')
            if ref is not None and len(ref):
                return pal.resolve(ref[0])[0], 'scheme'
    return (255, 255, 255), 'default'


# ------------------------------------------------------------------ text metrics
def char_em(ch):
    if ch == ' ':
        return 0.3
    if unicodedata.east_asian_width(ch) in ('W', 'F'):
        return 1.0
    if ch.isupper():
        return 0.65
    if ch.isdigit():
        return 0.56
    return 0.5


def para_runs(p, default_sz):
    out = []
    lst_sz = default_sz
    ppr = p.find(A + 'pPr')
    if ppr is not None and ppr.find(A + 'defRPr') is not None and ppr.find(A + 'defRPr').get('sz'):
        lst_sz = int(ppr.find(A + 'defRPr').get('sz')) / 100
    for r in p:
        if r.tag in (A + 'r', A + 'fld'):
            rpr = r.find(A + 'rPr')
            sz = int(rpr.get('sz')) / 100 if rpr is not None and rpr.get('sz') else lst_sz
            t = r.find(A + 't')
            out.append((t.text or '' if t is not None else '', sz, rpr))
        elif r.tag == A + 'br':
            out.append(('\n', lst_sz, None))
    return out


def shape_default_size(sp):
    lst = sp.find('.//' + A + 'lstStyle')
    if lst is not None:
        for lvl in lst:
            d = lvl.find(A + 'defRPr')
            if d is not None and d.get('sz'):
                return int(d.get('sz')) / 100
    return 18.0


def estimate_overflow(sp, box):
    """Return (needed_h_in, avail_h_in, max_line_w_in, avail_w_in, wraps_title) or None."""
    body = sp.find(P + 'txBody')
    if body is None or not text_of(sp).strip() or box is None:
        return None
    bp = body.find(A + 'bodyPr')
    li = int(bp.get('lIns', 91440)); ri = int(bp.get('rIns', 91440))
    ti = int(bp.get('tIns', 45720)); bi = int(bp.get('bIns', 45720))
    aw = IN(box[2] - li - ri); ah = IN(box[3] - ti - bi)
    wrap = bp.get('wrap', 'square') != 'none'
    dsz = shape_default_size(sp)
    need = 0.0; maxw = 0.0; title_wrap = False
    for p in body.findall(A + 'p'):
        rs = para_runs(p, dsz)
        ppr = p.find(A + 'pPr')
        lnpct = 1.0
        exact = None
        if ppr is not None and ppr.find(A + 'lnSpc/' + A + 'spcPct') is not None:
            lnpct = int(ppr.find(A + 'lnSpc/' + A + 'spcPct').get('val')) / 100000
        if ppr is not None and ppr.find(A + 'lnSpc/' + A + 'spcPts') is not None:
            exact = int(ppr.find(A + 'lnSpc/' + A + 'spcPts').get('val')) / 100     # exact pitch in pt
        if not rs:
            sz = dsz
            end = p.find(A + 'endParaRPr')
            if end is not None and end.get('sz'):
                sz = int(end.get('sz')) / 100
            need += sz * 1.2 * lnpct / 72
            continue
        width = 0.0; lines = 1; cur = 0.0; big = max(s for _, s, _ in rs)
        for t, sz, _ in rs:
            for ch in t:
                if ch == '\n':
                    lines += 1; cur = 0; continue
                w = char_em(ch) * sz / 72
                cur += w; width = max(width, cur)
        maxw = max(maxw, width)
        if wrap and aw > 0:
            lines = max(lines, math.ceil(width / aw - 0.02))
        if big >= 26 and lines > 1:
            title_wrap = True
        need += lines * (exact if exact else big * 1.2 * lnpct) / 72
    return need, ah, maxw, aw, title_wrap


# ================================================================== doctor
def cmd_doctor(a):
    ok = True
    print('python', sys.version.split()[0])
    for mod in ('lxml', 'PIL', 'pptx'):
        try:
            __import__(mod); print('  %-8s ok' % mod)
        except ImportError:
            print('  %-8s MISSING  -> pip install %s' % (mod, {'PIL': 'pillow', 'pptx': 'python-pptx'}.get(mod, mod)))
            ok = ok and mod != 'pptx'
    for exe in ('soffice', 'pdftoppm'):
        p = shutil.which(exe)
        print('  %-8s %s' % (exe, p or 'MISSING'))
        ok = ok and bool(p)
    w = find_office_wrapper()
    print('  office wrapper', w or 'not found (plain soffice will be used)')
    # fonts: install user-provided Windows fonts for faithful previews
    fdirs = [os.path.join(PLUGIN_ROOT, 'fonts'), os.path.join(SKILL_DIR, 'fonts'), os.path.expanduser('~/.deck-refine/fonts')]
    found = []
    for d in fdirs:
        found += glob.glob(os.path.join(d, '*.tt[cf]')) + glob.glob(os.path.join(d, '*.otf'))
    if found:
        dst = os.path.expanduser('~/.fonts'); os.makedirs(dst, exist_ok=True)
        for f in found:
            shutil.copy(f, dst)
        subprocess.run(['fc-cache', '-f', dst], capture_output=True)
        print('  fonts    installed %d file(s): %s' % (len(found), ', '.join(os.path.basename(f) for f in found)))
    have = subprocess.run(['fc-list', ':', 'family'], capture_output=True, text=True).stdout
    for fam in ('Microsoft YaHei', 'Bahnschrift', 'DengXian'):
        print('  font %-16s %s' % (fam, 'yes' if fam in have else 'no  (preview uses a substitute; leave ~10% slack on long titles)'))
    print('READY' if ok else 'NOT READY')


# ================================================================== inspect
def short(t, n):
    t = re.sub(r'\s+', ' ', t).strip()
    return t if len(t) <= n else t[:n - 1] + '…'


def cmd_inspect(a):
    d = Deck(tempfile.mkdtemp(prefix='insp_'))
    zipfile.ZipFile(a.pptx).extractall(d.root)
    slide_size(d)
    sw, sh = slide_size()
    want = parse_slides(a.slides)
    fonts = Counter(); colors = Counter()
    print('deck %s  %.2fx%.2f in  %d slides' % (os.path.basename(a.pptx), IN(sw), IN(sh), len(d.slide_numbers())))
    for idx, n in enumerate(d.slide_numbers(), 1):
        part = 'ppt/slides/slide%d.xml' % n
        t = d.tree(part)
        for el in t.getroot().iter(A + 'latin', A + 'ea'):
            if not el.get('typeface', '').startswith('+'):
                fonts[el.get('typeface')] += 1
        for el in t.getroot().iter(A + 'srgbClr'):
            colors[el.get('val').upper()] += 1
        if want and idx not in want:
            continue
        layout, master = chain(d, part)
        lname = d.tree(layout).getroot().find(P + 'cSld').get('name', '')
        print('\n## slide %d  (file slide%d.xml, layout "%s")' % (idx, n, lname))
        for el, box, depth in walk(t):
            kind = etree.QName(el).localname
            nm = name_of(el)
            pos = '' if box is None else '@%.2f,%.2f %.2fx%.2f' % tuple(IN(v) for v in box)
            extra = ''
            if kind == 'pic':
                try:
                    from PIL import Image as _I
                    im = _I.open(d.image_of(part, el)); extra = ' img %dx%d %s' % (im.size[0], im.size[1], im.mode)
                    rgb = image_luma(d.image_of(part, el))
                    extra += ' luma %.2f' % rel_lum(rgb)
                except Exception:
                    pass
            elif kind == 'graphicFrame':
                if el.find('.//' + A + 'tbl') is not None:
                    rows = el.findall('.//' + A + 'tr'); cols = el.findall('.//' + A + 'gridCol')
                    extra = ' TABLE %dx%d' % (len(rows), len(cols))
                elif el.find('.//' + C + 'chart') is not None:
                    extra = ' CHART'
            if kind == 'sp':
                f = el.find(P + 'spPr')
                if f is not None:
                    for tag in ('solidFill', 'gradFill'):
                        if f.find(A + tag) is not None:
                            extra += ' fill:' + tag[:4]
                    g = f.find(A + 'prstGeom')
                    if g is not None and g.get('prst') not in ('rect',):
                        extra += ' ' + g.get('prst')
            txt = text_of(el) if kind in ('sp', 'graphicFrame') else ''
            if kind == 'grpSp':
                txt = ''
            sizes = sorted({int(r.get('sz')) / 100 for r in runs(el) if r.get('sz') and r.tag == A + 'rPr'}) if txt.strip() and kind == 'sp' else []
            cols_ = sorted({run_color(r) for r in runs(el) if run_color(r) and r.tag == A + 'rPr'}) if txt.strip() and kind == 'sp' else []
            line = '%s%-5s %-18s %s%s' % ('  ' * depth, kind, short(nm, 18), pos, extra)
            if txt.strip():
                line += '  "%s"' % short(txt, a.max_text)
                if sizes:
                    line += ' pt' + '/'.join('%g' % s for s in sizes)
                if cols_:
                    line += ' ' + '/'.join(c.replace('scheme:', '~') for c in cols_)
            if box and depth == 0 and (box[0] < -E(0.05) or box[1] < -E(0.05) or box[0] + box[2] > sw + E(0.05) or box[1] + box[3] > sh + E(0.05)):
                line += '  !off-slide'
            if a.max_shapes and kind in ('cxnSp',) and depth > 0:
                continue
            print(line)
    print('\nfonts:', ', '.join('%s(%d)%s' % (f, c, '' if f in WIN_SAFE else '!') for f, c in fonts.most_common()))
    print('colours:', ', '.join('%s(%d)' % (c, k) for c, k in colors.most_common(14)))


# ================================================================== render / sheet
def cmd_render(a):
    out = a.out or os.path.splitext(a.pptx)[0] + '_render'
    os.makedirs(out, exist_ok=True)
    for f in glob.glob(os.path.join(out, 's-*.*')):
        os.remove(f)
    pdf = to_pdf(a.pptx, out)
    want = parse_slides(a.slides)
    if want:
        for n in want:
            subprocess.run(['pdftoppm', '-jpeg', '-r', str(a.dpi), '-f', str(n), '-l', str(n), pdf, os.path.join(out, 's')], check=True)
    else:
        subprocess.run(['pdftoppm', '-jpeg', '-r', str(a.dpi), pdf, os.path.join(out, 's')], check=True)
    files = sorted(glob.glob(os.path.join(out, 's-*.jpg')))
    for f in files:
        print(os.path.abspath(f))


def cmd_sheet(a):
    from PIL import Image as I, ImageDraw
    tmp = tempfile.mkdtemp(prefix='sheet_')
    pdf = to_pdf(a.pptx, tmp)
    subprocess.run(['pdftoppm', '-jpeg', '-r', str(a.dpi), pdf, os.path.join(tmp, 't')], check=True)
    fs = sorted(glob.glob(os.path.join(tmp, 't-*.jpg')), key=lambda f: int(re.findall(r'(\d+)\.jpg$', f)[0]))
    ims = [I.open(f) for f in fs]
    w, h = ims[0].size
    cols = a.cols or (3 if len(ims) <= 9 else 4 if len(ims) <= 24 else 6)
    rows = (len(ims) + cols - 1) // cols
    g = I.new('RGB', (cols * (w + 8) + 8, rows * (h + 26) + 8), (120, 120, 120))
    dr = ImageDraw.Draw(g)
    for i, im in enumerate(ims):
        x = 8 + (i % cols) * (w + 8); y = 8 + (i // cols) * (h + 26)
        g.paste(im, (x, y + 20)); dr.text((x + 2, y + 4), str(i + 1), fill='white')
    out = a.out or os.path.splitext(a.pptx)[0] + '_sheet.jpg'
    g.save(out, quality=85)
    print(os.path.abspath(out), '%d slides' % len(ims))


# ================================================================== slim
def cmd_slim(a):
    tmp = tempfile.mkdtemp(prefix='slim_')
    zipfile.ZipFile(a.pptx).extractall(tmp)
    d = Deck(tmp)
    keep = set(parse_slides(a.keep))
    pres = d.tree('ppt/presentation.xml')
    rels_p = d.path(d.rels_path('ppt/presentation.xml'))
    rt = etree.parse(rels_p)
    rmap = {r.get('Id'): r for r in rt.getroot()}
    lst = pres.getroot().find(P + 'sldIdLst')
    for i, sid in enumerate(list(lst), 1):
        if i not in keep:
            rid = sid.get(R + 'id')
            lst.remove(sid)
            rt.getroot().remove(rmap[rid])
    # drop section lists that reference removed slides
    for sec in pres.getroot().iter('{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst'):
        sec.getparent().remove(sec)
    d.save('ppt/presentation.xml')
    rt.write(rels_p, xml_declaration=True, encoding='UTF-8', standalone=True)
    removed = len(d.prune())
    Deck(tmp).pack(a.out)
    print('kept slides %s; removed %d parts; %s  %.1f MB' % (sorted(keep), removed, a.out, os.path.getsize(a.out) / 1e6))


# ================================================================== brand
def cmd_brand(a):
    tmp = tempfile.mkdtemp(prefix='brand_')
    zipfile.ZipFile(a.pptx).extractall(tmp)
    d = Deck(tmp); slide_size(d); sw, sh = slide_size()
    os.makedirs(a.out, exist_ok=True)
    info = {'source': os.path.basename(a.pptx), 'slide_in': [round(IN(sw), 3), round(IN(sh), 3)], 'masters': []}
    pres_rels = d.rels('ppt/presentation.xml')
    masters = sorted({d.resolve('ppt/presentation.xml', t) for t in pres_rels.values() if 'slideMaster' in t})
    used = Counter()
    for part in slide_order_parts(d):
        used[chain(d, part)[1]] += 1
    for mp in masters:
        t = d.tree(mp); pal = Palette(d, mp)
        m = {'part': mp, 'slides_using': used.get(mp, 0), 'theme': pal.colors, 'pictures': []}
        for el, box, _ in walk(t):
            if el.tag == P + 'pic' and box:
                src = d.image_of(mp, el)
                role = 'background' if box[2] * box[3] >= 0.85 * sw * sh else ('logo' if box[1] < 0.2 * sh else 'decor')
                name = '%s_%s%s' % (os.path.basename(mp)[:-4], role, os.path.splitext(src)[1])
                shutil.copy(src, os.path.join(a.out, name))
                m['pictures'].append({'role': role, 'file': name, 'box_emu': [int(v) for v in box],
                                      'box_in': [round(IN(v), 3) for v in box], 'luma': round(rel_lum(image_luma(src)), 3)})
        info['masters'].append(m)
    # what slides actually do: title slot, text colours, fonts, fills
    titles = Counter(); tcolors = Counter(); fonts = Counter(); fills = Counter()
    for part in slide_order_parts(d):
        t = d.tree(part)
        best = None
        for el, box, depth in walk(t):
            if el.tag != P + 'sp' or not box or not text_of(el).strip():
                continue
            szs = [int(r.get('sz')) / 100 for r in runs(el) if r.get('sz') and r.tag == A + 'rPr']
            if szs and box[1] < 0.25 * sh and (best is None or max(szs) > best[0]):
                best = (max(szs), box)
            for r in runs(el):
                c = run_color(r)
                if c and r.tag == A + 'rPr' and not c.startswith('scheme'):
                    tcolors[c] += 1
        if best:
            titles[(best[0], round(IN(best[1][1]), 2), round(IN(best[1][3]), 2))] += 1
        for el in t.getroot().iter(A + 'latin', A + 'ea'):
            if not el.get('typeface', '').startswith('+'):
                fonts[el.get('typeface')] += 1
        for el in t.getroot().iter(A + 'srgbClr'):
            if el.getparent().getparent().tag in (P + 'spPr', A + 'tcPr'):
                fills[el.get('val').upper()] += 1
    info['title_slot'] = [{'pt': k[0], 'y_in': k[1], 'h_in': k[2], 'slides': v} for k, v in titles.most_common(3)]
    info['text_colors'] = tcolors.most_common(10)
    info['fill_colors'] = fills.most_common(10)
    info['fonts'] = fonts.most_common(10)
    with open(os.path.join(a.out, 'brand-extract.json'), 'w', encoding='utf-8') as f:
        json.dump(info, f, ensure_ascii=False, indent=1)
    print(json.dumps(info, ensure_ascii=False, indent=1)[:4000])


# ================================================================== verify
NUM = re.compile(r'\d+(?:[.,]\d+)*')


def slide_texts(deck):
    out = []
    for part in slide_order_parts(deck):
        t = deck.tree(part)
        txt = ''.join(x.text or '' for x in t.getroot().iter(A + 't'))
        # charts on the slide: series values/categories count as content too
        out.append(txt)
    return out


def cmd_verify(a):
    o = Deck(tempfile.mkdtemp(prefix='vo_')); zipfile.ZipFile(a.orig).extractall(o.root)
    n = Deck(tempfile.mkdtemp(prefix='vn_')); zipfile.ZipFile(a.new).extractall(n.root)
    slide_size(n); sw, sh = slide_size()
    fails, warns, infos = [], [], []
    body_floor, note_floor = SCENARIOS.get(a.scenario, SCENARIOS['default'])

    # ---- 1. content fidelity
    ot, nt = slide_texts(o), slide_texts(n)
    if len(ot) != len(nt):
        (fails if a.level == 'L1' else infos).append('slide count %d -> %d' % (len(ot), len(nt)))
    if a.level == 'L1':
        for i, (x, y) in enumerate(zip(ot, nt), 1):
            cx, cy = Counter(re.sub(r'\s', '', x)), Counter(re.sub(r'\s', '', y))
            miss, extra = cx - cy, cy - cx
            if miss or extra:
                fails.append('slide %d text changed: missing %r extra %r' % (i, ''.join(miss.elements())[:60], ''.join(extra.elements())[:60]))
            nx, ny = Counter(NUM.findall(x)), Counter(NUM.findall(y))
            if nx != ny:
                fails.append('slide %d numbers differ: %s vs %s' % (i, sorted((nx - ny).elements()), sorted((ny - nx).elements())))
    else:
        allx = Counter(NUM.findall(''.join(ot))); ally = Counter(NUM.findall(''.join(nt)))
        if allx - ally:
            warns.append('L2: numbers no longer present anywhere: %s' % sorted((allx - ally).elements())[:20])
        if ally - allx:
            warns.append('L2: numbers that did not exist before: %s' % sorted((ally - allx).elements())[:20])

    # ---- 2. package integrity
    for dirpath, _, files in os.walk(n.root):
        for f in files:
            full = os.path.join(dirpath, f)
            if f.endswith('.xml') or f.endswith('.rels'):
                try:
                    etree.parse(full)
                except Exception as e:
                    fails.append('XML does not parse: %s (%s)' % (os.path.relpath(full, n.root), e))
            if f.endswith('.rels'):
                owner_dir = os.path.dirname(dirpath)
                for r in etree.parse(full).getroot():
                    if r.get('TargetMode') == 'External':
                        continue
                    t = r.get('Target')
                    tgt = os.path.join(n.root, t.lstrip('/')) if t.startswith('/') else os.path.normpath(os.path.join(owner_dir, t))
                    if not os.path.exists(tgt):
                        fails.append('broken relationship %s -> %s' % (os.path.relpath(full, n.root), t))
    ct = etree.parse(os.path.join(n.root, '[Content_Types].xml')).getroot()
    exts = {x.get('Extension').lower() for x in ct.iter('{%s}Default' % NS['ct'])}
    overrides = {x.get('PartName') for x in ct.iter('{%s}Override' % NS['ct'])}
    for dirpath, _, files in os.walk(n.root):
        for f in files:
            rel = '/' + os.path.relpath(os.path.join(dirpath, f), n.root).replace('\\', '/')
            if rel == '/[Content_Types].xml':
                continue
            if rel not in overrides and f.rsplit('.', 1)[-1].lower() not in exts:
                fails.append('no content type for %s' % rel)
    val = glob.glob(os.path.expanduser('~/.claude/skills/**/pptx/scripts/office/validate.py'), recursive=True)
    if val:
        r = subprocess.run([sys.executable, val[0], a.new, '--original', a.orig], capture_output=True, text=True)
        if 'PASSED' not in r.stdout:
            fails.append('pptx validator: ' + short(r.stdout + r.stderr, 400))
        else:
            infos.append('pptx validator passed')

    # ---- 3. per-slide layout checks
    for idx, part in enumerate(slide_order_parts(n), 1):
        t = n.tree(part)
        layout, master = chain(n, part)
        pal = Palette(n, master)
        items = list(walk(t))
        small = []
        for k, (el, box, depth) in enumerate(items):
            if box is None:
                continue
            nm = name_of(el)
            if depth == 0 and el.tag != P + 'pic' and (box[0] < -E(0.05) or box[1] < -E(0.05) or box[0] + box[2] > sw + E(0.05) or box[1] + box[3] > sh + E(0.05)):
                warns.append('slide %d "%s": extends past the slide edge' % (idx, nm))
            if el.tag != P + 'sp' or not text_of(el).strip():
                continue
            # overflow
            ov = estimate_overflow(el, box)
            if ov:
                need, ah, maxw, aw, title_wrap = ov
                bp = body_pr(el)
                auto = bp.find(A + 'spAutoFit') is not None or bp.find(A + 'normAutofit') is not None
                if need > ah * 1.15 + 0.05 and not auto:
                    warns.append('slide %d "%s": text needs ~%.2fin, box has %.2fin (may overflow)' % (idx, nm, need, ah))
                if bp.get('wrap') == 'none' and maxw > aw * 1.12 + 0.1:
                    warns.append('slide %d "%s": unwrapped line ~%.2fin wide in %.2fin box' % (idx, nm, maxw, aw))
                if title_wrap and box[3] < E(1.0):
                    warns.append('slide %d "%s": large text likely wraps to 2 lines (preview font widths differ: check)' % (idx, nm))
            # min size (aggregated per slide below)
            for x in el.iter(A + 'r'):
                tt = x.find(A + 't'); rp = x.find(A + 'rPr')
                if tt is not None and (tt.text or '').strip() and rp is not None and rp.get('sz'):
                    v = int(rp.get('sz')) / 100
                    if v < note_floor:
                        small.append((v, nm, short(tt.text, 10)))
                        break
            # occlusion by later opaque, text-less shapes
            area = box[2] * box[3]
            for el2, box2, _ in items[k + 1:]:
                if box2 is None or el2.tag not in (P + 'sp', P + 'pic') or text_of(el2).strip():
                    continue
                if el2.tag == P + 'sp' and not is_opaque_fill(el2):
                    continue
                ix = max(0, min(box[0] + box[2], box2[0] + box2[2]) - max(box[0], box2[0]))
                iy = max(0, min(box[1] + box[3], box2[1] + box2[3]) - max(box[1], box2[1]))
                if area and ix * iy / area > 0.3:
                    fails.append('slide %d "%s" ("%s") is covered by later shape "%s"' % (idx, nm, short(text_of(el), 12), name_of(el2)))
                    break
            # contrast
            col = None
            for run in el.iter(A + 'r'):                     # first run with visible text decides
                tt = run.find(A + 't'); r = run.find(A + 'rPr')
                if tt is None or not (tt.text or '').strip() or r is None:
                    continue
                sf = r.find(A + 'solidFill')
                if sf is not None and len(sf):
                    col = pal.resolve(sf[0])
                break
            if col is None:
                for r in el.iter(A + 'defRPr'):
                    sf = r.find(A + 'solidFill')
                    if sf is not None and len(sf):
                        col = pal.resolve(sf[0]); break
            if col is None or col[0] is None:
                continue
            cx, cy = box[0] + box[2] / 2, box[1] + box[3] / 2
            frac = (max(0, box[0] / sw), max(0, box[1] / sh), min(1, (box[0] + box[2]) / sw), min(1, (box[1] + box[3]) / sh))
            bg, src = page_background(n, part, pal, frac)
            layers = items[:k] + [(el, box, depth)]          # the text box's own fill counts too
            for el2, box2, _ in layers:
                if box2 is None or not (box2[0] <= cx <= box2[0] + box2[2] and box2[1] <= cy <= box2[1] + box2[3]):
                    continue
                if el2.tag == P + 'pic':
                    try:
                        fx = ((box[0] - box2[0]) / box2[2], (box[1] - box2[1]) / box2[3], (box[0] + box[2] - box2[0]) / box2[2], (box[1] + box[3] - box2[1]) / box2[3])
                        fx = tuple(max(0, min(1, v)) for v in fx)
                        rgb, cover = image_luma(n.image_of(part, el2), fx, coverage=True)
                        if cover >= 0.6:                       # mostly-transparent icons are not a background
                            bg = blend(rgb, bg, cover); src = 'picture'
                    except Exception:
                        pass
                elif el2.tag == P + 'sp':
                    pg = el2.find('.//' + A + 'prstGeom')
                    if pg is not None and pg.get('prst') in ('donut', 'blockArc', 'arc', 'frame', 'ellipse') and el2 is not el:
                        if pg.get('prst') != 'ellipse' or box2[2] * box2[3] < box[2] * box[3] * 1.5:
                            continue                           # hollow rings / small dots are not a text background
                    f = fill_of(el2, pal)
                    if f and f[0] is not None:
                        bg = blend(f[0], bg, f[1]); src = 'shape'
            fg = blend(col[0], bg, col[1])
            cr = contrast(fg, bg)
            rps = [r for r in el.iter(A + 'rPr') if r.get('sz')]
            sz = max([int(r.get('sz')) / 100 for r in rps] or [18])
            bold = any(r.get('b') == '1' for r in rps)
            # WCAG: 4.5 normal, 3.0 large (>=18pt or bold >=14pt); display numbers/titles (>=24pt) 2.5
            need = 2.5 if sz >= 24 else 3.0 if (sz >= 18 or (bold and sz >= 14)) else 4.5
            if cr < need:
                (fails if cr < 1.5 else warns).append('slide %d "%s" ("%s"): contrast %.1f:1 on %s background (need %.1f)' % (idx, nm, short(text_of(el), 12), cr, src, need))
        if small:
            small.sort()
            warns.append('slide %d: %d text box(es) below the %gpt floor for this scenario (smallest %gpt "%s", e.g. %s)'
                         % (idx, len(small), note_floor, small[0][0], small[0][2], ', '.join('"%s"' % x[1] for x in small[:4])))
        # fonts
        for f in t.getroot().iter(A + 'latin', A + 'ea'):
            tf = f.get('typeface', '')
            if tf and not tf.startswith('+') and tf not in WIN_SAFE:
                warns.append('slide %d uses font "%s" — not on stock Windows/WPS; replace (e.g. 微软雅黑)' % (idx, tf))
                break

    def dedupe(xs):
        seen, out = set(), []
        for x in xs:
            if x not in seen:
                seen.add(x); out.append(x)
        return out
    fails, warns = dedupe(fails), dedupe(warns)
    for x in fails:
        print('FAIL ', x)
    for x in warns:
        print('WARN ', x)
    for x in infos:
        print('INFO ', x)
    print('\n%s — %d fail, %d warn  (level %s, scenario %s: body >= %gpt, notes >= %gpt)'
          % ('FAILED' if fails else 'PASSED', len(fails), len(warns), a.level, a.scenario, body_floor, note_floor))
    sys.exit(1 if fails else 0)


# ================================================================== main
def main():
    ap = argparse.ArgumentParser(prog='deck', description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='cmd', required=True)
    sub.add_parser('doctor')
    p = sub.add_parser('inspect'); p.add_argument('pptx'); p.add_argument('--slides'); p.add_argument('--max-text', type=int, default=40)
    p.add_argument('--max-shapes', action='store_true', help='hide connectors inside groups')
    p = sub.add_parser('render'); p.add_argument('pptx'); p.add_argument('--slides'); p.add_argument('--dpi', type=int, default=110); p.add_argument('--out')
    p = sub.add_parser('sheet'); p.add_argument('pptx'); p.add_argument('--out'); p.add_argument('--dpi', type=int, default=40); p.add_argument('--cols', type=int)
    p = sub.add_parser('slim'); p.add_argument('pptx'); p.add_argument('--keep', required=True); p.add_argument('--out', required=True)
    p = sub.add_parser('brand'); p.add_argument('pptx'); p.add_argument('--out', required=True)
    p = sub.add_parser('verify'); p.add_argument('orig'); p.add_argument('new')
    p.add_argument('--level', default='L1', choices=['L1', 'L2']); p.add_argument('--scenario', default='default', choices=list(SCENARIOS))
    a = ap.parse_args()
    {'doctor': cmd_doctor, 'inspect': cmd_inspect, 'render': cmd_render, 'sheet': cmd_sheet,
     'slim': cmd_slim, 'brand': cmd_brand, 'verify': cmd_verify}[a.cmd](a)


if __name__ == '__main__':
    main()
