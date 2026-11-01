#!/usr/bin/env python3
"""compose — build a deck from a story file (story.yaml) on a brand template.

    python compose.py story.yaml --out new.pptx [--only 3,7]

Design rule: the story decides WHAT each slide says and HOW it is arranged (rows / cells /
blocks); this engine decides the mechanics so they are always right:
  * one grid, one spacing scale, one type scale, deck-wide title/subtitle sizes
  * text is measured and broken into lines HERE (balanced, kinsoku-aware, never inside
    a number+unit or a Latin word); the renderer never re-wraps
  * if something does not fit at the role's minimum size the build FAILS with a message —
    it never ships overflow
  * informational images (charts, screenshots, documents, logos) are never cropped
"""
import os, re, io, sys, json, math, copy, shutil, zipfile, tempfile, unicodedata, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import yaml
from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.util import Emu
from deckkit import (Deck, swap_master_art, fill_xml, line_xml, shadow_xml, A, P, R, NS, E, IN, run_color,
                     contrast, hex_rgb)

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)


class LayoutError(Exception):
    pass


# ====================================================================== text measurement
class Measure:
    """Width of text in points. Uses the real 微软雅黑 when it is installed (fonts/ or system),
    otherwise CJK = 1 em and Latin measured with an Arial-metric font plus a safety factor."""

    def __init__(self):
        self.real = None
        cands = [os.path.join(SKILL, 'fonts', 'msyh.ttc'), os.path.expanduser('~/.fonts/msyh.ttc'),
                 '/usr/share/fonts/truetype/msyh.ttc', 'C:/Windows/Fonts/msyh.ttc']
        for c in cands:
            if os.path.exists(c):
                try:
                    self.real = (ImageFont.truetype(c, 200), ImageFont.truetype(c.replace('msyh.ttc', 'msyhbd.ttc'), 200)
                                 if os.path.exists(c.replace('msyh.ttc', 'msyhbd.ttc')) else ImageFont.truetype(c, 200))
                    break
                except Exception:
                    self.real = None
        lat = None
        for c in ('/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
                  '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'):
            if os.path.exists(c):
                lat = ImageFont.truetype(c, 200); break
        self.lat = lat
        self.cache = {}

    @staticmethod
    def wide(ch):
        return unicodedata.east_asian_width(ch) in ('W', 'F')

    def char(self, ch, pt, bold):
        key = (ch, bold)
        if key not in self.cache:
            if self.real:
                f = self.real[1 if bold else 0]
                w = f.getlength(ch) / 200
            elif self.wide(ch):
                w = 1.0
            elif self.lat:
                w = self.lat.getlength(ch) / 200 * 1.08 * (1.05 if bold else 1.0)
            else:
                w = 0.6
            self.cache[key] = w
        return self.cache[key] * pt

    def width(self, s, pt, bold=False):
        return sum(self.char(c, pt, bold) for c in s)


MEAS = Measure()
LINE_EM = 1.32          # 微软雅黑 single-spacing line height in em

# ====================================================================== rich text
CLOSE = set('，。、；：？！）》」』】〕”’%％,.;:?!)]}…·')
OPEN = set('（《「『【〔“‘([{')
UNIT = set('万亿个家分秒天倍名余项款种年月日号例次份台岁位张条亿元%％+＋')


_CJK = r'\u3000-\u303f\u3400-\u9fff\uff00-\uffef“”‘’…—'


def normalize(s):
    """Typography normaliser (CJK house rules), applied to every text:
    no ASCII space next to Hanzi or full-width punctuation (renderers add CJK/Latin spacing
    themselves, so a typed space shows up doubled), no runs of spaces, '-' kept tight."""
    s = re.sub(r' {2,}', ' ', str(s))
    s = re.sub(r'(?<=[\u3400-\u9fff]) (?=[\u3400-\u9fff])', '\u3000', s)   # a space between two Chinese phrases is meant: make it full-width
    s = re.sub(r'(?<=[%s]) +(?=(\*\*)?[A-Za-z0-9%s])' % (_CJK, _CJK), '', s)
    s = re.sub(r'(?<=[A-Za-z0-9%%+)\]]) +(?=(\*\*)?[%s])' % _CJK, '', s)
    s = re.sub(r'(?<=\*\*) +(?=[%s])|(?<=[%s]) +(?=\*\*)' % (_CJK, _CJK), '', s)
    s = re.sub(r' *([≤≥<>]) *(?=\d)', r'\1', s)
    s = re.sub(r'([\u3400-\u9fff]|\*\*) +\+', r'\1+', s)
    s = re.sub(r'\+ +([\u3400-\u9fff]|\*\*)', r'+\1', s)
    # a lone dash after a question/clause reads as 「一」: make it a proper 破折号. A dash joining two
    # names (中国—东盟) is a connector and stays.
    s = re.sub(r'(?<=[？！。，、：；”）])\s*[—–]\s*(?!—)', '——', s)
    s = re.sub(r'(?<=[\u3400-\u9fff]) +[—–] +(?=[\u3400-\u9fff“《（])', '——', s)
    return s


SEPARATOR = re.compile(r'(?<=[\u3400-\u9fff）)])\s*[·•／|｜]\s*(?=[\u3400-\u9fff（(A-Za-z0-9])|　·　')


def smells(story):
    """wording devices that read machine-written — the build refuses them (voice principle)."""
    out = []

    def walk(v, n):
        if isinstance(v, str):
            m = SEPARATOR.search(v)
            if m:
                out.append('slide %d: invented separator "%s" in "%s" — write it as a sentence, a line break, 、 or +' % (n, m.group(0).strip(), v[:30]))
        elif isinstance(v, dict):
            for k, x in v.items():
                if k not in ('src', 'photo', 'items') or not isinstance(x, str):
                    walk(x, n)
        elif isinstance(v, list):
            for x in v:
                walk(x, n)
    for i, sl in enumerate(story['slides'], 1):
        walk(sl, i)
    return out


def parse_rich(s):
    """'普通**强调**' -> [(char, emph)] ; '\n' kept as hard break."""
    s = normalize(s)
    out = []
    emph = False
    i = 0
    while i < len(s):
        if s.startswith('**', i):
            emph = not emph; i += 2; continue
        out.append((s[i], emph)); i += 1
    return out


def tokens(chars):
    """Group chars into unbreakable tokens: Latin words / numbers(+units) / single CJK chars;
    closing punctuation sticks to the previous token, opening punctuation to the next."""
    toks, cur = [], []

    def flush():
        if cur:
            toks.append(list(cur)); cur.clear()

    i = 0
    n = len(chars)
    while i < n:
        c, e = chars[i]
        if c == '\n':
            flush(); toks.append([('\n', e)]); i += 1; continue
        if re.match(r'[A-Za-z0-9.\-_/+#&]', c):
            j = i
            while j < n and re.match(r'[A-Za-z0-9.\-_/+#&:%％·]', chars[j][0]):
                j += 1
            # number followed by a unit char -> glue (708分, 1000万+, 10余)
            if re.match(r'\d', chars[j - 1][0]):
                while j < n and chars[j][0] in UNIT:
                    j += 1
            flush(); cur.extend(chars[i:j]); flush(); i = j; continue
        if c == ' ':
            flush(); toks.append([(c, e)]); i += 1; continue
        flush(); cur.append((c, e)); flush(); i += 1
    flush()
    # kinsoku: attach closing punctuation to previous, opening to next
    res = []
    for t in toks:
        if res and t[0][0] in CLOSE and res[-1][0][0] != '\n':
            res[-1].extend(t)
        else:
            res.append(t)
    res2 = []
    carry = None
    for t in res:
        if carry:
            t = carry + t; carry = None
        if len(t) == 1 and t[0][0] in OPEN:
            carry = t; continue
        res2.append(t)
    if carry:
        res2.append(carry)
    return res2


def tok_w(t, pt, bold, emph_bold=True):
    return sum(MEAS.char(c, pt, bold or (e and emph_bold)) for c, e in t)


# ---------------------------------------------------------------- word segmentation
_JIEBA = None


def _seg():
    """jieba if available (pip install jieba), with the skill's word list; else None (char-level)."""
    global _JIEBA
    if _JIEBA is None:
        try:
            import logging, warnings
            warnings.filterwarnings('ignore', category=SyntaxWarning)
            import jieba
            jieba.setLogLevel(logging.ERROR)
            wf = os.path.join(SKILL, 'design', 'words.txt')
            if os.path.exists(wf):
                for w in open(wf, encoding='utf-8'):
                    w = w.strip()
                    if w and not w.startswith('#'):
                        jieba.add_word(w, freq=200000)
            _JIEBA = jieba
        except Exception:
            _JIEBA = False
    return _JIEBA or None


def add_words(words):
    j = _seg()
    if j:
        for w in words or []:
            j.add_word(str(w), freq=200000)


SEP_AFTER = set('　 ，。、；：！？）》」』】”,;:!?)→')
SEP_BEFORE = set('（《「『【“(→')


def merge_words(toks):
    """Glue char tokens that sit inside one word, so a line never breaks inside a word."""
    j = _seg()
    if not j or len(toks) < 2:
        return toks
    text = ''.join(c for t in toks for c, _ in t)
    inside = set()
    pos = 0
    for w in j.cut(text, HMM=False):
        for k in range(1, len(w)):
            inside.add(pos + k)
        pos += len(w)
    out, off = [], 0
    for t in toks:
        if out and (off in inside or t[0][0] in '的地得了着们') and t[0][0] not in ' 　':
            out[-1] = out[-1] + t
        else:
            out.append(list(t))
        off += len(t)
    return out


# Costs are in units of squared line slack. An extra line costs LINE_COST, so the breaker
# accepts one more line only to avoid an ugly break (label|number, a line starting with '-').
LINE_COST = 0.45
BAD = 1.6


def _brk_cost(toks, i):
    """cost of breaking after token i (0 = natural phrase boundary)."""
    a = toks[i][-1][0]
    b = toks[i + 1][0][0] if i + 1 < len(toks) else ''
    # look through a plain space to the real neighbours ("压缩率 62.4%" is still a pair)
    if a == ' ' or b == ' ':
        k = i
        while k >= 0 and toks[k][-1][0] == ' ':
            k -= 1
        m = i + 1
        while m < len(toks) and toks[m][0][0] == ' ':
            m += 1
        pa = toks[k][-1][0] if k >= 0 else ''
        nb = toks[m][0][0] if m < len(toks) else ''
        if re.match(r'[0-9]', nb) and pa and not re.match(r'[A-Za-z0-9%+\s]', pa) and pa not in SEP_AFTER:
            return BAD
        return 0.0
    if b in '-–—~/·' and a != '→':
        return BAD
    if b in '（(' and re.match(r'[\u3400-\u9fffA-Za-z0-9]', a or ''):
        return 0.9           # a parenthesis glued to the word it explains           # never start a line with a joiner
    if a in SEP_AFTER or b in SEP_BEFORE or b == ' ' or a in '-–—':
        return 0.0
    if re.match(r'[0-9]', b) and not re.match(r'[A-Za-z0-9%]', a):
        return BAD           # label → number ("压缩率 62.4%"): keep the pair together
    if re.match(r'[A-Za-z]', a) and not re.match(r'[A-Za-z0-9]', b):
        return BAD           # Latin prefix glued to a CJK word: "MR压缩率", "AI质控", "CT平扫"
    if re.match(r'[A-Za-z0-9%]', a) or re.match(r'[A-Za-z0-9]', b):
        return 0.12          # between a Latin/number token and CJK: fine, slightly worse
    return 0.3               # between two words inside a phrase


def wrap(chars, width_pt, pt, bold=False, balance=True):
    """-> list of lines (each a list of (char, emph)). Hard breaks respected.
    Words (jieba) and number+unit / Latin tokens are never split; phrase boundaries
    (full-width space, comma, 、, brackets) are preferred; among layouts with the fewest
    lines the most even one wins, so there are no one-character orphans.
    Raises LayoutError if a single token is wider than the width."""
    paras, cur = [], []
    for t in tokens(chars):
        if t[0][0] == '\n':
            paras.append(cur); cur = []
        else:
            cur.append(t)
    paras.append(cur)
    lines = []
    for toks in paras:
        if not toks:
            lines.append([]); continue
        toks = merge_words(toks)
        ws = [tok_w(t, pt, bold) for t in toks]
        n = len(toks)
        # a word wider than the line (long compound): split it back into chars
        if max(ws) > width_pt + 0.5:
            fixed = []
            for t, w_ in zip(toks, ws):
                if w_ > width_pt + 0.5 and len(t) > 1 and all(not re.match(r'[A-Za-z0-9]', c) for c, _ in t):
                    fixed.extend([[ch] for ch in t])
                else:
                    fixed.append(t)
            toks = fixed
            ws = [tok_w(t, pt, bold) for t in toks]
            n = len(toks)
        big = max(ws)
        if big > width_pt + 0.5:
            k = ws.index(big)
            raise LayoutError('token "%s" (%.0fpt) wider than %.0fpt' % (''.join(c for c, _ in toks[k]), big, width_pt))

        def lw(i, j):          # width of toks[i:j] without edge spaces
            while i < j and toks[i][0][0] in ' 　':
                i += 1
            while j > i and toks[j - 1][0][0] in ' 　':
                j -= 1
            return sum(ws[i:j])

        if not balance:
            # greedy, but still word-safe
            res, i = [], 0
            while i < n:
                j = i + 1
                while j < n and lw(i, j + 1) <= width_pt + 0.01:
                    j += 1
                res.append((i, j)); i = j
        else:
            INF = float('inf')
            best = [(INF, None)] * (n + 1)
            best[0] = (0.0, None)
            for j in range(1, n + 1):
                for i in range(j - 1, -1, -1):
                    w_ = lw(i, j)
                    if w_ > width_pt + 0.01:
                        break
                    if best[i][0] == INF:
                        continue
                    slack = (width_pt - w_) / width_pt
                    c = best[i][0] + LINE_COST + slack * slack + (_brk_cost(toks, j - 1) if j < n else 0.0)
                    if c < best[j][0]:
                        best[j] = (c, i)
            res, j = [], n
            while j > 0:
                i = best[j][1]
                res.append((i, j)); j = i
            res.reverse()
        for i, j in res:
            flat = [c for t in toks[i:j] for c in t]
            while flat and flat[-1][0] in ' 　':
                flat.pop()
            while flat and flat[0][0] in ' 　':
                flat.pop(0)
            lines.append(flat)
    return lines


def _layout(toks, ws, W, lw, Wmax):
    """phrase-aware optimal breaking at measure W (all lines <= W)."""
    n = len(toks)
    INF = float('inf')
    best = [(INF, None)] * (n + 1)
    best[0] = (0.0, None)
    for j in range(1, n + 1):
        for i in range(j - 1, -1, -1):
            w_ = lw(i, j)
            if w_ > W + 0.01:
                break
            if best[i][0] == INF:
                continue
            slack = (W - w_) / W
            c = best[i][0] + LINE_COST + slack * slack + (_brk_cost(toks, j - 1) if j < n else 0.0)
            if c < best[j][0]:
                best[j] = (c, i)
    res, j = [], n
    while j > 0:
        i = best[j][1]
        res.append((i, j)); j = i
    res.reverse()
    return res


def _count(toks, ws, W, lw):
    n, i, c = len(toks), 0, 0
    while i < n:
        j = i + 1
        if lw(i, j) > W + 0.01:
            return 10 ** 6
        while j < n and lw(i, j + 1) <= W + 0.01:
            j += 1
        c += 1; i = j
    return c


def line_w(line, pt, bold=False):
    return sum(MEAS.char(c, pt, bold or e) for c, e in line)


# ====================================================================== xml writers
class Ctx:
    def __init__(self, sysd, brand, theme, scenario, prs, src_prs, story_dir, brand_dir):
        self.sys, self.brand, self.theme, self.scn = sysd, brand, theme, scenario
        self.prs, self.src, self.dir, self.bdir = prs, src_prs, story_dir, brand_dir
        self.SW, self.SH = prs.slide_width, prs.slide_height
        self.errors, self.warnings, self.todo = [], [], []
        self.title_pt = None
        self.subtitle_pt = None
        self.panel = 'none'

    def color(self, key):
        T = self.brand[self.theme]
        extra = {'white': 'FFFFFF', 'marker': T.get('marker', '4A8BE0' if self.theme == 'light' else '5B8FD6'),
                 'primary': T['primary'], 'bright': T.get('bright', T['primary'])}
        if key in extra:
            return extra[key]
        if key in T and isinstance(T[key], str):
            return T[key]
        if re.fullmatch(r'[0-9A-Fa-f]{6}', key):
            return key.upper()
        return T['text']

    def role(self, name):
        r = dict(self.sys['type'][name])
        floor = {'hall': 20, 'briefing': 16, 'keynote': 16, 'default': 14}.get(self.scn, 14)
        r['floor'] = floor
        return r


def new_id(tree_root):
    ids = [int(c.get('id')) for c in tree_root.iter('{%s}cNvPr' % NS['p']) if c.get('id', '').isdigit()]
    return max(ids + [1]) + 1


def xml(fragment):
    return etree.fromstring('<root xmlns:a="%s" xmlns:p="%s" xmlns:r="%s">%s</root>' % (NS['a'], NS['p'], NS['r'], fragment))[0]


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def add(slide, el):
    slide.shapes._spTree.append(el)
    return el


def rect(ctx, slide, x, y, w, h, fill=None, line=None, radius=None, shadow=None, name='shape', geom=None, adj=None):
    geom = geom or ('roundRect' if radius else 'rect')
    av = ''
    if geom == 'roundRect' and radius:
        av = '<a:gd name="adj" fmla="val %d"/>' % min(50000, int(E(radius) / max(1, min(w, h)) * 100000))
    if adj:
        av = ''.join('<a:gd name="%s" fmla="val %d"/>' % (k, v) for k, v in adj)
    el = xml(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>%s%s%s</p:spPr>'
              '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p></p:txBody></p:sp>')
             % (new_id(slide.shapes._spTree), esc(name), int(x), int(y), int(w), int(h), geom, av, fill_xml(fill), line_xml(line), shadow_xml(shadow)))
    return add(slide, el)


def textbox(ctx, slide, x, y, w, h, lines, pt, color, emph_color, bold=False, align='l', anchor='t', line=1.3,
            name='text', emph_pt=None, font='微软雅黑'):
    """lines: list of [(char, emph)] — each becomes a line joined with <a:br/>; never re-wrapped."""
    def runs_of(ln):
        segs = []
        for c, e in ln:
            if segs and segs[-1][1] == e:
                segs[-1][0] += c
            else:
                segs.append([c, e])
        out = ''
        for t, e in segs:
            sz = int(round((emph_pt if (e and emph_pt) else pt) * 100))
            col = emph_color if e else color
            b = 1 if (bold or e) else 0
            sp = ' xml:space="preserve"' if t != t.strip() else ''
            out += ('<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d" b="%d" dirty="0"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
                    '<a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/></a:rPr><a:t%s>%s</a:t></a:r>') % (sz, b, col, font, font, font, sp, esc(t))
        return out
    body = '<a:br><a:rPr lang="zh-CN" sz="%d"/></a:br>' % int(pt * 100)
    para = body.join(runs_of(ln) for ln in lines) if lines else ''
    el = xml(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
              '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="%s"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
              '<a:p><a:pPr algn="%s">%s<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buNone/></a:pPr>%s'
              '<a:endParaRPr lang="zh-CN" altLang="en-US" sz="%d"/></a:p></p:txBody></p:sp>')
             % (new_id(slide.shapes._spTree), esc(name), int(x), int(y), int(w), int(h), anchor, align,
                spc(pt, line), para, int(pt * 100)))
    return add(slide, el)


def lh(pt, line):
    """pitch of one line in inches; written as an absolute spacing so every renderer agrees."""
    return pt * LINE_EM * line / 72


def spc(pt, line):
    return '<a:lnSpc><a:spcPts val="%d"/></a:lnSpc>' % int(round(pt * LINE_EM * line * 100))


# ====================================================================== text fitting
def fit_text(ctx, text, role, w_in, h_in=None, align='l', where='', max_lines=None, balance=True, size=None):
    """Choose the largest size (role.pt -> role.min) at which text fits w (and h). Returns (pt, lines, height_in)."""
    r = ctx.role(role)
    chars = parse_rich(str(text))
    sizes = [size] if size else list(range(int(r['pt']), int(r['min']) - 1, -1))
    last = None
    for pt in sizes:
        try:
            lines = wrap(chars, w_in * 72, pt, bold=r['bold'], balance=balance)
        except LayoutError as e:
            last = str(e); continue
        hh = len(lines) * lh(pt, r['line'])
        if max_lines and len(lines) > max_lines:
            last = '%d lines > %d' % (len(lines), max_lines); continue
        if h_in is not None and hh > h_in + 0.02:
            last = 'needs %.2fin, has %.2fin' % (hh, h_in); continue
        if pt < r['floor'] and role not in ('note', 'label', 'table', 'caption'):
            ctx.warnings.append('%s: %s at %gpt is below the %gpt floor' % (where, role, pt, r['floor']))
        return pt, lines, hh
    raise LayoutError('%s: "%s" does not fit as %s in %.2fin x %s (%s)' % (where, str(text)[:24], role, w_in, ('%.2fin' % h_in) if h_in else 'auto', last))


def draw_text(ctx, slide, x, y, w, text, role, align='l', h=None, anchor='t', where='', color=None, emph=None, max_lines=None,
              balance=True, size=None, name='text', bold=None, emph_pt=None):
    r = ctx.role(role)
    pt, lines, hh = fit_text(ctx, text, role, w, h, align, where, max_lines, balance, size)
    col = ctx.color(color or r['color'])
    ecol = ctx.color(emph or ('primary' if ctx.theme == 'light' and col not in ('FFFFFF',) else col))
    box_h = h if h is not None else hh
    textbox(ctx, slide, E(x), E(y), E(w), E(box_h), lines, pt, col, ecol, bold=r['bold'] if bold is None else bold,
            align={'l': 'l', 'c': 'ctr', 'r': 'r'}[align], anchor=anchor, line=r['line'], name=name, emph_pt=emph_pt)
    return pt, hh


# ====================================================================== ornaments: icons, badges, discs, arrows
_ICONS = None


def icon_paths(name):
    global _ICONS
    if _ICONS is None:
        _ICONS = json.load(open(os.path.join(SKILL, 'design', 'icons.json'), encoding='utf-8'))
    if name not in _ICONS['icons']:
        import difflib
        near = difflib.get_close_matches(name, _ICONS['icons'].keys(), n=5, cutoff=0.5)
        tag = [k for k, v in _ICONS['tags'].items() if name in v][:5]
        raise LayoutError('icon "%s" not found (Lucide names); close: %s %s' % (name, ', '.join(near), ('/ tagged: ' + ', '.join(tag)) if tag else ''))
    return _ICONS['icons'][name]


def draw_icon(ctx, slide, name, x, y, size, color, weight=2.0, alpha=None):
    """native vector line icon (Lucide, 24-unit box) at (x, y) inches, size inches."""
    if ctx.brand.get('house_style', {}).get('icon_policy') == 'strict':
        ctx.warnings.append('icon "%s" — house style: keep it only if it matches its text exactly, is drawn finely, and is quieter than the text; otherwise delete it' % name)
    U = 1000
    paths = ''
    for sub in icon_paths(name):
        cmds = ''
        for op, args in re.findall(r'([MLCZ])([^MLCZ]*)', sub):
            v = [float(t) for t in args.split()]
            pts = ''.join('<a:pt x="%d" y="%d"/>' % (int(v[i] * U), int(v[i + 1] * U)) for i in range(0, len(v), 2))
            cmds += {'M': '<a:moveTo>%s</a:moveTo>', 'L': '<a:lnTo>%s</a:lnTo>', 'C': '<a:cubicBezTo>%s</a:cubicBezTo>', 'Z': '<a:close/>%s'}[op] % pts
        paths += '<a:path w="%d" h="%d" fill="none">%s</a:path>' % (24 * U, 24 * U, cmds)
    lw = int(E(size * weight / 24))
    col = '<a:srgbClr val="%s">%s</a:srgbClr>' % (color, '<a:alpha val="%d"/>' % (alpha * 1000) if alpha is not None else '')
    el = xml(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="icon-%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
              '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>%s</a:pathLst></a:custGeom><a:noFill/>'
              '<a:ln w="%d" cap="rnd"><a:solidFill>%s</a:solidFill><a:round/></a:ln></p:spPr>'
              '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>')
             % (new_id(slide.shapes._spTree), esc(name), E(x), E(y), E(size), E(size), paths, lw, col))
    return add(slide, el)


def radial(stops):
    """radial gradient fill xml: stops [(pos, color, alpha)]"""
    gs = ''.join('<a:gs pos="%d"><a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:gs>' % (p * 1000, c, a * 1000) for p, c, a in stops)
    return '<a:gradFill rotWithShape="1"><a:gsLst>%s</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>' % gs


def shape_xml(ctx, slide, x, y, w, h, geom, fill_x, line_x='<a:ln><a:noFill/></a:ln>', effect='', name='shape', adj=''):
    el = xml(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
              '<a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>%s%s%s</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>')
             % (new_id(slide.shapes._spTree), esc(name), E(x), E(y), E(w), E(h), geom, adj, fill_x, line_x, effect))
    return add(slide, el)


def badge(ctx, slide, cx, cy, d, icon, tone='solid', rings=True):
    """the iFlytek icon badge: gradient sphere, white rim, white line icon, faint halo rings."""
    P_ = ctx.color('primary')
    if rings:
        for k, al in ((1.55, 18), (1.28, 30)):
            rect(ctx, slide, E(cx - d * k / 2), E(cy - d * k / 2), E(d * k), E(d * k), line=('6FC3F7', 0.75, al), geom='ellipse', name='badge-halo')
    if tone == 'solid':
        fill = fill_xml(('grad', 45, [(0, '9BE0FF', None), (55, '35A6F5', None), (100, P_, None)]))
        ic = 'FFFFFF'
    else:
        fill = fill_xml(('grad', 90, [(0, 'FFFFFF', None), (100, 'D8ECFF', None)]))
        ic = P_
    shape_xml(ctx, slide, cx - d / 2, cy - d / 2, d, d, 'ellipse', fill,
              '<a:ln w="%d"><a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="85000"/></a:srgbClr></a:solidFill></a:ln>' % int(1.5 * 12700),
              shadow_xml({'blur': 18, 'dist': 4, 'dir': 90, 'color': '1E7BE0', 'alpha': 28}), name='badge')
    if icon:
        s_ = d * 0.5
        draw_icon(ctx, slide, icon, cx - s_ / 2, cy - s_ / 2, s_, ic, weight=1.8)


def disc(ctx, slide, cx, cy, w):
    """the pedestal ("圆盘托举"): a flat glass disc with a cyan rim and a faint echo ring below.
    cy = centre of the top ellipse."""
    h = w * 0.18
    rect(ctx, slide, E(cx - w * 0.47), E(cy - h / 2 + h * 0.42), E(w * 0.94), E(h), line=('5FC4F5', 0.75, 40), geom='ellipse', name='disc-echo')
    shape_xml(ctx, slide, cx - w / 2, cy - h / 2, w, h, 'ellipse',
              fill_xml(('grad', 90, [(0, 'FFFFFF', 88), (100, 'BFE5FF', 45)])),
              '<a:ln w="%d"><a:solidFill><a:srgbClr val="4DBDF5"><a:alpha val="85000"/></a:srgbClr></a:solidFill></a:ln>' % int(1.25 * 12700),
              shadow_xml({'blur': 14, 'dist': 3, 'dir': 90, 'color': '2A8BE8', 'alpha': 18}), name='disc')
    rect(ctx, slide, E(cx - w * 0.39), E(cy - h * 0.39), E(w * 0.78), E(h * 0.78), line=('FFFFFF', 1.0, 90), geom='ellipse', name='disc-inner')
    return h


def trend_arrow(ctx, slide, x, y, w, h, up=True):
    """gradient trend arrow (light at the tail, brand blue at the head) — template style."""
    P_ = ctx.color('primary')
    stops = [(0, P_, 95), (100, '9FDBFF', 15)] if up else [(0, '9FDBFF', 15), (100, P_, 95)]
    shape_xml(ctx, slide, x, y, w, h, 'upArrow' if up else 'downArrow', fill_xml(('grad', 90, stops)),
              name='trend', adj='<a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 60000"/>')


# ====================================================================== sources (images, original shapes)
def resolve_image(ctx, src):
    """'brand:cover-light-mountain' | 's9:图片 10' | path  -> (bytes, (w,h))"""
    if src.startswith('brand:'):
        nm = src[6:]
        for ext in ('.jpg', '.png', '.jpeg'):
            p = os.path.join(ctx.bdir, 'assets', nm + ext)
            if os.path.exists(p):
                b = open(p, 'rb').read(); break
        else:
            raise LayoutError('brand asset %s not found' % nm)
    elif re.match(r's\d+:', src):
        n, nm = src.split(':', 1)
        sl = ctx.src.slides[int(n[1:]) - 1]
        hit = [sh for sh in iter_shapes(sl.shapes) if sh.name == nm and sh.shape_type == 13]
        if not hit:
            raise LayoutError('picture %s not found on source slide %s' % (nm, n))
        b = hit[0].image.blob
    else:
        b = open(os.path.join(ctx.dir, src), 'rb').read()
    im = Image.open(io.BytesIO(b))
    return b, im.size


def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from iter_shapes(sh.shapes)


def add_picture(ctx, slide, blob, x, y, w, h, crop=None, radius=None, line=None, shadow=None, name='picture'):
    pic = slide.shapes.add_picture(io.BytesIO(blob), Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    pic.name = name
    if crop:
        pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom = crop
    spPr = pic._element.find('{%s}spPr' % NS['p'])
    if radius:
        g = spPr.find(A + 'prstGeom'); g.set('prst', 'roundRect')
        av = g.find(A + 'avLst')
        for c in list(av):
            av.remove(c)
        etree.SubElement(av, A + 'gd', name='adj', fmla='val %d' % min(50000, int(E(radius) / max(1, min(w, h)) * 100000)))
    if line:
        spPr.append(xml(line_xml(line)))
    if shadow:
        spPr.append(xml(shadow_xml(shadow)))
    return pic


def copy_shapes(ctx, slide, src_slide_no, names, region, recolor=None, scale_text=True):
    """Clone original shapes (by name, top level) into region (x,y,w,h EMU), keeping proportions;
    images are re-embedded. Returns the group element."""
    sl = ctx.src.slides[src_slide_no - 1]
    els = []
    for sh in sl.shapes:
        if sh.name in names:
            els.append(sh)
    missing = set(names) - {s.name for s in els}
    if missing:
        raise LayoutError('shapes %s not found on source slide %d' % (sorted(missing), src_slide_no))
    x0 = min(s.left for s in els); y0 = min(s.top for s in els)
    x1 = max(s.left + s.width for s in els); y1 = max(s.top + s.height for s in els)
    bw, bh = x1 - x0, y1 - y0
    rx, ry, rw, rh = region
    sc = min(rw / bw, rh / bh, 1.0)
    gw, gh = int(bw * sc), int(bh * sc)
    gx, gy = int(rx + (rw - gw) / 2), int(ry)
    grp = xml(('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="%d" name="kept"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
               '<p:grpSpPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/><a:chOff x="%d" y="%d"/><a:chExt cx="%d" cy="%d"/></a:xfrm></p:grpSpPr></p:grpSp>')
              % (new_id(slide.shapes._spTree), gx, gy, gw, gh, x0, y0, bw, bh))
    src_part = sl.part
    for s in els:
        el = clone_el(ctx, src_part, slide, s._element, s.name)
        if scale_text and sc < 0.999:
            for rp in el.iter(A + 'rPr', A + 'defRPr', A + 'endParaRPr'):
                if rp.get('sz'):
                    rp.set('sz', str(int(int(rp.get('sz')) * sc)))
        if recolor:
            for c in el.iter(A + 'srgbClr'):
                v = c.get('val').upper()
                if v in recolor:
                    c.set('val', recolor[v])
        grp.append(el)
    if sc < 0.85:
        ctx.warnings.append('kept shapes %s scaled to %d%%' % (names, sc * 100))
    add(slide, grp)
    return grp, gh


def clone_el(ctx, src_part, slide, src_el, label=''):
    """deep-copy one shape element from a source slide, re-embedding its pictures into the target slide."""
    if True:
        el = copy.deepcopy(src_el)
        for node in list(el.iter()):
            for att in list(node.attrib):
                if att in ('{%s}embed' % NS['r'], '{%s}link' % NS['r'], '{%s}id' % NS['r']):
                    rid = node.get(att)
                    rel = src_part.rels[rid]
                    ok = False
                    if 'image' in rel.reltype:
                        try:
                            Image.open(io.BytesIO(rel.target_part.blob))
                            _, new_rid = slide.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
                            node.set(att, new_rid); ok = True
                        except Exception:
                            ok = False
                    if not ok:
                        # SVG twins (asvg:svgBlip) and other non-raster parts: drop the extension, keep the PNG
                        ext = node
                        while ext is not None and etree.QName(ext).localname != 'ext':
                            ext = ext.getparent()
                        if ext is not None:
                            ext.getparent().remove(ext)
                        else:
                            ctx.warnings.append('kept shape %s: dropped a %s relationship' % (label, rel.reltype.split('/')[-1]))
                            node.attrib.pop(att)
        return el


def clone_slide(ctx, slide, n):
    """layout: original — the source slide as it is (its shapes and background), for a page that is already right."""
    sl = ctx.src.slides[n - 1]
    bg = sl._element.find('{%s}cSld/{%s}bg' % (NS['p'], NS['p']))
    if bg is not None:
        cs = slide._element.find('{%s}cSld' % NS['p'])
        cs.insert(0, clone_el(ctx, sl.part, slide, bg, 'background'))
    for sh in sl.shapes:
        if sh.is_placeholder and not (sh.has_text_frame and sh.text_frame.text.strip()):
            continue
        add(slide, clone_el(ctx, sl.part, slide, sh._element, sh.name))


# ====================================================================== blocks
class Block:
    def __init__(self, ctx, spec, where):
        self.ctx, self.s, self.where = ctx, spec, where

    def measure(self, w):
        return 0.0

    def draw(self, slide, x, y, w, h):
        pass


class Text(Block):
    def measure(self, w):
        return fit_text(self.ctx, self.s['text'], self.s.get('role', 'body'), w, where=self.where,
                        max_lines=self.s.get('max_lines'), size=self.s.get('size'))[2]

    def draw(self, slide, x, y, w, h):
        draw_text(self.ctx, slide, x, y, w, self.s['text'], self.s.get('role', 'body'), align=self.s.get('align', 'l'),
                  where=self.where, color=self.s.get('color'), max_lines=self.s.get('max_lines'), name='text',
                  size=self.s.get('size'), emph=self.s.get('emph'))


class Rule(Block):
    """hairline separator (full cell width, or 'w' inches centred)."""
    def measure(self, w):
        return 0.02

    def draw(self, slide, x, y, w, h):
        ln = self.ctx.sys['rules'][self.s.get('weight', 'hairline')]
        ww = min(w, self.s.get('w', w))
        xx = x + (w - ww) / 2 if self.s.get('align', 'l') == 'c' else x
        rect(self.ctx, slide, E(xx), E(y), E(ww), max(E(ln[1] / 72), 9525), fill=(ln[0], ln[2]), name='rule')


class Head(Text):
    def __init__(self, ctx, spec, where):
        spec = dict(spec); spec.setdefault('role', 'h3')
        super().__init__(ctx, spec, where)

    def measure(self, w):
        hh = super().measure(w if not self.s.get('marker') else w - 0.62)
        return max(hh, lh(self.ctx.role('marker')['pt'], 1.0) if self.s.get('marker') else 0)

    def draw(self, slide, x, y, w, h):
        if self.s.get('marker'):
            mr = self.ctx.role('marker')
            draw_text(self.ctx, slide, x, y, 0.62, str(self.s['marker']), 'marker', where=self.where, name='marker')
            hh = fit_text(self.ctx, self.s['text'], self.s['role'], w - 0.62, where=self.where)[2]
            yy = y + (lh(mr['pt'], 1.0) - hh) / 2 if hh < lh(mr['pt'], 1.0) else y
            draw_text(self.ctx, slide, x + 0.62, yy + 0.02, w - 0.62, self.s['text'], self.s['role'], align='l', where=self.where, name='head')
        else:
            super().draw(slide, x, y, w, h)


def text_mid(pt, line):
    """distance from the top of a text box to the visual middle of its first line (inches).
    With exact line pitch the extra leading sits above the glyphs, so the middle is low in the box."""
    return (1.32 * line - 0.55) * pt / 72


def unit_pt(pt):
    """unit next to a big number: about half its size, never smaller than a caption."""
    return int(max(pt * 0.5, 14))


class Stat(Block):
    """value + unit (smaller) on one baseline, label below."""
    def parts(self):
        v = str(self.s['value']); u = str(self.s.get('unit', ''))
        return v, u

    def sizes(self, w):
        r = self.ctx.role('stat')
        v, u = self.parts()
        top = int(self.s.get('pt', r['pt']))
        low = min(int(r['min']), int(top * 0.75))
        for pt in range(top, low - 1, -2):
            vw = MEAS.width(v, pt, True) + (MEAS.width(u, unit_pt(pt), True) + pt * 0.08 if u else 0) + (pt * 0.5 if self.s.get('trend') else 0)
            if vw <= w * 72:
                return pt
        raise LayoutError('%s: stat "%s%s" does not fit in %.2fin' % (self.where, v, u, w))

    def measure(self, w):
        pt = self.sizes(w)
        hh = lh(pt, 1.0)
        if self.s.get('label'):
            hh += 0.08 + fit_text(self.ctx, self.s['label'], self.s.get('label_role', 'caption'), w, where=self.where)[2]
        return hh

    def draw(self, slide, x, y, w, h):
        pt = self.s.get('_pt') or self.sizes(w)
        v, u = self.parts()
        al = self.s.get('align', 'c')
        c = self.ctx.color(self.s.get('color', 'primary'))
        line = parse_rich('**' + v + '**')
        if u:
            line += [(ch, 'u') for ch in u]
        # build runs manually: value at pt, unit at 0.45pt
        segs = '<a:r><a:rPr lang="zh-CN" sz="%d" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>%s</a:t></a:r>' % (pt * 100, c, esc(v))
        plus = ''
        if u and len(u) > 1 and u[-1] in '+＋':
            u, plus = u[:-1], '+'
        if u:
            if u in ('+', '＋'):
                segs += '<a:r><a:rPr lang="zh-CN" sz="%d" b="1" baseline="60000"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微软雅黑"/></a:rPr><a:t>+</a:t></a:r>' % (unit_pt(pt) * 100, c)
                u = ''
        if u:
            segs += '<a:r><a:rPr lang="zh-CN" sz="%d" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>%s</a:t></a:r>' % (unit_pt(pt) * 100, c, esc(u))
        if plus:
            segs += '<a:r><a:rPr lang="zh-CN" sz="%d" b="1" baseline="60000"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微软雅黑"/></a:rPr><a:t>+</a:t></a:r>' % (unit_pt(pt) * 100, c)
        el = xml(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="stat"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                  '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="b"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="%s">%s<a:buNone/></a:pPr>%s</a:p></p:txBody></p:sp>')
                 % (new_id(slide.shapes._spTree), E(x), E(y), E(w), E(lh(pt, 1.0)), {'l': 'l', 'c': 'ctr', 'r': 'r'}[al], spc(pt, 1.0), segs))
        add(slide, el)
        if self.s.get('trend'):
            vw = (MEAS.width(v, pt, True) + (MEAS.width(u, unit_pt(pt), True) + pt * 0.08 if u else 0)) / 72
            ex = {'l': x + vw, 'c': x + w / 2 + vw / 2, 'r': x + w}[al] + 0.04
            ah = pt * 0.62 / 72
            trend_arrow(self.ctx, slide, ex, y + lh(pt, 1.0) - ah - pt * 0.12 / 72, pt * 0.36 / 72, ah, up=self.s['trend'] != 'down')
        if self.s.get('label'):
            draw_text(self.ctx, slide, x, y + self.s.get('_label_dy', lh(pt, 1.0) + 0.08), w, self.s['label'], self.s.get('label_role', 'caption'), align=al, where=self.where, name='stat-label')


class Stats(Block):
    """a row of stats sharing one size (the largest that fits every item)."""
    def items(self, w):
        n = self.s.get('cols') or len(self.s['items']); g = 0.2
        cw = (w - g * (n - 1)) / n
        sts = [Stat(self.ctx, dict(it, align='c', pt=self.s.get('pt', self.ctx.role('stat')['pt'])), self.where) for it in self.s['items']]
        pt = min(st.sizes(cw) for st in sts)
        if self.s.get('pt'):
            pt = min(pt, self.s['pt'])
        for st in sts:
            st.s['_pt'] = pt
        return sts, cw, g, pt

    def _rows(self, w):
        sts, cw, g, pt = self.items(w)
        n = self.s.get('cols') or len(sts)
        H0 = max(lh(pt, 1.0), self.s.get('head_h', 0))
        rows = [sts[i:i + n] for i in range(0, len(sts), n)]
        rh = [H0 + max((0.16 + fit_text(self.ctx, st.s['label'], 'caption', cw, where=self.where)[2]) if st.s.get('label') else 0 for st in r) for r in rows]
        return sts, cw, g, pt, n, H0, rows, rh

    def measure(self, w):
        sts, cw, g, pt, n, H0, rows, rh = self._rows(w)
        return sum(rh) + self.s.get('row_gap', 0.3) * (len(rows) - 1)

    def draw(self, slide, x, y, w, h):
        sts, cw, g, pt, n, H0, rows, rh = self._rows(w)
        dy = (H0 - lh(pt, 1.0)) / 2
        yy = y
        for r, hh in zip(rows, rh):          # a grid (cols: 3) keeps one size and one label line per row
            for i, st in enumerate(r):
                st.s['_label_dy'] = H0 + 0.16 - dy          # labels start on one line under the head band
                st.draw(slide, x + i * (cw + g), yy + dy, cw, h)
            yy += hh + self.s.get('row_gap', 0.3)


class Rings(Block):
    def geom(self, w):
        n = len(self.s['items']); g = 0.2
        cw = (w - g * (n - 1)) / n
        dia = min(self.s.get('size', 1.35), cw * 0.8)
        return n, g, cw, dia

    def measure(self, w):
        n, g, cw, dia = self.geom(w)
        lab = max(fit_text(self.ctx, it['label'], 'caption', cw, where=self.where)[2] for it in self.s['items'])
        return dia + 0.16 + lab

    def draw(self, slide, x, y, w, h):
        n, g, cw, dia = self.geom(w)
        th = 8000
        P_ = self.ctx.color('primary')
        for i, it in enumerate(self.s['items']):
            cx = x + i * (cw + g) + cw / 2
            rx, ry = cx - dia / 2, y
            rect(self.ctx, slide, E(rx), E(ry), E(dia), E(dia), fill=('D9E6F7' if self.ctx.theme == 'light' else ('FFFFFF', 15)),
                 geom='donut', adj=[('adj', th)], name='ring-track')
            pct = float(it['value'])
            if pct >= 99.9:
                rect(self.ctx, slide, E(rx), E(ry), E(dia), E(dia), fill=('grad', 90, [(0, '38B6FF', None), (100, P_, None)]),
                     geom='donut', adj=[('adj', th)], name='ring')
            else:
                en = (270 + 360 * pct / 100) % 360
                rect(self.ctx, slide, E(rx), E(ry), E(dia), E(dia), fill=('grad', 90, [(0, '38B6FF', None), (100, P_, None)]),
                     geom='blockArc', adj=[('adj1', 270 * 60000), ('adj2', int(en * 60000)), ('adj3', th)], name='ring')
            disp = str(it.get('display', '%g%%' % pct))
            st = Stat(self.ctx, {'value': re.sub(r'[%％+]+$', '', disp), 'unit': disp[len(re.sub(r'[%％+]+$', '', disp)):], 'pt': 26}, self.where)
            pt = 26
            vw = dia * 0.7
            while pt > 14 and max(MEAS.width(str(j.get('display', '%g%%' % float(j['value']))), pt, True) for j in self.s['items']) > vw * 72:
                pt -= 1                      # one size for every ring: the widest value decides
            draw_text(self.ctx, slide, rx, ry + dia / 2 - lh(pt, 1.0) / 2, dia, '**' + disp + '**', 'stat', align='c', size=pt, where=self.where, name='ring-value')
            draw_text(self.ctx, slide, cx - cw / 2, y + dia + 0.16, cw, it['label'], 'caption', align='c', where=self.where, name='ring-label')


class ListBlock(Block):
    """items: [{title, text}] ; marker: number|dot|none ; divider: true ; columns: n"""
    def layout(self, w):
        cols = self.s.get('columns', 1); g = 0.4
        cw = (w - g * (cols - 1)) / cols
        mk = self.s.get('marker', 'none')
        indent = 0.62 if mk == 'number' else (0.26 if mk == 'dot' else (0.78 if mk == 'icon' else 0))
        items = []
        for i, it in enumerate(self.s['items']):
            it = it if isinstance(it, dict) else {'text': it}
            hh = 0
            th = fit_text(self.ctx, it['title'], 'h3', cw - indent, where=self.where)[2] if it.get('title') else 0
            bh = fit_text(self.ctx, it['text'], self.s.get('role', 'body'), cw - indent, where=self.where)[2] if it.get('text') else 0
            hh = th + (0.08 if th and bh else 0) + bh
            if mk == 'number':
                hh = max(hh, lh(self.ctx.role('marker')['pt'], 1.0))
            if mk == 'icon':
                hh = max(hh, 0.56)
            items.append((it, th, bh, hh))
        return cols, g, cw, indent, mk, items

    def measure(self, w):
        cols, g, cw, indent, mk, items = self.layout(w)
        gap = self.s.get('gap', 0.3)
        rows = [items[i:i + cols] for i in range(0, len(items), cols)]
        return sum(max(it[3] for it in r) for r in rows) + gap * (len(rows) - 1)

    def draw(self, slide, x, y, w, h):
        cols, g, cw, indent, mk, items = self.layout(w)
        gap = self.s.get('gap', 0.3)
        rows = [items[i:i + cols] for i in range(0, len(items), cols)]
        yy = y
        k = 0
        for ri, r in enumerate(rows):
            rh = max(it[3] for it in r)
            for ci, (it, th, bh, hh) in enumerate(r):
                xx = x + ci * (cw + g)
                if mk == 'number':
                    draw_text(self.ctx, slide, xx, yy - 0.04, 0.62, '%02d' % (k + 1), 'marker', where=self.where, name='marker')
                elif mk == 'icon':
                    badge(self.ctx, slide, xx + 0.28, yy + 0.28, 0.56, it.get('icon'), rings=False)
                elif mk == 'dot':
                    d = 0.09
                    fr = self.ctx.role('h3' if it.get('title') else self.s.get('role', 'body'))
                    fpt = fit_text(self.ctx, it.get('title') or it.get('text'), 'h3' if it.get('title') else self.s.get('role', 'body'), cw - indent, where=self.where)[0]
                    rect(self.ctx, slide, E(xx), E(yy + text_mid(fpt, fr['line']) - d / 2), E(d), E(d), fill=self.ctx.color('primary'), geom='ellipse', name='dot')
                ty = yy
                if it.get('title'):
                    draw_text(self.ctx, slide, xx + indent, ty, cw - indent, it['title'], 'h3', where=self.where, name='item-title')
                    ty += th + 0.08
                if it.get('text'):
                    draw_text(self.ctx, slide, xx + indent, ty, cw - indent, it['text'], self.s.get('role', 'body'), where=self.where, name='item-text')
                k += 1
            yy += rh
            if self.s.get('divider') and ri < len(rows) - 1:
                ln = self.ctx.sys['rules']['hairline']
                rect(self.ctx, slide, E(x), E(yy + gap / 2), E(w), E(0.01), fill=(ln[0], ln[2]), name='divider')
            yy += gap


class Table(Block):
    """Native table, measured columns, no cell ever wraps unless the cell text has '\\n'.
    data: rows of strings ('**x**' = emphasis). header_rows, label_cols, highlight_col, highlight_row, merges."""
    def plan(self, w):
        ctx = self.ctx
        data = self.s['data']
        nrow, ncol = len(data), max(len(r) for r in data)
        hr = self.s.get('header_rows', 1)
        r = ctx.role('table')
        pad = self.s.get('cell_pad', 0.1)
        self._pad = pad
        for pt in range(min(int(self.s.get('pt', r['pt'])), getattr(self, '_pt_cap', 99)), int(r['min']) - 1, -1):
            colw = [0.0] * ncol
            for ri, row in enumerate(data):
                for ci, cell in enumerate(row):
                    if cell is None:
                        continue
                    for seg in str(cell).split('\n'):
                        bold = ri < hr or '**' in seg
                        colw[ci] = max(colw[ci], MEAS.width(seg.replace('**', ''), pt, bold) * 1.06 / 72 + pad * 2)   # 6% renderer tolerance
            tot = sum(colw)
            if tot <= w + 0.001:
                extra = (w - tot) / ncol
                colw = [c + extra for c in colw]
                rowh = []
                spanning = {(m[0], m[1]) for m in self.s.get('merges', []) if m[2] > m[0]}
                for ri, row in enumerate(data):
                    # a cell merged over several rows does not set the height of its first row
                    nl = max([len(str(c).split('\n')) for ci, c in enumerate(row) if c is not None and (ri, ci) not in spanning] or [1])
                    rowh.append(nl * lh(pt, r['line']) + (self.s.get('row_pad', 0.16) if ri >= hr else self.s.get('head_pad', 0.2)))
                return pt, colw, rowh
        raise LayoutError('%s: table needs %.2fin at %gpt but has %.2fin — shorten cells, add semantic line breaks (\\n) in long cells, or give the table more columns of the grid'
                          % (self.where, tot, r['min'], w))

    def note_text(self):
        n = self.s.get('note')
        if n is None:
            if not getattr(self, '_todo', False):
                self.ctx.todo.append('%s: 表格没有注——已放占位「注：数据来源【待补充】」，请补上来源、口径或时间' % self.where)
                self._todo = True
            return '注：数据来源【待补充】'
        return n if str(n).lstrip('*').startswith('注') else '注：' + str(n)

    def note_h(self, w):
        if self.s.get('note') is False:
            return 0
        return 0.1 + fit_text(self.ctx, self.note_text(), 'note', w, where=self.where)[2]

    def heads(self, w):
        pt, colw, rowh = self.plan(w)
        return sum(rowh[:self.s.get('header_rows', 1)])

    def measure(self, w):
        pt, colw, rowh = self.plan(w)
        hr = self.s.get('header_rows', 1)
        head = max(sum(rowh[:hr]), getattr(self, '_head_h', 0))
        return max(head + sum(rowh[hr:]), getattr(self, '_min_h', 0)) + max(self.note_h(w), getattr(self, '_note_h', 0))

    def draw(self, slide, x, y, w, h):
        ctx = self.ctx
        pt, colw, rowh = self.plan(w)
        hr_ = self.s.get('header_rows', 1)
        # siblings in the same row share one header height; a stretched table fills its cell
        if getattr(self, '_head_h', 0) > sum(rowh[:hr_]):
            k = self._head_h / sum(rowh[:hr_])
            rowh = [r * k if i < hr_ else r for i, r in enumerate(rowh)]
        nh = max(self.note_h(w), getattr(self, '_note_h', 0))
        extra = h - nh - sum(rowh)
        if extra > 0.01 and len(rowh) > hr_:
            add_ = extra / (len(rowh) - hr_)
            rowh = [r + add_ if i >= hr_ else r for i, r in enumerate(rowh)]
        if nh and self.s.get('note') is not False:
            draw_text(ctx, slide, x, y + sum(rowh) + 0.1, w, self.note_text(), 'note', where=self.where, name='table-note')
        data = self.s['data']
        nrow, ncol = len(data), len(colw)
        hr = self.s.get('header_rows', 1)
        lc = self.s.get('label_cols', 1)
        hc, hrw = self.s.get('highlight_col'), self.s.get('highlight_row')
        P_ = ctx.color('primary'); T_ = ctx.color('title'); X_ = ctx.color('text'); B_ = ctx.color('body')
        # highlight band behind the table
        if hc is not None:
            bx = x + sum(colw[:hc]); bw = colw[hc]
            rect(ctx, slide, E(bx), E(y - 0.06), E(bw), E(sum(rowh) + 0.12),
                 fill=('grad', 90, [(0, P_, 16), (100, P_, 6)]), radius=0.08, name='highlight-col')
        if hrw is not None:
            by = y + sum(rowh[:hrw])
            # the band covers the row's own cells, not a group label merged over several rows
            k = 0
            while k < len(colw) and any(m[1] <= k <= m[3] and m[0] <= hrw <= m[2] and m[2] > m[0] for m in self.s.get('merges', [])):
                k += 1
            bx = x + sum(colw[:k])
            rect(ctx, slide, E(bx), E(by), E(x + w - bx), E(rowh[hrw]), fill=(P_, 9), name='highlight-row')
        gf = slide.shapes.add_table(nrow, ncol, Emu(E(x)), Emu(E(y)), Emu(E(w)), Emu(E(sum(rowh))))
        tbl = gf.table
        tblPr = tbl._tbl.find(A + 'tblPr')
        for k in list(tblPr.attrib):
            tblPr.attrib.pop(k)
        sid = tblPr.find(A + 'tableStyleId')
        if sid is not None:
            sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'   # "No Style, No Grid"
        for ci, cw in enumerate(colw):
            tbl.columns[ci].width = Emu(E(cw))
        for ri, rhh in enumerate(rowh):
            tbl.rows[ri].height = Emu(E(rhh))
        for m in self.s.get('merges', []):
            r0, c0, r1, c1 = m
            tbl.cell(r0, c0).merge(tbl.cell(r1, c1))
        hl = ctx.sys['rules']['hairline']; rule = ctx.sys['rules']['rule']
        merged_sub = set()
        last_row = {}
        for m in self.s.get('merges', []):
            r0, c0, r1, c1 = m
            last_row[(r0, c0)] = r1
        for m in self.s.get('merges', []):
            r0, c0, r1, c1 = m
            for rr in range(r0, r1 + 1):
                for cc in range(c0, c1 + 1):
                    if (rr, cc) != (r0, c0):
                        merged_sub.add((rr, cc))
        for ri in range(nrow):
            for ci in range(ncol):
                cell = tbl.cell(ri, ci)
                tc = cell._tc
                txt = data[ri][ci] if ci < len(data[ri]) else ''
                txt = '' if txt is None or (ri, ci) in merged_sub else str(txt)
                is_head = ri < hr
                is_label = ci < lc
                if is_head:
                    color, bold, ecol = (P_ if ctx.theme == 'light' else ctx.color('accent')), True, P_
                    if hc is not None and ci == hc:
                        color = T_
                elif is_label:
                    color, bold, ecol = (T_ if ci == 0 and lc > 1 else X_), (ci == 0 and lc > 1), P_
                else:
                    color, bold, ecol = B_, False, P_
                    if hc is not None and ci == hc:
                        color, bold = T_, True
                    if hrw is not None and ri == hrw:
                        color, bold = P_, True
                lines = [parse_rich(seg) for seg in txt.split('\n')] if txt else []
                runs = ''
                for li, ln in enumerate(lines):
                    if li:
                        runs += '<a:br><a:rPr lang="zh-CN" sz="%d"/></a:br>' % (pt * 100)
                    segs = []
                    for c, e in ln:
                        if segs and segs[-1][1] == e:
                            segs[-1][0] += c
                        else:
                            segs.append([c, e])
                    for t, e in segs:
                        runs += ('<a:r><a:rPr lang="zh-CN" sz="%d" b="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr><a:t%s>%s</a:t></a:r>'
                                 % (pt * 100, 1 if (bold or e) else 0, ecol if e else color, ' xml:space="preserve"' if t != t.strip() else '', esc(t)))
                algn = 'l' if is_label else {'l': 'l', 'c': 'ctr', 'r': 'r'}[(self.s.get('align') or {}).get(ci, 'c') if isinstance(self.s.get('align'), dict) else 'c']
                txBody = tc.find(A + 'txBody')
                for p in txBody.findall(A + 'p'):
                    txBody.remove(p)
                txBody.append(xml('<a:p><a:pPr algn="%s">%s<a:buNone/></a:pPr>%s<a:endParaRPr lang="zh-CN" sz="%d"/></a:p>'
                                  % (algn, spc(pt, ctx.role('table')['line']), runs, pt * 100)))
                tcPr = tc.get_or_add_tcPr()
                for c in list(tcPr):
                    tcPr.remove(c)
                tcPr.set('marL', str(E(self._pad))); tcPr.set('marR', str(E(self._pad))); tcPr.set('marT', '0'); tcPr.set('marB', '0'); tcPr.set('anchor', 'ctr')
                top = None; bot = None
                rb = last_row.get((ri, ci), ri)          # a merged cell is bordered like its last row
                if ri == 0:
                    top = rule
                if rb == hr - 1:
                    bot = rule
                elif rb == nrow - 1:
                    bot = rule
                elif rb >= hr:
                    bot = hl
                def ln_(tag, spec):
                    if not spec:
                        return '<a:%s w="0"><a:noFill/></a:%s>' % (tag, tag)
                    return ('<a:%s w="%d" cap="flat" cmpd="sng"><a:solidFill><a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:solidFill><a:prstDash val="solid"/></a:%s>'
                            % (tag, int(spec[1] * 12700), spec[0], spec[2] * 1000, tag))
                for frag in (ln_('lnL', None), ln_('lnR', None), ln_('lnT', top), ln_('lnB', bot)):
                    tcPr.append(xml(frag))
                tcPr.append(xml('<a:noFill/>'))


class Bars(Block):
    """items: [{label, value, display}], highlight: [idx], title. Drawn with shapes for full control."""
    def measure(self, w):
        return self.s.get('h', 2.6) + (fit_text(self.ctx, self.s['title'], 'h3', w, where=self.where)[2] + 0.2 if self.s.get('title') else 0)

    def draw(self, slide, x, y, w, h):
        ctx = self.ctx
        if self.s.get('title'):
            th = fit_text(ctx, self.s['title'], 'h3', w, where=self.where)[2]
            draw_text(ctx, slide, x, y, w, self.s['title'], 'h3', align=self.s.get('title_align', 'c'), where=self.where, name='chart-title')
            y += th + 0.2
        if self.s.get('series'):
            return self.draw_grouped(slide, x, y, w)
        H = self.s.get('h', 2.6)
        items = self.s['items']
        n = len(items)
        lab_h = max(fit_text(ctx, it['label'], 'label', w / n, where=self.where)[2] for it in items)
        val_pt = 16
        val_h = lh(val_pt, 1.0)
        plot_top = y + val_h + 0.08
        base = y + H - lab_h - 0.12
        ph = base - plot_top
        vmax = self.s.get('max') or max(float(it['value']) for it in items)
        vmin = self.s.get('min', 0)
        slot = w / n
        bw = min(slot * 0.42, 0.62)
        hl = set(self.s.get('highlight', [n - 1]))
        P_ = ctx.color('primary')
        rect(ctx, slide, E(x), E(base), E(w), E(0.012), fill=(P_, 35), name='baseline')
        for i, it in enumerate(items):
            v = float(it['value'])
            bh = max(0.04, ph * (v - vmin) / (vmax - vmin))
            cx = x + slot * i + slot / 2
            fill = ('grad', 90, [(0, '38B6FF', None), (100, P_, None)]) if i in hl else 'C5D2E3'
            rect(ctx, slide, E(cx - bw / 2), E(base - bh), E(bw), E(bh), fill=fill, name='bar')
            disp = str(it.get('display', it['value']))
            draw_text(ctx, slide, cx - slot / 2, base - bh - val_h - 0.06, slot, ('**%s**' % disp) if i in hl else disp, 'h3', align='c',
                      size=val_pt, where=self.where, name='bar-value', color='title' if i not in hl else None)
            draw_text(ctx, slide, cx - slot / 2, base + 0.1, slot, it['label'], 'label', align='c', where=self.where, name='bar-label')


    def draw_grouped(self, slide, x, y, w):
        """series: [主任级医师, 星火医疗大模型]; items: [{label, values: [a, b], display: [..]}]; highlight_series: 1.
        Same marks as the single-series chart; the hero series is the brand gradient, the others are quiet;
        a one-line legend sits under the category labels."""
        ctx = self.ctx
        H = self.s.get('h', 2.6)
        items, ser = self.s['items'], self.s['series']
        n, m = len(items), len(ser)
        hs = self.s.get('highlight_series', m - 1)
        lab_h = max(fit_text(ctx, it['label'], 'label', w / n, where=self.where)[2] for it in items)
        leg_h = lh(ctx.role('label')['pt'], 1.1)
        val_pt = 16
        val_h = lh(val_pt, 1.0)
        plot_top = y + val_h + 0.08
        base = y + H - lab_h - 0.12 - leg_h - 0.14
        ph = base - plot_top
        vals = [float(v) for it in items for v in it['values']]
        vmax = self.s.get('max') or max(vals)
        vmin = self.s.get('min', 0)
        slot = w / n
        bg_ = 0.1                                # gap between the bars of one group
        bw = min((slot * 0.86 - bg_ * (m - 1)) / m, 0.5)
        vpt = ctx.role('label')['pt']             # grouped values are many: one quieter size, the hero series bold
        val_h = lh(vpt, 1.0)
        P_ = ctx.color('primary')
        hero = ('grad', 90, [(0, '38B6FF', None), (100, P_, None)])
        quiet = 'C5D2E3'
        rect(ctx, slide, E(x), E(base), E(w), E(0.012), fill=(P_, 35), name='baseline')
        for i, it in enumerate(items):
            cx = x + slot * i + slot / 2
            x0 = cx - (bw * m + bg_ * (m - 1)) / 2
            for j, v in enumerate(it['values']):
                v = float(v)
                bh = max(0.04, ph * (v - vmin) / (vmax - vmin))
                bx = x0 + j * (bw + bg_)
                rect(ctx, slide, E(bx), E(base - bh), E(bw), E(bh), fill=hero if j == hs else quiet, name='bar')
                disp = str((it.get('display') or it['values'])[j])
                draw_text(ctx, slide, bx - bg_ / 2, base - bh - val_h - 0.05, bw + bg_, ('**%s**' % disp) if j == hs else disp, 'label', align='c',
                          where=self.where, name='bar-value', color='muted' if j != hs else 'title', bold=j == hs)
            draw_text(ctx, slide, cx - slot / 2, base + 0.1, slot, it['label'], 'label', align='c', where=self.where, name='bar-label')
        # legend: swatch + name, centred on one line
        lpt = ctx.role('label')['pt']
        ws = [MEAS.width(nm, lpt) / 72 for nm in ser]
        tot = sum(ws) + m * 0.2 + (m - 1) * 0.3
        lx = x + (w - tot) / 2; ly = base + 0.1 + lab_h + 0.14
        for j, nm in enumerate(ser):
            rect(ctx, slide, E(lx), E(ly + leg_h / 2 - 0.06), E(0.12), E(0.12), fill=hero if j == hs else quiet, name='legend-key')
            draw_text(ctx, slide, lx + 0.2, ly, ws[j] + 0.2, nm, 'label', where=self.where, name='legend')
            lx += 0.2 + ws[j] + 0.3


class Cols(Block):
    """side-by-side sub-columns inside one cell: {type: cols, gap: 0.2, valign: top|middle, cols: [{w: 1, blocks: [...]}, ...]}
    w are relative weights. Use it for an image with its sentence beside it, or a small parallel group inside a module.
    panel: tint (+ pad) puts the group on a band of the deck's panel language, e.g. a "foundation" layer under a module."""
    def _pad(self):
        # pad without a panel keeps a bare group on the same column grid as a banded group below it
        return self.s.get('pad', 0.18) if (self.s.get('panel') or 'pad' in self.s) else 0.0

    def plan(self, w):
        w = w - 2 * self._pad()
        cs = self.s['cols']; g = self.s.get('gap', 0.2)
        tw = sum(c.get('w', 1) for c in cs)
        avail = w - g * (len(cs) - 1)
        out = []
        xx = 0
        for k, c in enumerate(cs):
            cw = avail * c.get('w', 1) / tw
            bl = [make_block(self.ctx, b, '%s col%d' % (self.where, k + 1)) for b in c.get('blocks', [])]
            hs = [b.measure(cw) for b in bl]
            gap = c.get('gap', self.ctx.sys['space']['s'])
            out.append((xx, cw, bl, hs, gap, sum(hs) + gap * max(0, len(bl) - 1), c))
            xx += cw + g
        return out

    def measure(self, w):
        return max(p[5] for p in self.plan(w)) + 2 * self._pad()

    def draw(self, slide, x, y, w, h):
        pl = self.plan(w)
        H = max(p[5] for p in pl)
        pd = self._pad()
        if pd and self.s.get('panel'):
            pan = self.ctx.sys['panel'][self.s['panel']]
            rect(self.ctx, slide, E(x), E(y), E(w), E(H + 2 * pd), fill=pan['fill'], line=pan['line'], radius=pan['radius_in'], shadow=pan['shadow'], name='band')
        if pd:
            x, y, w = x + pd, y + pd, w - 2 * pd
        for k, (xx, cw, bl, hs, gap, nat, c) in enumerate(pl):
            va = c.get('valign', self.s.get('valign', 'top'))
            yy = y + ((H - nat) / 2 if va == 'middle' else (H - nat if va == 'bottom' else 0))
            for b, hh in zip(bl, hs):
                b.draw(slide, x + xx, yy, cw, hh)
                yy += hh + gap
            if self.s.get('dividers') and k < len(pl) - 1:
                hl_ = self.ctx.sys['rules']['hairline']
                gx = x + xx + cw + self.s.get('gap', 0.2) / 2
                rect(self.ctx, slide, E(gx - 0.005), E(y + H * 0.1), E(0.01), E(H * 0.8), fill=(hl_[0], hl_[2]), name='divider-v')


class ImageBlock(Block):
    def load(self):
        if not hasattr(self, '_img'):
            self._img = resolve_image(self.ctx, self.s['src'])
        return self._img

    def fit(self, w, hmax=None):
        b, (iw, ih) = self.load()
        hh = self.s.get('h')
        ww = w if not self.s.get('w') else min(w, self.s['w'])
        if self.s.get('fit', 'contain') == 'cover':
            if self.s.get('kind', 'info') != 'photo':
                raise LayoutError('%s: only kind: photo may be cropped (fit: cover); this image is %s' % (self.where, self.s.get('kind', 'info')))
            return ww, hh or ww * ih / iw
        h_nat = ww * ih / iw
        if hh and h_nat > hh:
            return hh * iw / ih, hh
        return ww, h_nat

    def measure(self, w):
        iw, ih = self.fit(w - (0.24 if self.s.get('backdrop') == 'dark' else 0))
        cap = fit_text(self.ctx, self.s['caption'], 'caption', w, where=self.where)[2] + 0.14 if self.s.get('caption') else 0
        return ih + cap + (0.12 if self.s.get('backdrop') == 'dark' else 0)

    def draw(self, slide, x, y, w, h):
        b, (pw, ph) = self.load()
        if self.s.get('backdrop') == 'dark':
            x, w, y = x + 0.12, w - 0.24, y + 0.0
        iw, ih = self.fit(w)
        crop = None
        if self.s.get('fit') == 'cover':
            ca = iw / ih; ia = pw / ph
            if ia > ca:
                c = (1 - ca / ia) / 2; crop = (c, 0, c, 0)
            else:
                c = (1 - ia / ca) / 2; crop = (0, c, 0, c)
        al = self.s.get('align', 'c')
        ix = x if al == 'l' else (x + w - iw if al == 'r' else x + (w - iw) / 2)
        frame = self.s.get('frame', 'soft')
        if self.s.get('backdrop') == 'dark':
            bp = 0.12
            rect(self.ctx, slide, E(ix - bp), E(y - bp), E(iw + 2 * bp), E(ih + 2 * bp),
                 fill=('grad', 90, [(0, '0B3A82', None), (100, '06224F', None)]), radius=0.1, name='image-backdrop')
            frame = 'none'
        im = self.ctx.sys['image']
        add_picture(self.ctx, slide, b, E(ix), E(y), E(iw), E(ih), crop=crop,
                    radius=im['radius_in'] if frame != 'none' else None,
                    line=im['frame_line'] if frame == 'soft' else None,
                    shadow=im['shadow'] if frame == 'soft' else None, name='image')
        dpi = pw / iw
        if self.s.get('kind', 'info') == 'info' and iw * ih < 0.06 * IN(self.ctx.SW) * IN(self.ctx.SH) and not self.s.get('small_ok'):
            self.ctx.warnings.append('%s: image %s is shown at %.1fx%.1fin — evidence this small is hard to read; give it more room' % (self.where, self.s['src'], iw, ih))
        if dpi < 90:
            self.ctx.warnings.append('%s: image %s shown at %d dpi (may look soft)' % (self.where, self.s['src'], dpi))
        if self.s.get('caption'):
            cy = y + ih + 0.14 + (0.12 if self.s.get('backdrop') == 'dark' else 0)
            draw_text(self.ctx, slide, x, cy, w, self.s['caption'], 'caption', align=self.s.get('caption_align', 'c'), where=self.where, name='caption')


class Keep(Block):
    """clone original shapes: src: 9 (slide), names: [...]. Kept at natural size when it fits."""
    def bbox(self):
        sl = self.ctx.src.slides[int(self.s['src']) - 1]
        els = [sh for sh in sl.shapes if sh.name in self.s['names']]
        if not els:
            raise LayoutError('%s: no shapes %s on slide %s' % (self.where, self.s['names'], self.s['src']))
        x0 = min(s.left for s in els); y0 = min(s.top for s in els)
        x1 = max(s.left + s.width for s in els); y1 = max(s.top + s.height for s in els)
        return IN(x1 - x0), IN(y1 - y0)

    def measure(self, w):
        bw, bh = self.bbox()
        sc = min(1.0, w / bw, (self.s.get('h') or 99) / bh)
        return bh * sc

    def draw(self, slide, x, y, w, h):
        rc = {k.upper(): v for k, v in (self.s.get('recolor') or {}).items()}
        copy_shapes(self.ctx, slide, int(self.s['src']), self.s['names'], (E(x), E(y), E(w), E(h)), recolor=rc)


class Timeline(Block):
    def measure(self, w):
        n = len(self.s['items']); cw = w / n
        lab = max(fit_text(self.ctx, it['text'], 'caption', cw - 0.1, where=self.where)[2] for it in self.s['items'])
        return lh(24, 1.0) + 0.5 + lab

    def draw(self, slide, x, y, w, h):
        n = len(self.s['items']); cw = w / n
        P_ = self.ctx.color('primary')
        ly = y + lh(24, 1.0) + 0.2
        rect(self.ctx, slide, E(x + cw / 2), E(ly - 0.01), E(w - cw), E(0.02), fill=(P_, 35), name='timeline')
        for i, it in enumerate(self.s['items']):
            cx = x + cw * i + cw / 2
            rect(self.ctx, slide, E(cx - 0.09), E(ly - 0.09), E(0.18), E(0.18), fill=P_, line=('FFFFFF', 1.5), geom='ellipse', name='node')
            draw_text(self.ctx, slide, cx - cw / 2, y, cw, '**%s**' % it['label'], 'stat', align='c', size=24, where=self.where, name='tl-label')
            draw_text(self.ctx, slide, cx - cw / 2 + 0.05, ly + 0.24, cw - 0.1, it['text'], 'caption', align='c', where=self.where, name='tl-text')


class Arrow(Block):
    def measure(self, w):
        return 0.0

    def draw(self, slide, x, y, w, h):
        aw, ah = min(0.42, w * 0.7), 0.7
        P_ = self.ctx.color('primary')
        rect(self.ctx, slide, E(x + (w - aw) / 2), E(y + (h - ah) / 2), E(aw), E(ah), fill=('grad', 0, [(0, P_, 15), (100, P_, 70)]),
             geom='chevron', name='flow')


class Flow(Block):
    """A small process diagram drawn natively (replaces tiny pasted diagrams).
    items: [{text, key: true?}]; links: optional labels between items; dir: v | h; role: caption|body."""
    PADY, PADX, LINK_V, LINK_H = 0.12, 0.1, 0.44, 0.42

    def _nodes(self, w):
        role = self.s.get('role', 'caption')
        n = len(self.s['items'])
        if self.s.get('dir', 'v') == 'v':
            nw = w if not self.s.get("links") else w * 0.76
            return [(nw, fit_text(self.ctx, it['text'], role, nw - 2 * self.PADX, where=self.where)) for it in self.s['items']]
        nw = (w - self.LINK_H * (n - 1)) / n
        return [(nw, fit_text(self.ctx, it['text'], role, nw - 2 * self.PADX, where=self.where)) for it in self.s['items']]

    def link_h(self, w):
        labs = [l for l in (self.s.get('links') or []) if l]
        if not labs:
            return self.s.get('link', self.LINK_V)
        lw_ = w / 2 - 0.2
        return max(self.LINK_V, max(fit_text(self.ctx, l, 'note', lw_, where=self.where, max_lines=1)[2] for l in labs) + 0.16)

    def measure(self, w):
        nodes = self._nodes(w)
        if self.s.get('dir', 'v') == 'v':
            return sum(f[2] + 2 * self.PADY for _, f in nodes) + self.link_h(w) * (len(nodes) - 1)
        return max(f[2] for _, f in nodes) + 2 * self.PADY

    def draw(self, slide, x, y, w, h):
        ctx = self.ctx
        P_ = ctx.color('primary')
        role = self.s.get('role', 'caption')
        nodes = self._nodes(w)
        links = self.s.get('links') or []
        vert = self.s.get('dir', 'v') == 'v'
        hmax = max(f[2] for _, f in nodes) + 2 * self.PADY
        yy, xx = y, x
        if vert:
            xx = x + (w - nodes[0][0]) / 2          # centre the column of nodes; labels sit beside the links
        for i, (it, (nw, f)) in enumerate(zip(self.s['items'], nodes)):
            nh = (f[2] + 2 * self.PADY) if vert else hmax
            key = it.get('key')
            fill = ('grad', 0, [(0, '1E8BF5', None), (100, P_, None)]) if key else (P_, 8)
            line = None if key else (P_, 0.75, 30)
            rect(ctx, slide, E(xx), E(yy), E(nw), E(nh), fill=fill, line=line, radius=0.08, name='flow-node')
            draw_text(ctx, slide, xx + self.PADX, yy, nw - 2 * self.PADX, it['text'], role, align='c', h=nh, anchor='ctr',
                      size=f[0], color=('white' if key else 'title'), emph=('white' if key else None), name='flow-text', where=self.where)
            if i < len(nodes) - 1:
                if vert:
                    LV = self.link_h(w)
                    lx = xx + nw / 2
                    rect(ctx, slide, E(lx - 0.006), E(yy + nh + 0.06), E(0.012), E(LV - 0.2), fill=(P_, 60), name='flow-link')
                    rect(ctx, slide, E(lx - 0.07), E(yy + nh + LV - 0.15), E(0.14), E(0.09), fill=(P_, 80), geom='flowChartMerge', name='flow-head')
                    if i < len(links) and links[i]:
                        lab = fit_text(ctx, links[i], 'note', w / 2 - 0.2, where=self.where, max_lines=1)
                        draw_text(ctx, slide, lx + 0.14, yy + nh + (LV - lab[2]) / 2, w / 2 - 0.2,
                                  links[i], 'note', size=lab[0], name='flow-label', where=self.where)
                    yy += nh + LV
                else:
                    ax = xx + nw
                    rect(ctx, slide, E(ax + 0.12), E(yy + nh / 2 - 0.13), E(self.LINK_H - 0.24), E(0.26),
                         fill=('grad', 0, [(0, P_, 20), (100, P_, 70)]), geom='chevron', name='flow-head')
                    xx += nw + self.LINK_H


class Pedestal(Block):
    """圆盘托举 — parallel points lifted on glass discs (the iFlytek house motif).
    items: [{icon?, value?, unit?, trend?, title?, text?}]; dir: h (row of discs) | v (stack);
    base: optional summary sitting on one wide disc under the row.
    The head (icon badge or big number) and the title sit ON the disc; the description hangs below.
    All items share one disc line, so a row reads as one level."""
    BADGE = 0.9

    def __init__(self, ctx, spec, where):
        super().__init__(ctx, spec, where)
        if os.path.exists(os.path.join(ctx.bdir, 'components.json')) and not spec.get('force'):
            raise LayoutError('%s: this brand has designer-made components — use {type: motif} (bowl / bowl-flat / ring) instead of the drawn pedestal' % where)

    def _cols(self, w):
        n = len(self.s['items']); g = self.s.get('gap', 0.35)
        return n, g, (w - g * (n - 1)) / n

    def _parts(self, w):
        ctx = self.ctx
        n, g, cw = self._cols(w)
        items = self.s['items']
        on_disc = self.s.get('disc', True)
        d = self.s.get('badge', self.BADGE)
        head = 0
        for it in items:
            if it.get('icon'):
                head = max(head, d * 1.28)
            elif it.get('value') is not None:
                st = Stat(ctx, {'value': it['value'], 'unit': it.get('unit', ''), 'trend': it.get('trend'), 'pt': self.s.get('pt', 40)}, self.where)
                head = max(head, lh(st.sizes(cw * 0.9), 1.0))
        trole = self.s.get('title_role', 'h3')
        r = ctx.role(trole)
        tsize = self.s.get('title_size')
        fits = [fit_text(ctx, it['title'], trole, cw, where=self.where, size=tsize) for it in items if it.get('title')]
        tpt = min([f[0] for f in fits] or [tsize or r['pt']])
        th = max([f[2] for f in fits] or [0])
        widest = max([max(line_w(l, f[0], r['bold']) for l in f[1]) / 72 for f in fits] or [0])
        if on_disc and any(len(f[1]) > 1 for f in fits):
            raise LayoutError('%s: a pedestal title stands on its disc and must be one line — shorten it, put the rest in text, or use disc: false' % self.where)
        # the disc is clearly wider than what stands on it (>= 1.3x), never wider than its column
        dw = min(cw * 0.98, max(self.s.get('disc_w', 0), widest * 1.3, min(cw * 0.8, 2.2)))
        dh = dw * 0.18 if on_disc else 0
        xr = self.s.get('text_role', 'body')
        xh = max([fit_text(ctx, it['text'], xr, cw * 0.96, where=self.where)[2] for it in items if it.get('text')] or [0])
        # geometry: the title's visual centre sits a little above the disc centre (inside the inner ellipse)
        ty = head + (0.16 if head and th else 0)
        if on_disc:
            dcy = ty + text_mid(tpt, r['line']) + dh * 0.2
            below = dcy + dh / 2 + 0.2
        else:
            dcy = None
            below = ty + th + 0.16
        return n, g, cw, d, head, th, dw, dh, xh, trole, tsize, xr, ty, dcy, below

    def _base_h(self, w):
        if not self.s.get('base'):
            return 0
        return 0.35 + fit_text(self.ctx, self.s['base'], 'lead', w * 0.7, where=self.where)[2] + w * 0.7 * 0.12

    def measure(self, w):
        if self.s.get('dir', 'h') == 'v':
            return self._measure_v(w)
        n, g, cw, d, head, th, dw, dh, xh, trole, tsize, xr, ty, dcy, below = self._parts(w)
        hh = (below + xh) if xh else (below - 0.2 if dcy is not None else ty + th)
        return hh + self._base_h(w)

    def draw(self, slide, x, y, w, h):
        if self.s.get('dir', 'h') == 'v':
            return self._draw_v(slide, x, y, w, h)
        ctx = self.ctx
        n, g, cw, d, head, th, dw, dh, xh, trole, tsize, xr, ty, dcy, below = self._parts(w)
        for i, it in enumerate(self.s['items']):
            cx = x + i * (cw + g) + cw / 2
            if dcy is not None:
                disc(ctx, slide, cx, y + dcy, dw)
            if it.get('icon'):
                badge(ctx, slide, cx, y + head / 2, d, it['icon'])
            elif it.get('value') is not None:
                st = Stat(ctx, {'value': it['value'], 'unit': it.get('unit', ''), 'trend': it.get('trend'), 'pt': self.s.get('pt', 40), 'align': 'c'}, self.where)
                st.s['_pt'] = min(Stat(ctx, {'value': j['value'], 'unit': j.get('unit', ''), 'trend': j.get('trend'), 'pt': self.s.get('pt', 40)}, self.where).sizes(cw * 0.9)
                                  for j in self.s['items'] if j.get('value') is not None)
                st.draw(slide, cx - cw / 2, y + head - lh(st.s['_pt'], 1.0), cw, head)
            if it.get('title'):
                draw_text(ctx, slide, cx - cw / 2, y + ty, cw, it['title'], trole, align='c', size=tsize, where=self.where, name='pedestal-title',
                          color=self.s.get('title_color'))
            if it.get('text'):
                draw_text(ctx, slide, cx - cw * 0.48, y + below, cw * 0.96, it['text'], xr, align='c', where=self.where, name='pedestal-text',
                          color=self.s.get('text_color', 'body'))
        if self.s.get('base'):
            bw = w * 0.7
            bt = fit_text(ctx, self.s['base'], 'lead', bw, where=self.where)
            by = y + self.measure(w) - self._base_h(w) + 0.35
            disc(ctx, slide, x + w / 2, by + bt[2] + bw * 0.02, bw)
            draw_text(ctx, slide, x + (w - bw) / 2, by, bw, '**%s**' % self.s['base'].replace('**', ''), 'lead', align='c', where=self.where, name='pedestal-base')

    # vertical: a small disc + badge on the left, text on the right; rows share one rhythm
    def _rows_v(self, w):
        ctx = self.ctx
        d = self.s.get('badge', 0.7)
        lw_ = d * 1.9
        tw = w - lw_ - 0.25
        rows = []
        for it in self.s['items']:
            th = fit_text(ctx, it['title'], self.s.get('title_role', 'h3'), tw, where=self.where, size=self.s.get('title_size'))[2] if it.get('title') else 0
            xh = fit_text(ctx, it['text'], self.s.get('text_role', 'body'), tw, where=self.where)[2] if it.get('text') else 0
            rows.append((it, th, xh, max(d * 1.25, th + (0.08 if th and xh else 0) + xh)))
        return d, lw_, tw, rows

    def _measure_v(self, w):
        d, lw_, tw, rows = self._rows_v(w)
        g = self.s.get('gap', 0.3)
        return sum(r[3] for r in rows) + g * (len(rows) - 1)

    def _draw_v(self, slide, x, y, w, h):
        ctx = self.ctx
        d, lw_, tw, rows = self._rows_v(w)
        g = self.s.get('gap', 0.3)
        yy = y
        for it, th, xh, rh in rows:
            cx = x + lw_ / 2
            disc(ctx, slide, cx, yy + d * 1.02, lw_ * 0.95)
            badge(ctx, slide, cx, yy + d / 2, d, it.get('icon'), rings=False)
            ty = yy + (rh - (th + (0.08 if th and xh else 0) + xh)) / 2
            if it.get('title'):
                draw_text(ctx, slide, x + lw_ + 0.25, ty, tw, it['title'], self.s.get('title_role', 'h3'), size=self.s.get('title_size'), where=self.where, name='pedestal-title')
                ty += th + 0.08
            if it.get('text'):
                draw_text(ctx, slide, x + lw_ + 0.25, ty, tw, it['text'], self.s.get('text_role', 'body'), where=self.where, name='pedestal-text', color='body')
            yy += rh + g


def clean_logo(blob):
    """make a logo's near-white background (connected to the border) transparent, so it sits on any tile."""
    from PIL import ImageDraw as _D
    im = Image.open(io.BytesIO(blob)).convert('RGBA')
    W_, H_ = im.size
    rgb = im.convert('RGB')
    # a pixel is background if all channels are near-white
    r_, g_, b_ = rgb.split()
    nw = Image.eval(r_, lambda v: 255 if v >= 228 else 0)
    nw = Image.composite(nw, Image.new('L', im.size, 0), Image.eval(g_, lambda v: 255 if v >= 228 else 0))
    nw = Image.composite(nw, Image.new('L', im.size, 0), Image.eval(b_, lambda v: 255 if v >= 228 else 0))
    seed = nw.copy()
    for pt_ in ((0, 0), (W_ - 1, 0), (0, H_ - 1), (W_ - 1, H_ - 1)):
        if seed.getpixel(pt_) == 255:
            _D.floodfill(seed, pt_, 128)
    bg = seed.point(lambda v: 255 if v == 128 else 0)
    if bg.getbbox() is not None:
        a = im.getchannel('A')
        a = Image.composite(Image.new('L', im.size, 0), a, bg)
        im.putalpha(a)
    bb = im.getchannel('A').point(lambda v: 255 if v > 24 else 0).getbbox()
    if bb:
        im = im.crop(bb)                    # trim empty margins so every logo has the same optical height
    out = io.BytesIO(); im.save(out, 'PNG')
    return out.getvalue()


class Logos(Block):
    """logo wall: uniform tiles (template style), logos contained, never stretched.
    items: ['s13:图片 11' | 'path' | {text: '名称'}]; cols; tile_h."""
    def _grid(self, w):
        n = len(self.s['items']); cols = self.s.get('cols', min(n, 3)); g = self.s.get('gap', 0.16)
        tw = min((w - g * (cols - 1)) / cols, self.s.get('tile_w', 99))
        th = self.s.get('tile_h', min(0.72, tw * 0.42))
        rows = (n + cols - 1) // cols
        return n, cols, g, tw, th, rows

    def measure(self, w):
        n, cols, g, tw, th, rows = self._grid(w)
        return rows * th + (rows - 1) * g

    def draw(self, slide, x, y, w, h):
        ctx = self.ctx
        n, cols, g, tw, th, rows = self._grid(w)
        x0 = x + (w - (cols * tw + (cols - 1) * g)) / 2
        for i, it in enumerate(self.s['items']):
            r, c = divmod(i, cols)
            tx, ty = x0 + c * (tw + g), y + r * (th + g)
            rect(ctx, slide, E(tx), E(ty), E(tw), E(th), fill=('FFFFFF', 100), line=('D6E4F5', 0.75, 100), radius=0.06,
                 shadow={'blur': 10, 'dist': 2, 'dir': 90, 'color': '1E4FA0', 'alpha': 8}, name='logo-tile')
            if isinstance(it, dict) and it.get('text'):
                draw_text(ctx, slide, tx, ty, tw, it['text'], 'caption', align='c', h=th, anchor='ctr', where=self.where, name='logo-text', color='muted')
                continue
            b, (pw, ph) = resolve_image(ctx, it)
            b = clean_logo(b)
            pw, ph = Image.open(io.BytesIO(b)).size
            pad = th * 0.2
            bw, bh = tw - 2 * pad, th - 2 * pad
            k = min(bw / pw, bh / ph)
            iw, ih = pw * k, ph * k
            add_picture(ctx, slide, b, E(tx + (tw - iw) / 2), E(ty + (th - ih) / 2), E(iw), E(ih), name='logo')


class Delta(Block):
    """before → after: {type: delta, label: 识别准确率, from: "65%", to: "99%", from_label: 传统识别, to_label: AI识别, pt: 40}
    The old value is quiet, the new one is the hero; a gradient arrow carries the eye.
    Side by side when the column is wide enough, otherwise stacked (old above, arrow down, new below)."""
    def _sizes(self, w):
        # one style deck-wide: old → new side by side; shrink to 28pt (and a shorter arrow) before stacking
        top = self.s.get('pt', 40)
        for tpt in range(int(top), min(int(top), 28) - 1, -2):
            fpt = max(int(tpt * 0.55), 18)
            tw = MEAS.width(str(self.s['to']), tpt, True) / 72
            fw = MEAS.width(str(self.s['from']), fpt, False) / 72
            for aw, g in ((0.55, 0.2), (0.38, 0.12)):
                if fw + tw + aw + 2 * g <= w:
                    self._g = g
                    return tpt, fpt, fw, tw, aw, False
        tpt = top; fpt = max(int(tpt * 0.55), 20)
        tw = MEAS.width(str(self.s['to']), tpt, True) / 72; fw = MEAS.width(str(self.s['from']), fpt, False) / 72
        if tw > w:
            raise LayoutError('%s: delta value "%s" does not fit in %.2fin' % (self.where, self.s['to'], w))
        self._g = 0.2
        return tpt, fpt, fw, tw, 0.55, True

    def _lab_h(self):
        r = self.ctx.role('label')
        return lh(r['pt'], r['line'])

    def measure(self, w):
        tpt, fpt, fw, tw, aw, vert = self._sizes(w)
        hh = 0
        if self.s.get('label'):
            hh += fit_text(self.ctx, self.s['label'], 'h3', w, where=self.where)[2] + 0.16
        if vert:
            hh += lh(fpt, 1.0) + 0.5 + lh(tpt, 1.0)
            hh += (0.06 + self._lab_h()) * ((1 if self.s.get('from_label') else 0) + (1 if self.s.get('to_label') else 0))
        else:
            hh += lh(tpt, 1.0)
            labs = [t for t in (self.s.get('from_label'), self.s.get('to_label')) if t]
            if labs:
                hh += 0.08 + max(fit_text(self.ctx, t, 'label', w / 2 - 0.05, where=self.where)[2] for t in labs)
        return hh

    def draw(self, slide, x, y, w, h):
        ctx = self.ctx
        tpt, fpt, fw, tw, aw, vert = self._sizes(w)
        P_ = ctx.color('primary')
        if self.s.get('label'):
            lh_ = fit_text(ctx, self.s['label'], 'h3', w, where=self.where)[2]
            draw_text(ctx, slide, x, y, w, self.s['label'], 'h3', align='c', where=self.where, name='delta-label')
            y += lh_ + 0.16
        if vert:
            draw_text(ctx, slide, x, y, w, str(self.s['from']), 'stat', align='c', size=fpt, color='muted', bold=False, where=self.where, name='delta-from')
            y += lh(fpt, 1.0)
            if self.s.get('from_label'):
                draw_text(ctx, slide, x, y + 0.06, w, self.s['from_label'], 'label', align='c', where=self.where, name='delta-from-label')
                y += 0.06 + self._lab_h()
            aw_, ah_ = 0.3, 0.38
            shape_xml(ctx, slide, x + (w - aw_) / 2, y + 0.06, aw_, ah_, 'downArrow',
                      fill_xml(('grad', 90, [(0, '9FDBFF', 30), (100, P_, 95)])), name='delta-arrow',
                      adj='<a:gd name="adj1" fmla="val 42000"/><a:gd name="adj2" fmla="val 60000"/>')
            y += 0.5
            draw_text(ctx, slide, x, y, w, '**%s**' % self.s['to'], 'stat', align='c', size=tpt, where=self.where, name='delta-to')
            y += lh(tpt, 1.0)
            if self.s.get('to_label'):
                draw_text(ctx, slide, x, y + 0.06, w, self.s['to_label'], 'label', align='c', where=self.where, name='delta-to-label')
            return
        g = self._g
        tot = fw + g + aw + g + tw
        x0 = x + (w - tot) / 2
        H = lh(tpt, 1.0)
        draw_text(ctx, slide, x0 - 0.3, y + H - lh(fpt, 1.0), fw + 0.6, str(self.s['from']), 'stat', align='c', size=fpt, color='muted', bold=False, where=self.where, name='delta-from')
        ah = tpt * 0.42 / 72
        shape_xml(ctx, slide, x0 + fw + g, y + H - tpt * 0.62 / 72, aw, ah, 'rightArrow',
                  fill_xml(('grad', 0, [(0, '9FDBFF', 30), (100, P_, 95)])), name='delta-arrow',
                  adj='<a:gd name="adj1" fmla="val 42000"/><a:gd name="adj2" fmla="val 70000"/>')
        draw_text(ctx, slide, x0 + fw + 2 * g + aw - 0.3, y, tw + 0.6, '**%s**' % self.s['to'], 'stat', align='c', size=tpt, where=self.where, name='delta-to')
        if self.s.get('from_label') or self.s.get('to_label'):
            ly = y + H + 0.08
            lw = w / 2 - 0.05
            for txt, cx_, nm in ((self.s.get('from_label'), x0 + fw / 2, 'delta-from-label'), (self.s.get('to_label'), x0 + fw + 2 * g + aw + tw / 2, 'delta-to-label')):
                if txt:
                    lx = min(max(cx_ - lw / 2, x), x + w - lw)
                    draw_text(ctx, slide, lx, ly, lw, txt, 'label', align='c', where=self.where, name=nm)


class Badge(Block):
    """a single icon badge, centred: {type: badge, icon: cloud, size: 0.8}"""
    def measure(self, w):
        return self.s.get('size', 0.8) * (1.3 if self.s.get('rings', False) else 1.0)

    def draw(self, slide, x, y, w, h):
        d = self.s.get('size', 0.8)
        badge(self.ctx, slide, x + w / 2, y + self.measure(w) / 2, d, self.s.get('icon'), tone=self.s.get('tone', 'solid'), rings=self.s.get('rings', False))


# ---------------------------------------------------------------- brand components (designer-made)
def load_component(ctx, name):
    """Clone a designer-made group from the brand's components.pptx.
    -> {'el': group xml without its text, 'aspect': w/h, 'zone': (fx, fy, fw, fh) of the text box}"""
    cache = ctx.__dict__.setdefault('_components', {})
    if name in cache:
        return cache[name]
    cj = os.path.join(ctx.bdir, 'components.json')
    if not os.path.exists(cj):
        raise LayoutError('brand has no components.json — use a native block instead of motif "%s"' % name)
    spec = json.load(open(cj, encoding='utf-8'))
    if name not in spec:
        raise LayoutError('component "%s" not in components.json (%s)' % (name, ', '.join(k for k in spec if k not in ('about', 'source'))))
    c = spec[name]
    from deckkit import walk
    z = zipfile.ZipFile(os.path.join(ctx.bdir, spec.get('source', 'components.pptx')))
    tree = etree.fromstring(z.read('ppt/slides/slide%d.xml' % c['slide']))
    grp = gbox = zbox = None
    for el, box, depth in walk(tree.getroottree()):
        nm = el.find('.//' + P + 'cNvPr')
        nm = nm.get('name') if nm is not None else ''
        if el.tag == P + 'grpSp' and nm == c['group'] and grp is None:
            grp, gbox = el, box
    for el, box, depth in walk(tree.getroottree()):
        nm = el.find('.//' + P + 'cNvPr')
        if nm is not None and nm.get('name') == c['zone'] and gbox and box and \
                gbox[0] - 10 <= box[0] <= gbox[0] + gbox[2] and gbox[1] - 10 <= box[1] <= gbox[1] + gbox[3]:
            zbox = box
            break
    if grp is None or zbox is None:
        raise LayoutError('component "%s": group "%s" or zone "%s" not found on slide %d' % (name, c['group'], c['zone'], c['slide']))
    g = copy.deepcopy(grp)
    for sp in list(g.iter(P + 'sp')):                     # the designer's sample text goes; the shapes stay
        if ''.join(t.text or '' for t in sp.iter(A + 't')).strip():
            sp.getparent().remove(sp)
    for cd in list(g.iter(P + 'custDataLst')):            # tags point at rels that do not travel with the clone
        cd.getparent().remove(cd)
    res = {'el': g, 'aspect': gbox[2] / gbox[3], 'spec': c,
           'zone': ((zbox[0] - gbox[0]) / gbox[2], (zbox[1] - gbox[1]) / gbox[3], zbox[2] / gbox[2], zbox[3] / gbox[3])}
    cache[name] = res
    return res


def place_component(ctx, slide, comp, x, y, w, h):
    el = copy.deepcopy(comp['el'])
    xf = el.find(P + 'grpSpPr').find(A + 'xfrm')
    xf.find(A + 'off').set('x', str(E(x))); xf.find(A + 'off').set('y', str(E(y)))
    xf.find(A + 'ext').set('cx', str(E(w))); xf.find(A + 'ext').set('cy', str(E(h)))
    add(slide, el)
    # make ids unique (new_id looks at the tree, so assign after insertion)
    used = set()
    for nv in slide.shapes._spTree.iter(P + 'cNvPr'):
        i = int(nv.get('id'))
        while i in used:
            i += 1
        nv.set('id', str(i)); used.add(i)


class Motif(Block):
    """Parallel points held by a designer-made brand component (bowl / bowl-flat / ring).
    {type: motif, motif: bowl, dir: h|v, size: 3.4, items: [{title, text}]}
    Titles go only inside the component's text zone (they must fit, or the build fails), so text and
    ornament can never overlap. A description goes inside the zone or below the component, as the
    component's designer intended (components.json › desc)."""
    def _comp(self):
        return load_component(self.ctx, self.s.get('motif', 'bowl'))

    def _geom(self, w):
        comp = self._comp(); c = comp['spec']
        n = len(self.s['items']); g = self.s.get('gap', 0.35)
        vert = self.s.get('dir', 'h') == 'v'
        cw = w if vert else (w - g * (n - 1)) / n
        cwid = min(cw, self.s.get('size', c.get('default_w', 3.0)))
        ch = cwid / comp['aspect']
        fx, fy, fw, fh = comp['zone']
        gy = c.get('zone_grow_y', 0)                    # some designer text boxes are tighter than the room they sit in
        fy, fh = fy - fh * gy / 2, fh * (1 + gy)
        zw, zh = fw * cwid, fh * ch
        cl = c.get('clearance_in', 0.12)                 # text keeps a measurable distance from rims and walls
        return comp, c, n, g, vert, cw, cwid, ch, (fx * cwid + cl, fy * ch, zw - 2 * cl, zh - cl)

    def _fit(self, w):
        """one title size and one description size for all items (the largest that fits every zone)."""
        comp, c, n, g, vert, cw, cwid, ch, zone = self._geom(w)
        zx, zy, zw, zh = zone
        inside = c.get('desc') == 'inside'
        drole = self.s.get('text_role', c.get('desc_role', 'body'))
        top = int(self.s.get('title_size', c.get('title_pt', 22)))
        # prefer titles on one line (only break where the author wrote \n); fall back to two lines
        passes = [(pt, None if any('\n' in str(it.get('title', '')) for it in self.s['items']) else 1) for pt in range(top, int(c.get('title_min', 16)) - 1, -1)]
        if c.get('title_max_lines', 2) >= 2:
            passes += [(pt, 2) for pt in range(top, int(c.get('title_min', 16)) - 1, -1)]
        for pt, ml in passes:
            ok = True; th = 0; dh = 0
            for it in self.s['items']:
                try:
                    t_ = fit_text(self.ctx, it['title'], 'h3', zw, where=self.where, size=pt, max_lines=ml or 2)[2] if it.get('title') else 0
                    d_ = fit_text(self.ctx, it['text'], drole, zw if inside else cw * 0.96, where=self.where)[2] if it.get('text') else 0
                except LayoutError:
                    ok = False; break
                if t_ + ((0.06 + d_) if inside and d_ else 0) > zh + 0.01:
                    ok = False; break
                th = max(th, t_); dh = max(dh, d_)
            if ok:
                self._ml = ml or 2
                return pt, th, dh
        raise LayoutError('%s: a title does not fit inside the %s (zone %.2fx%.2fin) — shorten it, give the motif more width (size), or use another motif'
                          % (self.where, self.s.get('motif', 'bowl'), zw, zh))

    def measure(self, w):
        comp, c, n, g, vert, cw, cwid, ch, zone = self._geom(w)
        pt, th, dh = self._fit(w)
        below = (0.22 + dh) if (c.get('desc') != 'inside' and dh) else 0
        if vert:
            return n * (ch + below) + g * (n - 1)
        return ch + below

    def draw(self, slide, x, y, w, h):
        ctx = self.ctx
        comp, c, n, g, vert, cw, cwid, ch, zone = self._geom(w)
        zx, zy, zw, zh = zone
        pt, th, dh = self._fit(w)
        inside = c.get('desc') == 'inside'
        drole = self.s.get('text_role', c.get('desc_role', 'body'))
        below = (0.22 + dh) if (not inside and dh) else 0
        tcol = self.s.get('title_color', c.get('title_color', 'primary'))
        for i, it in enumerate(self.s['items']):
            if vert:
                cx0 = x + (w - cwid) / 2; cy0 = y + i * (ch + below + g)
            else:
                cx0 = x + i * (cw + g) + (cw - cwid) / 2; cy0 = y
            place_component(ctx, slide, comp, cx0, cy0, cwid, ch)
            t_ = fit_text(ctx, it['title'], 'h3', zw, where=self.where, size=pt, max_lines=self._ml)[2] if it.get('title') else 0
            d_ = fit_text(ctx, it['text'], drole, zw, where=self.where)[2] if (inside and it.get('text')) else 0
            block = t_ + ((0.06 + d_) if d_ else 0)
            ty = cy0 + zy + (zh - block) / 2
            if it.get('title'):
                draw_text(ctx, slide, cx0 + zx, ty, zw, it['title'], 'h3', align='c', size=pt, color=tcol, emph=tcol, max_lines=self._ml, where=self.where, name='motif-title')
            if inside and it.get('text'):
                draw_text(ctx, slide, cx0 + zx, ty + t_ + 0.06, zw, it['text'], drole, align='c', where=self.where, name='motif-text',
                          color=c.get('desc_color', 'text'))
            if not inside and it.get('text'):
                draw_text(ctx, slide, x + (i * (cw + g) if not vert else 0) + (cw - cw * 0.96) / 2, cy0 + ch + 0.22, cw * 0.96 if not vert else w,
                          it['text'], drole, align='c', where=self.where, name='motif-text', color='text')


class Spacer(Block):
    def measure(self, w):
        return self.s.get('h', 0.3)


BLOCKS = {'rule': Rule, 'text': Text, 'head': Head, 'stat': Stat, 'stats': Stats, 'rings': Rings, 'list': ListBlock, 'table': Table,
          'bars': Bars, 'image': ImageBlock, 'keep': Keep, 'timeline': Timeline, 'arrow': Arrow, 'spacer': Spacer, 'flow': Flow, 'pedestal': Pedestal, 'logos': Logos, 'badge': Badge, 'delta': Delta, 'motif': Motif, 'cols': Cols}


def make_block(ctx, spec, where):
    t = spec.get('type', 'text')
    if t not in BLOCKS:
        raise LayoutError('%s: unknown block type %s' % (where, t))
    return BLOCKS[t](ctx, spec, where)


# ====================================================================== slide composition
def col_x(ctx, start, span):
    g = ctx.sys['grid']
    W = IN(ctx.SW) - 2 * g['margin_in']
    cw = (W - g['gutter_in'] * (g['columns'] - 1)) / g['columns']
    return g['margin_in'] + start * (cw + g['gutter_in']), span * cw + (span - 1) * g['gutter_in']


def compose_cells(ctx, slide, row, y, where, avail_h):
    """row: {h: auto|n|fill, cells: [{span, offset, panel, blocks:[...] or block:{}}]} -> height used."""
    cells = row['cells']
    pos = 0
    plan = []
    for ci, c in enumerate(cells):
        pos += c.get('offset', 0)
        span = c.get('span', 12 // len(cells))
        x, w = col_x(ctx, pos, span)
        pos += span
        pstyle = c.get('panel', row.get('panel', ctx.panel if c.get('panelled', False) else 'none'))
        pan = ctx.sys['panel'][pstyle]
        pad = pan['pad_in']
        blocks = [make_block(ctx, b, '%s cell%d' % (where, ci + 1)) for b in (c.get('blocks') or ([c['block']] if c.get('block') else []))]
        gap = c.get('gap', ctx.sys['space']['s'])
        heights = [b.measure(w - 2 * pad) for b in blocks]
        natural = sum(heights) + gap * max(0, len(blocks) - 1) + 2 * pad
        plan.append((c, x, w, pad, pan, pstyle, blocks, heights, gap, natural))
    if row.get('connector') == 'arrow' or row.get('dividers'):
        open_ = 0.22 if row.get('connector') == 'arrow' else 0.0
        if open_:
            n_ = len(plan)
            plan2 = []
            for k_, (c, x, w, pad, pan, pstyle, blocks, heights, gap, natural) in enumerate(plan):
                dl = open_ if k_ > 0 else 0; dr = open_ if k_ < n_ - 1 else 0
                w2 = w - dl - dr
                hs = [b.measure(w2 - 2 * pad) for b in blocks]
                plan2.append((c, x + dl, w2, pad, pan, pstyle, blocks, hs, gap, sum(hs) + gap * max(0, len(blocks) - 1) + 2 * pad))
            plan = plan2
    # parallel tables in one row: one header height, one bottom line
    tabs = [b for p in plan for b in p[6] if isinstance(b, Table)]
    if len(tabs) >= 2 and row.get('equal', True):
        # one alignment group: same type size, same header height, same note band, same bottom line
        pairs = [(t, p[2] - 2 * p[3]) for p in plan for t in p[6] if isinstance(t, Table)]
        cap = min(t.plan(w_)[0] for t, w_ in pairs)
        for t, w_ in pairs:
            t._pt_cap = cap
        hh_ = max(t.heads(w_) for t, w_ in pairs)
        nh_ = max(t.note_h(w_) for t, w_ in pairs)
        for t, w_ in pairs:
            t._head_h = hh_
            t._note_h = nh_
        # the tables themselves are equally tall (same top rule, same bottom rule, notes on one baseline);
        # whatever follows a table (a takeaway sentence) comes after that common line
        th_ = max(t.measure(w_) - nh_ for t, w_ in pairs)
        for t, w_ in pairs:
            t._min_h = th_
        plan = [(c, x, w, pad, pan, pstyle, blocks, [b.measure(w - 2 * pad) for b in blocks], gap,
                 sum(b.measure(w - 2 * pad) for b in blocks) + gap * max(0, len(blocks) - 1) + 2 * pad)
                for (c, x, w, pad, pan, pstyle, blocks, heights, gap, natural) in plan]
    rh = row.get('h', 'auto')
    if rh == 'auto':
        H = max(p[-1] for p in plan)
    elif rh == 'fill':
        H = avail_h
    else:
        H = float(rh)
    need = max(p[-1] for p in plan)
    if need > H + 0.02:
        k = max(range(len(plan)), key=lambda i: plan[i][-1])
        parts = ', '.join('%s %.2f' % (type(bl).__name__.lower(), hh) for bl, hh in zip(plan[k][6], plan[k][7]))
        raise LayoutError('%s: row needs %.2fin but only %.2fin is available; tallest is cell%d (%s) — cut words (L2), split the slide, or give the row more room' % (where, need, H, k + 1, parts))
    if row.get('connector') == 'arrow':          # A → B between adjacent cells: a quiet chevron in an opened gap
        for k_ in range(len(plan) - 1):
            x1 = plan[k_][1] + plan[k_][2]; x2 = plan[k_ + 1][1]
            ctx._connectors.append(((x1 + x2) / 2, y + H / 2))
    # balance: parallel modules in frames should weigh about the same; a module that leaves a hole
    # under itself next to a full neighbour reads as unfinished
    framed = [p for p in plan if p[5] != 'none' and p[0].get('valign', row.get('valign', 'top')) == 'top']
    if len(framed) >= 2 and not row.get('allow_imbalance'):
        nat = [p[-1] - 2 * p[3] for p in framed]
        hole = max(nat) - min(nat)
        if hole > 0.6 and min(nat) < 0.8 * max(nat):
            k = nat.index(min(nat))
            ctx.warnings.append('%s: 并列模块轻重不均——第 %d 个框下方空出约 %.1fin。给它补一句与邻框对应的话（补充结论或对照，交作者确认），或重排；确属如此写 allow_imbalance: true'
                                % (where, k + 1, hole))
    # text pressure is judged per column of the page (across rows) once the slide is built
    for p in plan:
        txt = [hh for b, hh in zip(p[6], p[7]) if isinstance(b, (Text, ListBlock)) and not (isinstance(b, Text) and b.s.get('role') in ('h3', 'note', 'label', 'caption'))]
        if txt:
            ctx.__dict__.setdefault('_textcols', []).append((p[1], p[2], len(txt), sum(txt)))
    if row.get('dividers'):                     # thin vertical hairlines between parallel cells
        hl_ = ctx.sys['rules']['hairline']
        for k_ in range(len(plan) - 1):
            gx = (plan[k_][1] + plan[k_][2] + plan[k_ + 1][1]) / 2
            rect(ctx, slide, E(gx - 0.005), E(y + H * 0.1), E(0.01), E(H * 0.8), fill=(hl_[0], hl_[2]), name='divider-v')
    for (c, x, w, pad, pan, pstyle, blocks, heights, gap, natural) in plan:
        if pstyle != 'none':
            rect(ctx, slide, E(x), E(y), E(w), E(H), fill=pan['fill'], line=pan['line'], radius=pan['radius_in'], shadow=pan['shadow'], name='panel')
        va = c.get('valign', row.get('valign', 'top'))
        yy = y + pad + ((H - natural) / 2 if va == 'middle' else (H - natural if va == 'bottom' else 0))
        for bi, (b, hh) in enumerate(zip(blocks, heights)):
            bh = hh if not isinstance(b, (Arrow,)) else H - 2 * pad
            if b.s.get('stretch') and isinstance(b, Table) and va == 'top':
                bh = hh + (H - natural)          # tables in a row end on the same line
                hh = bh
            b.draw(slide, x + pad, yy, w - 2 * pad, bh)
            yy += hh + gap
    return H


def title_width(ctx):
    """titles are centred and must stay clear of the logo: symmetric keep-out on both sides."""
    bx = getattr(ctx, 'logo_box', None) or ctx.brand['logo']['box_emu']
    g = ctx.sys['grid']
    s = ctx.sys['slots']
    if s['title_y'] >= (bx[1] + bx[3]) / 914400 + 0.02:      # the title sits below the logo: the full width is free
        return IN(ctx.SW) - 2 * g['margin_in']
    keep = (bx[0] + bx[2]) / 914400 + 0.45
    return IN(ctx.SW) - 2 * max(keep, g['margin_in'])


def title_block(ctx, slide, spec, where):
    s = ctx.sys['slots']
    g = ctx.sys['grid']
    W = IN(ctx.SW) - 2 * g['margin_in']
    TW = title_width(ctx)
    nl = spec['title'].count('\n') + 1                 # a deliberate two-line title (a couplet) keeps full weight
    th = s['title_h'] + (nl - 1) * lh(ctx.title_pt, 1.15)
    draw_text(ctx, slide, (IN(ctx.SW) - TW) / 2, s['title_y'], TW, spec['title'], 'title', align='c', h=th, anchor='ctr',
              where=where + ' title', size=ctx.title_pt, max_lines=nl, name='title')
    y = s['title_y'] + th
    if spec.get('subtitle'):
        y += s['subtitle_gap']
        pt, hh = draw_text(ctx, slide, g['margin_in'] + 0.4, y, W - 0.8, spec['subtitle'], 'subtitle', align='c', where=where + ' subtitle',
                           size=ctx.subtitle_pt, max_lines=2, name='subtitle')
        y += hh
    return y


def banner(ctx, slide, text, where):
    g = ctx.sys['grid']
    W = IN(ctx.SW) - 0.8                       # the bar is full-bleed; its text may use almost the whole width
    pt, lines, hh = fit_text(ctx, text, 'banner', W, where=where + ' conclusion', max_lines=2, size=getattr(ctx, 'banner_pt', None))
    bh = max(hh + 0.28, 0.7)
    top = IN(ctx.SH) - bh
    P_ = ctx.color('primary')
    rect(ctx, slide, 0, E(top), ctx.SW, E(bh), fill=('grad', 0, [(0, '0052C4', None), (100, P_, None)]) if ctx.theme == 'light' else P_, name='conclusion-bar')
    draw_text(ctx, slide, 0.4, top, W, text, 'banner', align='c', h=bh, anchor='ctr', where=where + ' conclusion',
              color='white', emph='white', size=pt, name='conclusion')
    return top


def build_slide(ctx, slide, spec, n):
    where = 'slide %d' % n
    lay = spec.get('layout', 'content')
    g = ctx.sys['grid']
    W = IN(ctx.SW) - 2 * g['margin_in']
    if lay in ('cover', 'statement'):
        photo = spec.get('photo')
        if photo:
            b, (pw, ph) = resolve_image(ctx, photo)
            sw, sh = IN(ctx.SW), IN(ctx.SH)
            ca = sw / sh; ia = pw / ph
            crop = ((1 - ca / ia) / 2, 0, (1 - ca / ia) / 2, 0) if ia > ca else (0, (1 - ia / ca) / 2, 0, (1 - ia / ca) / 2)
            add_picture(ctx, slide, b, 0, 0, ctx.SW, ctx.SH, crop=crop, name='photo')
            if pw * (1 - (crop[0] + crop[2] if crop else 0)) < 3000:     # full-bleed photos are seen on 4K walls
                ctx.todo.append('%s: 满版大图只有 %dpx 宽，大屏上会发虚——请换 ≥3840px 的原图' % (where, pw))
            if pw < 2400:
                ctx.warnings.append('%s: full-screen photo is only %dpx wide — it will look soft on a hall screen; ask for a >=3840px original' % (where, pw))
            lb = ctx.brand['logo']
            logo = os.path.join(ctx.bdir, lb['on_dark'] if spec.get('tone', 'dark') == 'dark' else lb['on_light'])
            bx = lb['box_emu']
            iw, ih = Image.open(logo).size
            add_picture(ctx, slide, open(logo, 'rb').read(), bx[0], bx[1], int(bx[3] * iw / ih), bx[3], name='logo')
        role = 'cover' if lay == 'cover' else 'statement'
        ty = spec.get('text_y', 1.15 if lay == 'cover' else 2.6)
        light = spec.get('tone', 'dark') == 'light'
        if photo and spec.get('scrim', not light):
            _, _, th = fit_text(ctx, spec['title'], role, W, where=where)
            rect(ctx, slide, 0, E(max(0, ty - 0.9)), ctx.SW, E(th + 1.8),
                 fill=('grad', 90, [(0, '000B1E', 0), (50, '000B1E', 55), (100, '000B1E', 0)]), name='scrim')
        pt, hh = draw_text(ctx, slide, g['margin_in'], ty, W, spec['title'], role, align='c', where=where,
                           color='title' if light else 'white', emph='primary' if light else 'white', name='title')
        if spec.get('meta'):
            my = spec.get('meta_y', 5.95)
            for i, m in enumerate(spec['meta']):
                draw_text(ctx, slide, g['margin_in'], my + i * 0.42, W, m, 'lead', align='c', size=18, where=where, color='white', name='meta')
        return
    if lay == 'original':
        clone_slide(ctx, slide, int(spec['src']))
        return
    if lay == 'question':
        draw_text(ctx, slide, g['margin_in'], spec.get('text_y', 3.2), W, spec['title'], 'cover', align='c', where=where,
                  color='primary', emph='title', name='question')
        return
    top = title_block(ctx, slide, spec, where) + ctx.sys['slots']['content_gap']
    bottom = ctx.sys['slots']['content_bottom']
    if spec.get('conclusion'):
        bottom = banner(ctx, slide, spec['conclusion'], where) - ctx.sys['slots']['banner_gap']
    if spec.get('note'):                    # page footnote / source: one slot, one style, every page
        if not str(spec['note']).startswith('注'):
            spec = dict(spec, note='注：' + str(spec['note']))
        npt, nl, nh_ = fit_text(ctx, spec['note'], 'note', W, where=where + ' note')
        ny = (bottom if spec.get('conclusion') else IN(ctx.SH) - 0.32) - nh_ + (0.12 if spec.get('conclusion') else 0)
        draw_text(ctx, slide, g['margin_in'], ny, W, spec['note'], 'note', where=where + ' note', name='page-note')
        bottom = min(bottom, ny - 0.15)
    rows = spec.get('rows', [])
    gap = max(spec.get('row_gap', ctx.sys['space']['m']), ctx.sys['space'].get('row_min', 0.2))
    # pass 1: natural heights
    fixed = 0.0
    nat = []
    for ri, row in enumerate(rows):
        if row.get('h', 'auto') == 'fill':
            nat.append(None)
        else:
            nat.append(None)
    y = top
    avail = bottom - top
    # measure auto rows to know how much 'fill' rows get
    autos = []
    for ri, row in enumerate(rows):
        if row.get('h', 'auto') == 'fill':
            autos.append(0)
            continue
        if row.get('h', 'auto') != 'auto':
            autos.append(float(row['h'])); continue
        # measure without drawing: compose on a scratch slide is costly; estimate via blocks
        hh = 0
        for c in row['cells']:
            span = c.get('span', 12 // len(row['cells']))
            _, w = col_x(ctx, 0, span)
            pan = ctx.sys['panel'][c.get('panel', row.get('panel', 'none'))]
            bl = [make_block(ctx, b, where) for b in (c.get('blocks') or ([c['block']] if c.get('block') else []))]
            hs = [b.measure(w - 2 * pan['pad_in']) for b in bl]
            hh = max(hh, sum(hs) + c.get('gap', ctx.sys['space']['s']) * max(0, len(bl) - 1) + 2 * pan['pad_in'])
        autos.append(hh)
    nfill = sum(1 for r in rows if r.get('h') == 'fill')
    used = sum(autos) + gap * max(0, len(rows) - 1)
    fill_h = (avail - used) / nfill if nfill else 0
    if used > avail + 0.02 and not nfill:
        raise LayoutError('%s: content needs %.2fin but the slide has %.2fin between title and bottom — split the slide or cut (L2)' % (where, used, avail))
    if spec.get('valign', 'top') == 'middle' and not nfill:
        y = top + (avail - used) * 0.42     # optical centre sits a little above the geometric one
    if spec.get('anchor_y') is not None:     # same-pattern pages share one start line
        y = max(top, float(spec['anchor_y']))
        if y + used > bottom + 0.02:
            raise LayoutError('%s: anchored at %.2fin the content runs %.2fin past the bottom' % (where, y, y + used - bottom))
    for ri, row in enumerate(rows):
        h_avail = fill_h if row.get('h') == 'fill' else autos[ri]
        r2 = dict(row)
        if row.get('h') == 'fill':
            r2['h'] = fill_h
        ctx._connectors = []
        if ri == 0:
            ctx._textcols = []
        H = compose_cells(ctx, slide, r2, y, '%s row%d' % (where, ri + 1), h_avail)
        for cx_, cy_ in ctx._connectors:      # drawn last, so they sit on top of both panels
            P_ = ctx.color('primary')
            rect(ctx, slide, E(cx_ - 0.13), E(cy_ - 0.24), E(0.26), E(0.48), fill=('grad', 0, [(0, P_, 12), (100, P_, 55)]),
                 geom='chevron', adj=[('adj', 42000)], name='connector')
        y += H + gap
    # text pressure: the same column of the page stacking several paragraphs reads as a wall
    cols_ = []
    for x_, w_, n_, h_ in getattr(ctx, '_textcols', []):
        for c_ in cols_:
            ov = min(c_[0] + c_[1], x_ + w_) - max(c_[0], x_)
            if ov > 0.6 * min(c_[1], w_):
                c_[2] += n_; c_[3] += h_; break
        else:
            cols_.append([x_, w_, n_, h_])
    for x_, w_, n_, h_ in cols_:
        if n_ >= 3 and h_ > 2.2 and w_ < IN(ctx.SW) * 0.75:
            ctx.warnings.append('%s: 文字压力大——同一栏叠了 %d 段文字（约 %.1fin 高）。总领的那段可以提成副标题，让图和数字占一窄栏、文字占宽栏，或把栏放宽' % (where, n_, h_))


# ====================================================================== deck
def prepare_base(story, story_dir, brand, bdir, theme, out_dir):
    src = os.path.join(story_dir, story['deck']['source'])
    d = Deck.unpack(src, os.path.join(out_dir, 'base.d'))
    if story['deck'].get('template', 'brand') == 'keep':      # the author's own template: masters stay as they are
        base = os.path.join(out_dir, 'base.pptx'); d.pack(base); return base
    T = brand[theme]
    swap_master_art(d, bg_image=os.path.join(bdir, T['background']), logo_image=os.path.join(bdir, brand['logo']['on_light' if theme == 'light' else 'on_dark']),
                    logo_box=tuple(brand['logo']['box_emu']))
    base = os.path.join(out_dir, 'base.pptx')
    d.pack(base)
    return base


def master_logo_box(prs):
    """the template's own logo: the smallest picture in the top fifth of the first master (x, y, w, h EMU)."""
    SW, SH = prs.slide_width, prs.slide_height
    pics = [sh for sh in prs.slide_master.shapes if sh.shape_type == 13 and sh.top < 0.2 * SH and sh.width * sh.height < 0.1 * SW * SH]
    if not pics:
        return None
    p = min(pics, key=lambda sh: sh.width * sh.height)
    return [p.left, p.top, p.width, p.height]


def clear_slides(prs):
    lst = prs.slides._sldIdLst
    for sid in list(lst):
        prs.part.drop_rel(sid.rId)
        lst.remove(sid)


def pick_layout(prs):
    best = None
    for lay in prs.slide_layouts:
        n = len(lay.placeholders)
        if best is None or n < best[0]:
            best = (n, lay)
    return best[1]


def deck_sizes(ctx, story):
    """one size per component across the whole deck: title, subtitle, conclusion banner."""
    g = ctx.sys['grid']
    W = title_width(ctx)
    br = ctx.role('banner')
    bans = [s['conclusion'] for s in story['slides'] if s.get('conclusion')]
    BW = IN(ctx.SW) - 0.8
    ctx.banner_pt = None
    for pt in range(int(br['pt']), int(br['min']) - 1, -1):
        try:
            if all(len(wrap(parse_rich(t), BW * 72, pt, bold=br['bold'])) <= 2 for t in bans):
                ctx.banner_pt = pt; break
        except LayoutError:
            pass
    if bans and ctx.banner_pt is None:
        raise LayoutError('a conclusion does not fit two lines at %gpt — shorten it (L2)' % br['min'])
    if bans:
        ctx.banner_h = max(len(wrap(parse_rich(t), BW * 72, ctx.banner_pt, bold=br['bold'])) for t in bans) * lh(ctx.banner_pt, br['line']) + 0.42
    if bans and ctx.banner_pt < br['pt']:
        worst = max(bans, key=lambda t: MEAS.width(t.replace('**', ''), br['pt']))
        ctx.warnings.append('conclusion banners set at %gpt deck-wide because of "%s…" — shorten it to get %gpt' % (ctx.banner_pt, worst[:16], br['pt']))
    tr = ctx.role('title')
    titles = [s['title'] for s in story['slides'] if s.get('layout', 'content') == 'content' and s.get('title')]
    for pt in range(int(tr['pt']), int(tr['min']) - 1, -1):
        if all(MEAS.width(ln.replace('**', ''), pt, True) <= W * 72 for t in titles for ln in t.split('\n')):
            ctx.title_pt = pt; break
    else:
        long = max(titles, key=lambda t: MEAS.width(t, tr['min'], True))
        raise LayoutError('title "%s" does not fit on one line even at %gpt — shorten it (L2) or split' % (long, tr['min']))
    sr = ctx.role('subtitle')
    subs = [s['subtitle'] for s in story['slides'] if s.get('subtitle')]
    W = IN(ctx.SW) - 2 * g['margin_in']
    for pt in range(int(sr['pt']), int(sr['min']) - 1, -1):
        ok = True
        for t in subs:
            try:
                if len(wrap(parse_rich(t), (W - 0.8) * 72, pt)) > 2:
                    ok = False
            except LayoutError:
                ok = False
        if ok:
            ctx.subtitle_pt = pt; break
    else:
        ctx.subtitle_pt = int(sr['min'])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('story'); ap.add_argument('--out', required=True); ap.add_argument('--only')
    a = ap.parse_args()
    story_dir = os.path.dirname(os.path.abspath(a.story))
    story = yaml.safe_load(open(a.story, encoding='utf-8'))
    D = story['deck']
    add_words(D.get('words'))
    bdir = os.path.join(SKILL, 'brands', D.get('brand', 'iflytek'))
    brand = json.load(open(os.path.join(bdir, 'brand.json'), encoding='utf-8'))
    sysd = json.load(open(os.path.join(SKILL, 'design', 'system.json'), encoding='utf-8'))
    sysd['slots'].update(D.get('slots', {}))          # a kept template may put its title lower (under its own logo)
    theme = D.get('theme', 'light')
    work = tempfile.mkdtemp(prefix='compose_')
    base = prepare_base(story, story_dir, brand, bdir, theme, work)
    prs = Presentation(base)
    src = Presentation(os.path.join(story_dir, D['source']))
    ctx = Ctx(sysd, brand, theme, D.get('scenario', 'default'), prs, src, story_dir, bdir)
    ctx.panel = D.get('panel', 'none')
    if D.get('template', 'brand') == 'keep':
        ctx.logo_box = master_logo_box(prs)
    deck_sizes(ctx, story)
    if not D.get('allow_separators'):
        ctx.errors.extend(smells(story))
    clear_slides(prs)
    layout = pick_layout(prs)
    only = set(int(x) for x in a.only.split(',')) if a.only else None
    for i, spec in enumerate(story['slides'], 1):
        if only and i not in only:
            continue
        lay_ = layout
        if spec.get('layout') == 'original':        # the page keeps its own layout too
            nm = src.slides[int(spec['src']) - 1].slide_layout.name
            lay_ = next((l for l in prs.slide_layouts if l.name == nm), layout)
        slide = prs.slides.add_slide(lay_)
        for ph in list(slide.placeholders):
            ph._element.getparent().remove(ph._element)
        try:
            build_slide(ctx, slide, spec, i)
        except LayoutError as e:
            ctx.errors.append(str(e))
    # house-style smells (brand pack): e.g. numbered markers where the house uses pedestals
    hs = brand.get('house_style', {})
    for i, spec in enumerate(story['slides'], 1):
        blob = json.dumps(spec, ensure_ascii=False)
        for mk in hs.get('avoid_markers', []):
            if '"marker": "%s"' % mk in blob:
                ctx.warnings.append('slide %d: marker "%s" — %s' % (i, mk, hs.get('parallel_points', '')))
    for w in ctx.warnings:
        print('WARN ', w)
    for t in ctx.todo:
        print('TODO ', t)
    for e in ctx.errors:
        print('ERROR', e)
    prs.save(a.out)
    print('%s — %d slides, title %gpt, subtitle %gpt, %d error(s), %d warning(s)' % (a.out, len(prs.slides._sldIdLst), ctx.title_pt, ctx.subtitle_pt, len(ctx.errors), len(ctx.warnings)))
    sys.exit(1 if ctx.errors else 0)


if __name__ == '__main__':
    main()
