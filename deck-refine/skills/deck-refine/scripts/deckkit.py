"""deckkit — small, dependable helpers for restyling an existing .pptx in place.

Design rule: the model makes every visual decision; these helpers only make the
mechanics correct (namespaces, element order, EMU maths, relationships, crops,
recolouring, z-order). Edit XML in place with lxml so untouched formatting survives.

Typical per-deck script:

    import sys; sys.path.insert(0, SCRIPTS_DIR)
    from deckkit import *
    d = Deck.unpack('in.pptx', 'work/out')          # fresh copy every run
    s = d.slide(2)                                   # lxml tree of ppt/slides/slide2.xml
    normalize_title(s, find(s, '文本框 1'), color='0F1423')
    ...
    d.save_all(); d.pack('out.pptx')
"""
import os, re, io, json, math, shutil, zipfile, copy
from lxml import etree
try:
    from PIL import Image
except ImportError:  # pragma: no cover
    Image = None

NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'rel': 'http://schemas.openxmlformats.org/package/2006/relationships',
    'ct': 'http://schemas.openxmlformats.org/package/2006/content-types',
}
A = '{%s}' % NS['a']; P = '{%s}' % NS['p']; R = '{%s}' % NS['r']; C = '{%s}' % NS['c']
REL = '{%s}' % NS['rel']
IMG_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
EMU_IN = 914400
TEXT_PR = (A + 'rPr', A + 'defRPr', A + 'endParaRPr')
FILL_TAGS = ('noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill')


# ------------------------------------------------------------------ units / xml
def E(inches):
    """inches -> EMU (int)."""
    return int(round(inches * EMU_IN))


def IN(emu):
    return emu / EMU_IN


def X(fragment):
    """Parse an XML fragment that uses a:/p:/r:/c: prefixes and return its first element."""
    root = etree.fromstring('<root xmlns:a="%s" xmlns:p="%s" xmlns:r="%s" xmlns:c="%s">%s</root>'
                            % (NS['a'], NS['p'], NS['r'], NS['c'], fragment))
    return root[0]


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


# ------------------------------------------------------------------ package
class Deck:
    """An unpacked .pptx. Trees are cached; call save_all() before pack()."""

    def __init__(self, root):
        self.root = root
        self._trees = {}

    @classmethod
    def unpack(cls, pptx, out_dir):
        if os.path.exists(out_dir):
            shutil.rmtree(out_dir)
        zipfile.ZipFile(pptx).extractall(out_dir)
        return cls(out_dir)

    def path(self, part):
        return os.path.join(self.root, part.lstrip('/'))

    def tree(self, part):
        if part not in self._trees:
            self._trees[part] = etree.parse(self.path(part))
        return self._trees[part]

    def slide(self, n):
        return self.tree('ppt/slides/slide%d.xml' % n)

    def slide_numbers(self):
        """Slide file numbers in presentation order."""
        pres = self.tree('ppt/presentation.xml').getroot()
        rels = self.rels('ppt/presentation.xml')
        out = []
        for sid in pres.iter(P + 'sldId'):
            tgt = rels[sid.get(R + 'id')]
            out.append(int(re.findall(r'(\d+)\.xml$', tgt)[0]))
        return out

    def rels_path(self, part):
        d, f = os.path.split(part)
        return os.path.join(d, '_rels', f + '.rels')

    def rels(self, part):
        """{rId: target} for a part (targets as written, usually relative)."""
        rp = self.path(self.rels_path(part))
        if not os.path.exists(rp):
            return {}
        return {r.get('Id'): r.get('Target') for r in etree.parse(rp).getroot()}

    def resolve(self, part, target):
        """Relative relationship target -> package part path."""
        if target.startswith('/'):
            return target.lstrip('/')
        return os.path.normpath(os.path.join(os.path.dirname(part), target)).replace('\\', '/')

    def add_rel(self, part, target, typ=IMG_REL):
        rp = self.path(self.rels_path(part))
        t = etree.parse(rp)
        ids = {r.get('Id') for r in t.getroot()}
        k = 1
        while 'rId%d' % k in ids:
            k += 1
        el = etree.SubElement(t.getroot(), REL + 'Relationship', Id='rId%d' % k, Type=typ, Target=target)
        t.write(rp, xml_declaration=True, encoding='UTF-8', standalone=True)
        return 'rId%d' % k

    def set_rel_target(self, part, old_target, new_target):
        rp = self.path(self.rels_path(part))
        t = etree.parse(rp)
        n = 0
        for r in t.getroot():
            if r.get('Target') == old_target:
                r.set('Target', new_target); n += 1
        if not n:
            raise KeyError('%s has no relationship to %s' % (part, old_target))
        t.write(rp, xml_declaration=True, encoding='UTF-8', standalone=True)

    def add_media(self, src_file, name=None):
        """Copy a file into ppt/media and make sure its extension has a content type. Returns '../media/<name>'."""
        name = name or os.path.basename(src_file)
        shutil.copy(src_file, self.path('ppt/media/' + name))
        ext = name.rsplit('.', 1)[-1].lower()
        ctp = self.path('[Content_Types].xml')
        t = etree.parse(ctp)
        exts = {d.get('Extension').lower() for d in t.getroot().iter('{%s}Default' % NS['ct'])}
        if ext not in exts:
            mime = {'png': 'image/png', 'jpg': 'image/jpeg', 'jpeg': 'image/jpeg', 'gif': 'image/gif',
                    'svg': 'image/svg+xml', 'emf': 'image/x-emf', 'wmf': 'image/x-wmf'}[ext]
            el = etree.Element('{%s}Default' % NS['ct'], Extension=ext, ContentType=mime)
            t.getroot().insert(0, el)
            t.write(ctp, xml_declaration=True, encoding='UTF-8', standalone=True)
        return '../media/' + name

    def image_of(self, part, pic):
        """Absolute path of the image a p:pic shows."""
        blip = pic.find('.//' + A + 'blip')
        tgt = self.rels(part)[blip.get(R + 'embed')]
        return self.path(self.resolve(part, tgt))

    def save(self, part):
        self._trees[part].write(self.path(part), xml_declaration=True, encoding='UTF-8', standalone=True)

    def save_all(self):
        for part in list(self._trees):
            self.save(part)

    def prune(self):
        """Delete parts no relationship reaches any more (e.g. a replaced background image)
        and drop their content-type overrides. Returns the removed part names."""
        live = reachable_parts(self.root)
        gone = []
        for d, _, files in os.walk(self.root):
            for f in files:
                rel = os.path.relpath(os.path.join(d, f), self.root).replace('\\', '/')
                if rel == '[Content_Types].xml' or rel.startswith('_rels/') or '/_rels/' in rel:
                    continue
                if rel not in live:
                    os.remove(os.path.join(d, f)); gone.append(rel)
        for d, _, files in os.walk(self.root):
            if os.path.basename(d) == '_rels':
                for f in files:
                    if f != '.rels' and not os.path.exists(os.path.join(os.path.dirname(d), f[:-5])):
                        os.remove(os.path.join(d, f))
        ctp = self.path('[Content_Types].xml')
        ct = etree.parse(ctp)
        for o in list(ct.getroot().iter('{%s}Override' % NS['ct'])):
            if not os.path.exists(self.path(o.get('PartName'))):
                ct.getroot().remove(o)
        ct.write(ctp, xml_declaration=True, encoding='UTF-8', standalone=True)
        return gone

    def pack(self, out_pptx, prune=True):
        self.save_all()
        if prune:
            self.prune()
        if os.path.exists(out_pptx):
            os.remove(out_pptx)
        with zipfile.ZipFile(out_pptx, 'w', zipfile.ZIP_DEFLATED) as z:
            ct = os.path.join(self.root, '[Content_Types].xml')
            z.write(ct, '[Content_Types].xml')       # must come first
            for d, _, files in os.walk(self.root):
                for f in sorted(files):
                    full = os.path.join(d, f)
                    arc = os.path.relpath(full, self.root).replace('\\', '/')
                    if arc != '[Content_Types].xml':
                        z.write(full, arc)
        return out_pptx


def reachable_parts(root):
    """All package parts reachable from _rels/.rels through internal relationships."""
    seen = set(); stack = ['']
    while stack:
        part = stack.pop()
        d, f = os.path.split(part)
        rp = os.path.join(root, d, '_rels', f + '.rels') if part else os.path.join(root, '_rels', '.rels')
        if not os.path.exists(rp):
            continue
        for r in etree.parse(rp).getroot():
            if r.get('TargetMode') == 'External':
                continue
            t = r.get('Target')
            tgt = t.lstrip('/') if t.startswith('/') else os.path.normpath(os.path.join(d, t)).replace('\\', '/')
            if tgt not in seen and os.path.exists(os.path.join(root, tgt)):
                seen.add(tgt); stack.append(tgt)
    return seen


# ------------------------------------------------------------------ finding shapes
SHAPE_TAGS = (P + 'sp', P + 'pic', P + 'graphicFrame', P + 'grpSp', P + 'cxnSp')


def cnv(el):
    return el.find('./*/' + P + 'cNvPr')


def name_of(el):
    c = cnv(el)
    return c.get('name') if c is not None else ''


def find(tree, name, nth=0):
    """Shape (sp/pic/graphicFrame/grpSp/cxnSp) by its selection-pane name."""
    hits = [el for el in tree.getroot().iter(*SHAPE_TAGS) if name_of(el) == name]
    if len(hits) <= nth:
        raise KeyError('no shape named %r' % name)
    return hits[nth]


def find_text(tree, needle):
    """First text-bearing shape whose text contains needle."""
    for el in tree.getroot().iter(P + 'sp', P + 'graphicFrame'):
        if needle in text_of(el):
            return el
    raise KeyError('no shape containing %r' % needle)


def text_of(el):
    return ''.join(t.text or '' for t in el.iter(A + 't'))


def sp_tree(tree):
    return tree.getroot().find('.//' + P + 'spTree')


def next_id(tree):
    ids = [int(c.get('id')) for c in tree.getroot().iter(P + 'cNvPr') if c.get('id', '').isdigit()]
    return max(ids + [1]) + 1


def remove(el):
    el.getparent().remove(el)


# ------------------------------------------------------------------ geometry
def xfrm_of(el):
    if el.tag == P + 'graphicFrame':
        return el.find(P + 'xfrm')
    if el.tag == P + 'grpSp':
        return el.find(P + 'grpSpPr/' + A + 'xfrm')
    return el.find('./' + P + 'spPr/' + A + 'xfrm')


def get_box(el):
    xf = xfrm_of(el)
    if xf is None or xf.find(A + 'off') is None:
        return None
    o, e = xf.find(A + 'off'), xf.find(A + 'ext')
    return int(o.get('x')), int(o.get('y')), int(e.get('cx')), int(e.get('cy'))


def set_box(el, x, y, w, h):
    """Position in EMU. For groups this moves/scales the group frame (children follow)."""
    xf = xfrm_of(el)
    xf.find(A + 'off').set('x', str(int(x))); xf.find(A + 'off').set('y', str(int(y)))
    xf.find(A + 'ext').set('cx', str(int(w))); xf.find(A + 'ext').set('cy', str(int(h)))


def walk(tree):
    """Yield (element, (x, y, w, h) in slide EMU, depth) for every shape, in drawing order,
    with group-child coordinates transformed into slide space."""
    def rec(parent, tf, depth):
        for el in parent:
            if el.tag not in SHAPE_TAGS:
                continue
            b = get_box(el)
            if b is None:
                box = None
            else:
                x, y, w, h = b
                box = (tf[0] + (x - tf[2]) * tf[4], tf[1] + (y - tf[3]) * tf[5], w * tf[4], h * tf[5])
            yield el, box, depth
            if el.tag == P + 'grpSp' and box is not None:
                xf = xfrm_of(el)
                ch_o, ch_e = xf.find(A + 'chOff'), xf.find(A + 'chExt')
                cx, cy = int(ch_e.get('cx')) or 1, int(ch_e.get('cy')) or 1
                ntf = (box[0], box[1], int(ch_o.get('x')), int(ch_o.get('y')), box[2] / cx, box[3] / cy)
                yield from rec(el, ntf, depth + 1)
    yield from rec(sp_tree(tree), (0, 0, 0, 0, 1.0, 1.0), 0)


# ------------------------------------------------------------------ colour / text runs
def runs(el):
    """All run property elements (rPr, defRPr, endParaRPr) under el."""
    return [r for r in el.iter(*TEXT_PR)]


def run_color(rpr):
    """'RRGGBB', 'scheme:<name>' or None (inherits)."""
    if rpr is None:
        return None
    sf = rpr.find(A + 'solidFill')
    if sf is None:
        return None
    c = sf[0] if len(sf) else None
    if c is None:
        return None
    if c.tag == A + 'srgbClr':
        return c.get('val').upper()
    if c.tag == A + 'schemeClr':
        return 'scheme:' + c.get('val')
    return None


def solid(hexclr, alpha=None):
    a = '<a:alpha val="%d"/>' % alpha if alpha is not None else ''
    return X('<a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill>' % (hexclr, a))


def set_run_fill(rpr, hexclr, alpha=None):
    """Set text colour on rPr/defRPr/endParaRPr, keeping schema order (ln before fill)."""
    for tag in FILL_TAGS:
        for f in rpr.findall(A + tag):
            rpr.remove(f)
    f = solid(hexclr, alpha)
    ln = rpr.find(A + 'ln')
    if ln is not None:
        ln.addnext(f)
    else:
        rpr.insert(0, f)


def set_runs(el, color=None, sz=None, b=None, i=None, font=None, where=None):
    """Bulk-set run properties under el. sz in pt (float ok). where(rpr)->bool filters."""
    for rpr in runs(el):
        if where and not where(rpr):
            continue
        if sz is not None:
            rpr.set('sz', str(int(round(sz * 100))))
        if b is not None:
            rpr.set('b', '1' if b else '0')
        if i is not None:
            rpr.set('i', '1' if i else '0')
        if color is not None:
            set_run_fill(rpr, color)
        if font is not None:
            set_font(rpr, font)


def set_font(rpr, latin, ea=None):
    """Set latin + east-asian typeface on a run (order: ...fill, effect, highlight, latin, ea, cs, sym)."""
    ea = ea or latin
    for tag in ('latin', 'ea'):
        for f in rpr.findall(A + tag):
            rpr.remove(f)
    lat = etree.Element(A + 'latin', typeface=latin)
    eae = etree.Element(A + 'ea', typeface=ea)
    anchor = None
    for tag in ('cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'):
        anchor = rpr.find(A + tag)
        if anchor is not None:
            break
    if anchor is not None:
        anchor.addprevious(lat); anchor.addprevious(eae)
    else:
        rpr.append(lat); rpr.append(eae)


def replace_fonts(tree, mapping):
    """Swap typefaces everywhere in a part, e.g. {'苹方 特粗': '微软雅黑', 'Heiti TC': '微软雅黑'}."""
    n = 0
    for el in tree.getroot().iter(A + 'latin', A + 'ea', A + 'cs'):
        tf = el.get('typeface')
        if tf in mapping:
            el.set('typeface', mapping[tf]); n += 1
            for k in ('panose', 'pitchFamily', 'charset'):
                el.attrib.pop(k, None)
    return n


# ------------------------------------------------------------------ text bodies
def body_pr(sp):
    return sp.find('.//' + A + 'bodyPr')


def set_body(sp, anchor=None, wrap=None, insets=None, autofit=None):
    """insets: (l, t, r, b) EMU. autofit: 'none'|'shape'|'norm'."""
    bp = body_pr(sp)
    if anchor:
        bp.set('anchor', anchor)
    if wrap:
        bp.set('wrap', wrap)
    if insets is not None:
        for k, v in zip(('lIns', 'tIns', 'rIns', 'bIns'), insets):
            bp.set(k, str(int(v)))
    if autofit:
        for tag in ('noAutofit', 'spAutoFit', 'normAutofit'):
            for f in bp.findall(A + tag):
                bp.remove(f)
        tag = {'none': 'noAutofit', 'shape': 'spAutoFit', 'norm': 'normAutofit'}[autofit]
        ext = bp.find(A + 'extLst')
        el = etree.Element(A + tag)
        if ext is not None:
            ext.addprevious(el)
        else:
            # after prstTxWarp if present, else first child position that keeps schema order
            bp.insert(len([c for c in bp if c.tag == A + 'prstTxWarp']), el)


def set_paras(sp, algn=None, line=None, before=None, after=None):
    """algn l|ctr|r|just; line spacing as percent (100 = single); before/after in pt."""
    for p in sp.iter(A + 'p'):
        ppr = p.find(A + 'pPr')
        if ppr is None:
            ppr = etree.Element(A + 'pPr'); p.insert(0, ppr)
        if algn:
            ppr.set('algn', algn)
        for val, tag, inner in ((line, 'lnSpc', 'spcPct'), (before, 'spcBef', 'spcPts'), (after, 'spcAft', 'spcPts')):
            if val is None:
                continue
            old = ppr.find(A + tag)
            if old is not None:
                ppr.remove(old)
            v = int(val * 1000) if inner == 'spcPct' else int(val * 100)
            el = X('<a:%s><a:%s val="%d"/></a:%s>' % (tag, inner, v, tag))
            # schema order inside pPr: lnSpc, spcBef, spcAft, bu*, tabLst, defRPr, extLst
            order = ['lnSpc', 'spcBef', 'spcAft']
            idx = 0
            for i, ch in enumerate(ppr):
                if etree.QName(ch).localname in order[:order.index(tag)]:
                    idx = i + 1
            ppr.insert(idx, el)


def drop_empty_paras(sp, keep_first=True):
    body = sp.find('.//' + P + 'txBody')
    if body is None:
        body = sp.find('.//' + A + 'txBody')
    if body is None:
        return
    ps = body.findall(A + 'p')
    for p in ps[1 if keep_first else 0:]:
        if not text_of(p).strip() and len(body.findall(A + 'p')) > 1:
            body.remove(p)


def normalize_title(tree, sp, color, sz=32, y=E(0.79), h=E(0.63), x=0, w=None, algn='ctr', bold=True, font=None):
    """Put a slide title in the deck-wide title slot: same box, size, colour, alignment on every slide."""
    w = w if w is not None else slide_size(tree)[0] - x
    set_box(sp, x, y, w, h)
    drop_empty_paras(sp)
    set_paras(sp, algn=algn)
    set_runs(sp, color=color, sz=sz, b=bold, i=False, font=font)
    set_body(sp, anchor='ctr', wrap='square')


_SLIDE_SIZE = {}


def slide_size(tree_or_deck=None):
    """(cx, cy) EMU. Pass a Deck once to cache; defaults to 16:9 13.333x7.5in."""
    if isinstance(tree_or_deck, Deck):
        pres = tree_or_deck.tree('ppt/presentation.xml').getroot().find(P + 'sldSz')
        _SLIDE_SIZE['v'] = (int(pres.get('cx')), int(pres.get('cy')))
    return _SLIDE_SIZE.get('v', (12192000, 6858000))


# ------------------------------------------------------------------ building blocks
def textbox(tree, x, y, w, h, paras, name='text', anchor='t', algn='l', font='微软雅黑', line=100, insets=(0, 0, 0, 0)):
    """New text box. paras = [[(text, size_pt, bold, 'RRGGBB'), ...], ...]  -> element (not yet inserted)."""
    ps = []
    for prs in paras:
        rs = ''
        for t, sz, b, col in prs:
            sp_attr = ' xml:space="preserve"' if t != t.strip() else ''
            rs += ('<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d" b="%d" dirty="0"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
                   '<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr><a:t%s>%s</a:t></a:r>'
                   % (int(sz * 100), 1 if b else 0, col, font, font, sp_attr, esc(t)))
        ps.append('<a:p><a:pPr algn="%s"><a:lnSpc><a:spcPct val="%d"/></a:lnSpc></a:pPr>%s</a:p>' % (algn, line * 1000, rs))
    return X(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
              '<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" rtlCol="0" anchor="%s"><a:noAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>')
             % (next_id(tree), esc(name), x, y, w, h, insets[0], insets[1], insets[2], insets[3], anchor, ''.join(ps)))


def fill_xml(fill):
    """fill: None | 'RRGGBB' | ('RRGGBB', alpha%) | ('grad', angle_deg, [(pos%, 'RRGGBB', alpha%|None), ...])"""
    if fill is None:
        return '<a:noFill/>'
    if isinstance(fill, str):
        return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % fill
    if fill[0] == 'grad':
        _, ang, stops = fill
        gs = ''.join('<a:gs pos="%d"><a:srgbClr val="%s">%s</a:srgbClr></a:gs>'
                     % (pos * 1000, c, '<a:alpha val="%d"/>' % (al * 1000) if al is not None else '') for pos, c, al in stops)
        return '<a:gradFill rotWithShape="1"><a:gsLst>%s</a:gsLst><a:lin ang="%d" scaled="0"/></a:gradFill>' % (gs, ang * 60000)
    c, al = fill
    return '<a:solidFill><a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:solidFill>' % (c, al * 1000)


def shadow_xml(shadow):
    """shadow: None | dict(blur=pt, dist=pt, dir=deg, color='RRGGBB', alpha=%)."""
    if not shadow:
        return ''
    s = dict(blur=24, dist=5, dir=90, color='1E3A66', alpha=12)
    s.update(shadow)
    return ('<a:effectLst><a:outerShdw blurRad="%d" dist="%d" dir="%d" algn="t" rotWithShape="0"><a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:outerShdw></a:effectLst>'
            % (s['blur'] * 12700, s['dist'] * 12700, s['dir'] * 60000, s['color'], s['alpha'] * 1000))


def line_xml(line):
    """line: None | ('RRGGBB', width_pt) | ('RRGGBB', width_pt, alpha%)"""
    if not line:
        return '<a:ln><a:noFill/></a:ln>'
    c, wpt = line[0], line[1]
    a = '<a:alpha val="%d"/>' % (line[2] * 1000) if len(line) > 2 and line[2] is not None else ''
    return '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s">%s</a:srgbClr></a:solidFill></a:ln>' % (int(wpt * 12700), c, a)


def shape(tree, x, y, w, h, fill=None, line=None, radius=None, shadow=None, name='shape', geom=None):
    """Plain/rounded rectangle (no text). radius in inches -> roundRect with the right adj."""
    if geom is None:
        geom = 'roundRect' if radius else 'rect'
    av = ''
    if geom == 'roundRect' and radius:
        av = '<a:gd name="adj" fmla="val %d"/>' % min(50000, int(E(radius) / max(1, min(w, h)) * 100000))
    return X(('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>%s%s%s</p:spPr>'
              '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p></p:txBody></p:sp>')
             % (next_id(tree), esc(name), x, y, w, h, geom, av, fill_xml(fill), line_xml(line), shadow_xml(shadow)))


def picture(tree, rid, x, y, w, h, name='picture', radius=None, shadow=None):
    geom = 'roundRect' if radius else 'rect'
    av = '<a:gd name="adj" fmla="val %d"/>' % int(E(radius) / max(1, min(w, h)) * 100000) if radius else ''
    return X(('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
              '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
              '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>%s</p:spPr></p:pic>')
             % (next_id(tree), esc(name), rid, x, y, w, h, geom, av, shadow_xml(shadow)))


def insert(tree, el, before=None, after=None, back=False):
    """Insert a new element into the slide's spTree: on top (default), at the back, or next to another shape."""
    st = sp_tree(tree)
    if before is not None:
        before.addprevious(el)
    elif after is not None:
        after.addnext(el)
    elif back:
        st.find(P + 'grpSpPr').addnext(el)
    else:
        st.append(el)
    return el


def style_shape(el, fill=False, line=False, radius=None, shadow=False):
    """Restyle an existing sp/pic. Pass None to clear a property; leave False to keep it."""
    spPr = el.find(P + 'spPr')
    if fill is not False:
        for tag in FILL_TAGS:
            for f in spPr.findall(A + tag):
                spPr.remove(f)
        anchor = spPr.find(A + 'prstGeom') if spPr.find(A + 'prstGeom') is not None else spPr.find(A + 'custGeom')
        anchor.addnext(X(fill_xml(fill)))
    if line is not False:
        for f in spPr.findall(A + 'ln'):
            spPr.remove(f)
        new = X(line_xml(line))
        after = None
        for tag in FILL_TAGS:
            if spPr.find(A + tag) is not None:
                after = spPr.find(A + tag)
        (after if after is not None else (spPr.find(A + 'prstGeom') if spPr.find(A + 'prstGeom') is not None else spPr.find(A + 'custGeom'))).addnext(new)
    if radius is not None:
        g = spPr.find(A + 'prstGeom')
        g.set('prst', 'roundRect')
        av = g.find(A + 'avLst')
        for c in list(av):
            av.remove(c)
        b = get_box(el)
        etree.SubElement(av, A + 'gd', name='adj', fmla='val %d' % min(50000, int(E(radius) / max(1, min(b[2], b[3])) * 100000)))
    if shadow is not False:
        for f in spPr.findall(A + 'effectLst'):
            spPr.remove(f)
        if shadow:
            eff = X(shadow_xml(shadow))
            ln = spPr.find(A + 'ln')
            if ln is not None:
                ln.addnext(eff)
            else:
                spPr.append(eff)


# ------------------------------------------------------------------ pictures
def cover_crop(deck, part, pic, w, h):
    """Resize a picture to w x h EMU and crop (centered) so it fills without distortion."""
    im = Image.open(deck.image_of(part, pic))
    ia = im.size[0] / im.size[1]
    ca = w / h
    bf = pic.find(P + 'blipFill')
    old = bf.find(A + 'srcRect')
    if old is not None:
        bf.remove(old)
    src = etree.Element(A + 'srcRect')
    if ia > ca:
        c = int((1 - ca / ia) / 2 * 100000); src.set('l', str(c)); src.set('r', str(c))
    else:
        c = int((1 - ia / ca) / 2 * 100000); src.set('t', str(c)); src.set('b', str(c))
    bf.find(A + 'blip').addnext(src)
    b = get_box(pic)
    set_box(pic, b[0], b[1], w, h)


def tone_image(src, dst, mode='dark', color=(14, 52, 81), mid=(122, 138, 163), crop_alpha=True, crop_left=0.0):
    """Recolour a white/light monochrome logo for a light background (mode='dark') or the reverse
    (mode='white'). Keeps alpha. Returns (w, h) px of the result."""
    im = Image.open(src).convert('RGBA')
    if crop_left:
        im = im.crop((int(im.size[0] * crop_left), 0, im.size[0], im.size[1]))
    if crop_alpha and im.split()[3].getbbox():
        im = im.crop(im.split()[3].getbbox())
    px = im.load()
    for yy in range(im.size[1]):
        for xx in range(im.size[0]):
            r, g, b, a = px[xx, yy]
            if not a:
                continue
            L = (0.299 * r + 0.587 * g + 0.114 * b) / 255
            if mode == 'dark':
                k = max(0.0, min(1.0, (L - 0.55) / 0.45))
                px[xx, yy] = tuple(int(mid[i] * (1 - k) + color[i] * k) for i in range(3)) + (a,)
            else:
                px[xx, yy] = (255, 255, 255, a)
    im.save(dst)
    return im.size


def image_luma(path, box=None, coverage=False):
    """Mean colour (r, g, b) of an image or of a fractional box (l, t, r, b in 0..1), counting only
    opaque pixels. With coverage=True returns ((r, g, b), opaque_fraction)."""
    im = Image.open(path).convert('RGBA')
    if box:
        W, H = im.size
        im = im.crop((int(box[0] * W), int(box[1] * H), max(int(box[2] * W), int(box[0] * W) + 1), max(int(box[3] * H), int(box[1] * H) + 1)))
    im = im.resize((32, 32))
    px = list(im.get_flattened_data()) if hasattr(im, 'get_flattened_data') else list(im.getdata())
    op = [p for p in px if p[3] > 128]
    if not op:
        return ((255, 255, 255), 0.0) if coverage else (255, 255, 255)
    rgb = tuple(sum(p[i] for p in op) / len(op) for i in range(3))
    return (rgb, len(op) / len(px)) if coverage else rgb


# ------------------------------------------------------------------ tables
def ln_xml(tag, clr=None, w=None):
    """Table cell border; called as ln_xml('lnB', 'RRGGBB', pt)."""
    if not w or not clr:
        return '<a:%s w="0"><a:noFill/></a:%s>' % (tag, tag)
    return '<a:%s w="%d" cap="flat" cmpd="sng"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:prstDash val="solid"/></a:%s>' % (tag, int(w * 12700), clr, tag)


def style_table(frame, header_fill=None, header_color='FFFFFF', header_size=None, header_bold=True,
                body_fill=None, band_fill=None, hl_col=None, hl_fill=None, hl_header_fill=None,
                hl_color=None, hl_bold=True, label_cols=(0,), label_color='1F2937', category_color=None,
                value_color='3B4556', color_map=None, inner=('E3EAF3', 0.5), group=('A9CCEE', 0.75),
                bottom=('0098F2', 1.0), top=None, header_rule=None, vlines_header=('FFFFFF', 1.0),
                header_h=None, row_h=None, label_indent=0.14, font=None):
    """Restyle a table graphicFrame in one pass. Colours 'RRGGBB'; lines ('RRGGBB', pt) or None.
    color_map remaps existing run colours (e.g. {'1890FF': '0A84E0'}) — use it to keep colour *meaning*.
    Rows that start a new merged first-column group get the `group` rule; others get `inner`.
    Returns (x, y, w, h) EMU of the table after row heights are applied."""
    tbl = frame.find('.//' + A + 'tbl')
    tblPr = tbl.find(A + 'tblPr')
    for k in ('firstRow', 'bandRow', 'firstCol', 'lastRow', 'lastCol', 'bandCol'):
        tblPr.attrib.pop(k, None)
    rows = tbl.findall(A + 'tr')
    cols = [int(c.get('w')) for c in tbl.find(A + 'tblGrid').findall(A + 'gridCol')]
    n = len(rows)
    starts = {ri for ri, tr in enumerate(rows) if ri > 1 and tr.findall(A + 'tc')[0].get('rowSpan')}
    edges = {}
    for ri in range(n + 1):
        if ri == 0:
            edges[ri] = top
        elif ri == 1:
            edges[ri] = header_rule
        elif ri == n:
            edges[ri] = bottom
        elif ri in starts:
            edges[ri] = group
        else:
            edges[ri] = inner
    color_map = {k.upper(): v for k, v in (color_map or {}).items()}
    for ri, tr in enumerate(rows):
        if ri == 0 and header_h:
            tr.set('h', str(int(header_h)))
        elif ri > 0 and row_h:
            tr.set('h', str(int(row_h)))
        for ci, tc in enumerate(tr.findall(A + 'tc')):
            tcpr = tc.find(A + 'tcPr')
            if tcpr is None:
                tcpr = etree.SubElement(tc, A + 'tcPr')
            drop = {A + t for t in ('lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr') + FILL_TAGS}
            keep = [c for c in tcpr if c.tag not in drop]
            for c in list(tcpr):
                tcpr.remove(c)
            is_label = ci in label_cols
            tcpr.set('marL', str(E(label_indent) if is_label else 0)); tcpr.set('marR', '0')
            tcpr.set('marT', '0'); tcpr.set('marB', '0'); tcpr.set('anchor', 'ctr')
            et, eb = edges[ri], edges[ri + 1]
            if tc.get('rowSpan'):
                eb = edges[min(n, ri + int(tc.get('rowSpan')))]
            v = vlines_header if ri == 0 else None
            for s in (ln_xml('lnL', *(v or ())), ln_xml('lnR', *(v or ())),
                      ln_xml('lnT', *(et or ())), ln_xml('lnB', *(eb or ()))):
                tcpr.append(X(s))
            for c in keep:
                tcpr.append(c)
            if ri == 0:
                f = (hl_header_fill if (ci == hl_col and hl_header_fill) else header_fill)
            elif ci == hl_col and hl_fill:
                f = hl_fill
            elif band_fill and ri % 2 == 0:
                f = band_fill
            else:
                f = body_fill
            tcpr.append(X(fill_xml(f)))
            for p in tc.iter(A + 'p'):
                ppr = p.find(A + 'pPr')
                if ppr is None:
                    ppr = etree.Element(A + 'pPr'); p.insert(0, ppr)
                ppr.set('algn', 'l' if is_label else 'ctr')
                ls = ppr.find(A + 'lnSpc')
                if ls is None:
                    ppr.insert(0, X('<a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'))
                else:
                    for c in list(ls):
                        ls.remove(c)
                    etree.SubElement(ls, A + 'spcPct', val='100000')
                for rpr in p.findall('.//' + A + 'rPr') + p.findall(A + 'endParaRPr'):
                    cur = run_color(rpr)
                    rpr.set('i', '0')
                    if font:
                        set_font(rpr, font)
                    if ri == 0:
                        if header_size:
                            rpr.set('sz', str(int(header_size * 100)))
                        set_run_fill(rpr, header_color); rpr.set('b', '1' if header_bold else '0')
                    elif cur and cur in color_map:
                        set_run_fill(rpr, color_map[cur]); rpr.set('b', '1')
                    elif is_label:
                        cat = category_color and ci == label_cols[0] and len(label_cols) > 1
                        set_run_fill(rpr, category_color if cat else label_color)
                        rpr.set('b', '1' if cat else '0')
                    elif ci == hl_col and hl_color:
                        set_run_fill(rpr, hl_color); rpr.set('b', '1' if hl_bold else '0')
                    else:
                        set_run_fill(rpr, value_color); rpr.set('b', '0')
    total_h = sum(int(tr.get('h')) for tr in rows)
    x, y, _, _ = get_box(frame)
    xf = frame.find(P + 'xfrm')
    xf.find(A + 'ext').set('cx', str(sum(cols))); xf.find(A + 'ext').set('cy', str(total_h))
    return x, y, sum(cols), total_h


def table_col_x(frame, col):
    """Slide-space x and width (EMU) of a table column — for highlight bands behind a column."""
    cols = [int(c.get('w')) for c in frame.find('.//' + A + 'tblGrid').findall(A + 'gridCol')]
    return get_box(frame)[0] + sum(cols[:col]), cols[col]


# ------------------------------------------------------------------ charts
def chart_part(deck, slide_part, frame):
    rid = frame.find('.//' + C + 'chart').get(R + 'id')
    return deck.resolve(slide_part, deck.rels(slide_part)[rid])


def chart_series(chart_tree):
    return chart_tree.getroot().findall('.//' + C + 'ser')


def style_series(ser, fill=None, label_color=None, label_size=None, label_bold=None):
    """fill uses fill_xml() syntax (solid or ('grad', ...))."""
    spPr = ser.find(C + 'spPr')
    if spPr is None:
        spPr = etree.Element(C + 'spPr')
        ser.find(C + 'tx').addnext(spPr) if ser.find(C + 'tx') is not None else ser.insert(2, spPr)
    if fill is not None:
        for tag in FILL_TAGS:
            for f in spPr.findall(A + tag):
                spPr.remove(f)
        spPr.insert(0, X(fill_xml(fill)))
    for d in ser.findall('.//' + C + 'dLbls//' + A + 'defRPr'):
        if label_size:
            d.set('sz', str(int(label_size * 100)))
        if label_bold is not None:
            d.set('b', '1' if label_bold else '0')
        if label_color:
            set_run_fill(d, label_color)


def style_chart_text(chart_tree, color, size=None):
    """Legend + axis text colour/size (data labels are per series)."""
    root = chart_tree.getroot()
    for sec in root.findall('.//' + C + 'legend') + root.findall('.//' + C + 'catAx') + root.findall('.//' + C + 'valAx'):
        for d in sec.iter(A + 'defRPr'):
            set_run_fill(d, color)
            if size:
                d.set('sz', str(int(size * 100)))


# ------------------------------------------------------------------ recolouring (dark <-> light)
def _ctx(clr_el):
    fill = clr_el.getparent()
    if fill is None or fill.tag != A + 'solidFill':
        return None
    holder = fill.getparent()
    if holder.tag in TEXT_PR:
        return 'text'
    if holder.tag == A + 'ln':
        return 'line'
    if holder.tag in (P + 'spPr', A + 'spPr', A + 'tcPr', P + 'bgPr'):
        return 'fill'
    return None


def recolor(tree_or_el, text=None, line=None, fill=None, special=None):
    """Context-aware colour remap for one slide (or element).

    text/line/fill: {'FFFFFF': '1F2937', 'scheme:bg1': '1F2937', ...}; a value may be 'RRGGBB'
    or ('RRGGBB', alpha%|None). Keys are matched on the colour as written; '*alpha' suffix
    (e.g. '102B43*alpha') matches only when the source colour carries transparency.
    special: {shape_name: {'text': 'RRGGBB'}} forces colours inside named shapes first.
    Afterwards, blank shapes that became opaque are sent behind their siblings so they
    cannot hide labels that used to show through them."""
    root = tree_or_el.getroot() if hasattr(tree_or_el, 'getroot') else tree_or_el
    maps = {'text': {k.upper() if not k.startswith('scheme:') else k: v for k, v in (text or {}).items()},
            'line': {k.upper() if not k.startswith('scheme:') else k: v for k, v in (line or {}).items()},
            'fill': {k.upper() if not k.startswith('scheme:') else k: v for k, v in (fill or {}).items()}}
    done = set()
    for nm, spec in (special or {}).items():
        for el in root.iter(*SHAPE_TAGS):
            if name_of(el) != nm:
                continue
            for c in list(el.iter(A + 'srgbClr', A + 'schemeClr')):
                k = _ctx(c)
                if k and k in spec:
                    _swap(c, spec[k]); done.add(id(c))
    for c in list(root.iter(A + 'srgbClr', A + 'schemeClr')):
        if id(c) in done:
            continue
        k = _ctx(c)
        if not k:
            continue
        key = c.get('val').upper() if c.tag == A + 'srgbClr' else 'scheme:' + c.get('val')
        has_alpha = c.find(A + 'alpha') is not None
        m = maps[k]
        if has_alpha and key + '*ALPHA' in {kk.upper() for kk in m}:
            tgt = [v for kk, v in m.items() if kk.upper() == key + '*ALPHA'][0]
        elif key in m:
            tgt = m[key]
        else:
            continue
        _swap(c, tgt)
    send_blank_opaque_back(root)


def _swap(c, tgt):
    hexv, alpha = (tgt, None) if isinstance(tgt, str) else tgt
    new = etree.Element(A + 'srgbClr', val=hexv)
    if alpha is not None:
        etree.SubElement(new, A + 'alpha', val=str(int(alpha * 1000)))
    c.getparent().replace(c, new)


def is_opaque_fill(sp):
    spPr = sp.find(P + 'spPr')
    if spPr is None:
        return False
    if spPr.find(A + 'blipFill') is not None:
        return True
    gf = spPr.find(A + 'gradFill')
    if gf is not None:
        al = []
        for gs in gf.iter(A + 'gs'):
            a_ = gs.find('.//' + A + 'alpha')
            al.append(int(a_.get('val')) / 100000 if a_ is not None else 1.0)
        return bool(al) and sum(al) / len(al) >= 0.6
    sf = spPr.find(A + 'solidFill')
    if sf is None or not len(sf):
        return False
    al = sf[0].find(A + 'alpha')
    return al is None or int(al.get('val')) >= 60000


def send_blank_opaque_back(root):
    """Move text-less opaque sp shapes to the back of their parent (group or slide)."""
    moved = 0
    for sp in list(root.iter(P + 'sp')):
        if text_of(sp).strip() or not is_opaque_fill(sp):
            continue
        parent = sp.getparent()
        anchor = parent.find(P + 'grpSpPr')
        if anchor is None:
            continue
        # only move if some text-bearing sibling precedes it (otherwise order is already safe)
        sibs = list(parent)
        idx = sibs.index(sp)
        if any(text_of(s).strip() for s in sibs[:idx] if s.tag in SHAPE_TAGS):
            parent.remove(sp); anchor.addnext(sp); moved += 1
    return moved


# ------------------------------------------------------------------ masters / brand
def swap_master_art(deck, bg_image=None, logo_image=None, logo_box=None, bg_box=None, masters=None):
    """Replace the background picture and/or logo picture on slide masters.

    Finds, per master, the full-slide picture (>=90% of slide area) as the background and the
    smallest picture in the top 20% of the slide as the logo. bg_image/logo_image are file paths
    (copied into the deck). logo_box/bg_box (x, y, w, h EMU) override geometry.
    If a master has no background picture and bg_image is given, sets <p:bg> to the image."""
    sw, sh = slide_size(deck)
    pres_rels = deck.rels('ppt/presentation.xml')
    master_parts = sorted({deck.resolve('ppt/presentation.xml', t) for t in pres_rels.values() if 'slideMaster' in t})
    if masters:
        master_parts = [m for m in master_parts if any(m.endswith(x) for x in masters)]
    bg_t = deck.add_media(bg_image, 'brand_bg.' + bg_image.rsplit('.', 1)[-1]) if bg_image else None
    logo_t = deck.add_media(logo_image, 'brand_logo.' + logo_image.rsplit('.', 1)[-1]) if logo_image else None
    report = []
    for mp in master_parts:
        t = deck.tree(mp)
        pics = [(el, box) for el, box, _ in walk(t) if el.tag == P + 'pic' and box]
        bg = [(el, b) for el, b in pics if b[2] * b[3] >= 0.9 * sw * sh]
        logos = sorted([(el, b) for el, b in pics if b[1] < 0.2 * sh and b[2] * b[3] < 0.1 * sw * sh], key=lambda x: x[1][2] * x[1][3])
        if bg_t:
            if bg:
                el = bg[0][0]
                rid = el.find('.//' + A + 'blip').get(R + 'embed')
                deck.set_rel_target(mp, deck.rels(mp)[rid], bg_t)
                set_box(el, *(bg_box or (0, 0, sw, sh)))
                report.append((mp, 'bg replaced'))
            else:
                rid = deck.add_rel(mp, bg_t)
                cSld = t.getroot().find(P + 'cSld')
                old = cSld.find(P + 'bg')
                if old is not None:
                    cSld.remove(old)
                cSld.insert(0, X('<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="%s"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>' % rid))
                report.append((mp, 'bg set'))
        if logo_t:
            if logos:
                el = logos[0][0]
                rid = el.find('.//' + A + 'blip').get(R + 'embed')
                deck.set_rel_target(mp, deck.rels(mp)[rid], logo_t)
                if logo_box:
                    set_box(el, *logo_box)
                report.append((mp, 'logo replaced'))
            elif logo_box:
                rid = deck.add_rel(mp, logo_t)
                insert(t, picture(t, rid, *logo_box, name='brand-logo'))
                report.append((mp, 'logo added'))
    return report


def add_full_bleed(deck, n, image_path, name='full-bleed'):
    """Put a full-slide picture at the back of slide n (e.g. a cover photo)."""
    part = 'ppt/slides/slide%d.xml' % n
    t = deck.slide(n)
    tgt = deck.add_media(image_path, os.path.basename(image_path))
    rid = deck.add_rel(part, tgt)
    sw, sh = slide_size(deck)
    return insert(t, picture(t, rid, 0, 0, sw, sh, name=name), back=True)


def add_picture(deck, n, image_path, x, y, w=None, h=None, name='picture', **kw):
    """Add an image to slide n; give w or h and the other follows the image's aspect ratio."""
    part = 'ppt/slides/slide%d.xml' % n
    t = deck.slide(n)
    tgt = deck.add_media(image_path, os.path.basename(image_path))
    rid = deck.add_rel(part, tgt)
    iw, ih = Image.open(image_path).size
    if w is None:
        w = int(h * iw / ih)
    if h is None:
        h = int(w * ih / iw)
    return insert(t, picture(t, rid, x, y, w, h, name=name, **kw))


# ------------------------------------------------------------------ colour maths (for checks)
def hex_rgb(h):
    h = h.lstrip('#')
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rel_lum(rgb):
    def ch(v):
        v = v / 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(rgb1, rgb2):
    a, b = sorted((rel_lum(rgb1), rel_lum(rgb2)), reverse=True)
    return (a + 0.05) / (b + 0.05)


def blend(fg, bg, alpha):
    return tuple(fg[i] * alpha + bg[i] * (1 - alpha) for i in range(3))
