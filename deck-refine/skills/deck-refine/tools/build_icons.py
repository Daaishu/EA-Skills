#!/usr/bin/env python3
"""Build design/icons.json from lucide-static SVGs (ISC licence).

    npm pack lucide-static && tar xzf lucide-static-*.tgz
    python tools/build_icons.py package/icons package/tags.json design/icons.json

Every icon becomes stroke-only vector path data in a 24x24 box (arcs converted to cubic
Béziers), which compose.py writes as native DrawingML custGeom: crisp at any size, recolourable
in PowerPoint/WPS, no images.
"""
import sys, os, json, glob
from svgelements import SVG, Path, Move, Line, Close, CubicBezier, QuadraticBezier, Arc, Shape


def conv(svgfile):
    svg = SVG.parse(svgfile, reify=True)
    out = []
    for el in svg.elements():
        if not isinstance(el, Shape):
            continue
        p = Path(el)
        p.approximate_arcs_with_cubics()
        cmds = []
        for seg in p:
            if isinstance(seg, Move):
                cmds.append('M%.2f %.2f' % (seg.end.x, seg.end.y))
            elif isinstance(seg, Line):
                cmds.append('L%.2f %.2f' % (seg.end.x, seg.end.y))
            elif isinstance(seg, Close):
                cmds.append('Z')
            elif isinstance(seg, CubicBezier):
                cmds.append('C%.2f %.2f %.2f %.2f %.2f %.2f' % (seg.control1.x, seg.control1.y, seg.control2.x, seg.control2.y, seg.end.x, seg.end.y))
            elif isinstance(seg, QuadraticBezier):
                s0, c, e = seg.start, seg.control, seg.end
                c1 = (s0.x + 2 / 3 * (c.x - s0.x), s0.y + 2 / 3 * (c.y - s0.y))
                c2 = (e.x + 2 / 3 * (c.x - e.x), e.y + 2 / 3 * (c.y - e.y))
                cmds.append('C%.2f %.2f %.2f %.2f %.2f %.2f' % (c1[0], c1[1], c2[0], c2[1], e.x, e.y))
            elif isinstance(seg, Arc):
                for cb in seg.as_cubic_curves():
                    cmds.append('C%.2f %.2f %.2f %.2f %.2f %.2f' % (cb.control1.x, cb.control1.y, cb.control2.x, cb.control2.y, cb.end.x, cb.end.y))
        if cmds:
            out.append(' '.join(cmds).replace('.00', ''))
    return out


def main():
    src, tags, dst = sys.argv[1:4]
    tg = json.load(open(tags))
    icons = {}
    for f in sorted(glob.glob(os.path.join(src, '*.svg'))):
        name = os.path.basename(f)[:-4]
        try:
            icons[name] = conv(f)
        except Exception as e:
            print('skip', name, e)
    json.dump({'about': 'Lucide icons (ISC licence, https://lucide.dev) as stroke paths in a 24x24 box. tags: English keywords.',
               'icons': icons, 'tags': {k: v for k, v in tg.items() if k in icons}}, open(dst, 'w'), separators=(',', ':'))
    print(len(icons), 'icons ->', dst, os.path.getsize(dst) // 1024, 'KB')


if __name__ == '__main__':
    main()
