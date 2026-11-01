#!/usr/bin/env python3
"""extract — dump a deck's content as material for story.yaml.

    python extract.py deck.pptx > content.md

Per slide: every text (paragraphs; runs coloured differently from the shape's main colour are
marked **like this** as candidate emphasis — judge them, don't copy blindly), pictures with
pixel size and a guess of their kind, tables as YAML rows, top-level shape names (for `keep`).
"""
import sys, os, re
from collections import Counter
from pptx import Presentation
from pptx.util import Emu

EMU = 914400


def color_of(run):
    try:
        if run.font.color and run.font.color.type is not None and run.font.color.rgb is not None:
            return str(run.font.color.rgb)
    except Exception:
        pass
    return None


def para_text(p, main):
    out = ''
    for r in p.runs:
        t = r.text
        c = color_of(r)
        emph = (c and main and c != main and c not in ('FFFFFF', '000000')) or (r.font.bold and not (p.runs[0].font.bold))
        out += ('**%s**' % t) if (emph and t.strip()) else t
    return out.replace('****', '')


def text_of(sh):
    if not sh.has_text_frame:
        return []
    cols = Counter()
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            cols[color_of(r)] += len(r.text)
    main = cols.most_common(1)[0][0] if cols else None
    return [para_text(p, main) for p in sh.text_frame.paragraphs if p.text.strip()]


def kind_guess(sh):
    try:
        im = sh.image
        w, h = im.size
    except Exception:
        return '?'
    return 'photo?' if (w * h > 600000 and im.content_type == 'image/jpeg') else 'info?'


def walk(shapes, depth=0, out=None):
    for sh in shapes:
        pos = '@%.2f,%.2f %.2fx%.2f' % (sh.left / EMU, sh.top / EMU, sh.width / EMU, sh.height / EMU) if sh.width else ''
        ind = '  ' * depth
        if sh.shape_type == 6:
            print('%s- group "%s" %s' % (ind, sh.name, pos))
            walk(sh.shapes, depth + 1)
        elif sh.shape_type == 13:
            w, h = sh.image.size
            print('%s- picture "%s" %s  %dx%dpx  %s' % (ind, sh.name, pos, w, h, kind_guess(sh)))
        elif sh.has_table:
            print('%s- table "%s" %s' % (ind, sh.name, pos))
            for row in sh.table.rows:
                cells = []
                for c in row.cells:
                    t = '\\n'.join(p.text for p in c.text_frame.paragraphs if p.text.strip())
                    cells.append('"%s"' % t.replace('"', '\\"'))
                print('%s    - [%s]' % (ind, ', '.join(cells)))
        elif getattr(sh, 'has_chart', False) and sh.has_chart:
            ch = sh.chart
            print('%s- chart "%s" %s' % (ind, sh.name, pos))
            for pl in ch.plots:
                cats = list(pl.categories)
                for s in pl.series:
                    print('%s    series %s: %s' % (ind, s.name, list(zip(cats, s.values))))
        else:
            t = text_of(sh)
            if t:
                print('%s- text "%s" %s' % (ind, sh.name, pos))
                for p in t:
                    print('%s    | %s' % (ind, p))


def main():
    prs = Presentation(sys.argv[1])
    print('# %s  (%.2f x %.2f in, %d slides)\n' % (os.path.basename(sys.argv[1]), prs.slide_width / EMU, prs.slide_height / EMU, len(prs.slides)))
    for i, s in enumerate(prs.slides, 1):
        print('\n## slide %d' % i)
        walk(s.shapes)


if __name__ == '__main__':
    main()
