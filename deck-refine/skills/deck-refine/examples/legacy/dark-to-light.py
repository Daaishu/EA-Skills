"""Worked example: the 6-slide 「星火大模型最新进展」 deck, dark original -> iFlytek light look.

Not a template to copy blindly — it shows how a per-deck script is shaped:
  * every run starts from the untouched original (idempotent, so design tweaks = edit + rerun)
  * brand tokens come from brand.json; every composition choice is explicit and local
  * content is moved verbatim (deck verify --level L1 checks it)

run:  python dark-to-light.py ORIGINAL.pptx OUT.pptx BRAND_DIR
"""
import sys, os, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'scripts'))
from deckkit import *

src, out, brand_dir = sys.argv[1], sys.argv[2], sys.argv[3]
B = json.load(open(os.path.join(brand_dir, 'brand.json'), encoding='utf-8'))
L = B['light']
asset = lambda p: os.path.join(brand_dir, p)

d = Deck.unpack(src, out + '.d')
SW, SH = slide_size(d)
T = B['type']['title']

# ---- 1. template: swap master background + logo; drop Mac-only fonts everywhere
swap_master_art(d, bg_image=asset(L['background']), logo_image=asset(B['logo']['on_light']), logo_box=tuple(B['logo']['box_emu']))
for n in d.slide_numbers():
    replace_fonts(d.slide(n), {'苹方 特粗': '微软雅黑', 'Heiti TC': '微软雅黑', '方正兰亭黑简体': '微软雅黑', '方正正中黑简体': '微软雅黑'})

def title(s, name):
    normalize_title(s, find(s, name), color=L['title'], sz=T['pt'], y=T['y_emu'], h=T['h_emu'])

def subtitle(s, sp, width_in, bold_means_number=True):
    """One quiet line under the title: emphasis colour (the original's cyan) -> brand blue 20pt bold;
    other bold runs are numbers (slide 2) or just the original's blanket bold (slide 5)."""
    set_box(sp, (SW - E(width_in)) // 2, E(1.5), E(width_in), E(0.42))
    set_body(sp, wrap='square', autofit='none', anchor='ctr')
    set_paras(sp, algn='ctr', line=100)
    for r in runs(sp):
        if run_color(r) == '3DC7F8':
            set_run_fill(r, L['primary']); r.set('b', '1'); r.set('sz', '2000')
        elif bold_means_number and r.get('b') == '1':
            set_run_fill(r, L['title']); r.set('sz', '2000')
        else:
            set_run_fill(r, L['muted']); r.set('b', '0'); r.set('sz', '1600')


# ---- 2. cover: template cover photo, white title high, AI mark under it
s = d.slide(1)
add_full_bleed(d, 1, asset(L['cover'][1]), name='cover-photo')   # star-trail + torch: fits 「星火」
add_picture(d, 1, asset(B['logo']['on_dark']), *B['logo']['box_emu'][:2], h=B['logo']['box_emu'][3], name='logo-white')
normalize_title(s, find(s, '文本框 9'), color='FFFFFF', sz=54, y=1501685, h=760000)
remove(find(s, '图片 10'))   # brand rule: only the 科大讯飞 logo — drop the extra 'AI' mark

# ---- 3. competition scale: three cards rebuilt from the original text, verbatim
s = d.slide(2)
title(s, '文本框 1')
subtitle(s, find(s, '文本框 22'), 8)
for nm in ['矩形 59', '矩形 24', '矩形 63', '文本框 25', '文本框 41', '文本框 47', '文本框 48', '文本框 49', '文本框 26',
           '文本框 55', '文本框 56', '文本框 57', '文本框 27', '文本框 28']:
    remove(find(s, nm))
remove(find(s, '图片 15'))   # brand rule: only the 科大讯飞 logo — drop the 1024 mark
cards = [([('36道 ', 16, 0, L['muted']), ('应用赛', 28, 1, L['title'])], 'AI创意走向产业落地', '65', '％', '团队获国家资质认证'),
         ([('72道 ', 16, 0, L['muted']), ('算法赛', 28, 1, L['title'])], 'AI创新跨越专业边界', '43', '％', '选手非算法专业'),
         ([('星火杯', 28, 1, L['title']), ('  大学生专项赛', 16, 0, L['muted'])], '大学生创意点燃AI未来', '2643', '支', '学生团队参赛')]
m, g = B['space']['margin_in'], B['space']['gap_in']
cw = (IN(SW) - 2 * m - 2 * g) / 3; y0, ch, pad = 2.42, 3.5, 0.42
C_ = L['card']
for i, (head, tag, num, unit, label) in enumerate(cards):
    x = m + i * (cw + g)
    insert(s, shape(s, E(x), E(y0), E(cw), E(ch), fill=C_['fill'], line=C_['line'], radius=C_['radius_in'], shadow=C_['shadow'], name='card-%d' % (i + 1)))
    insert(s, textbox(s, E(x + pad), E(y0 + 0.4), E(cw - 2 * pad), E(0.55), [head], anchor='b', name='card-%d-title' % (i + 1)))
    insert(s, textbox(s, E(x + pad), E(y0 + 1.05), E(cw - 2 * pad), E(0.36), [[(tag, 16, 0, L['body'])]], name='card-%d-tag' % (i + 1)))
    insert(s, textbox(s, E(x + pad), E(y0 + 1.95), E(cw - 2 * pad), E(0.8), [[(num, 44, 1, L['bright']), (unit, 20, 1, L['bright'])]], anchor='b', name='card-%d-stat' % (i + 1)))
    insert(s, textbox(s, E(x + pad), E(y0 + 2.85), E(cw - 2 * pad), E(0.36), [[(label, 16, 0, L['muted'])]], name='card-%d-label' % (i + 1)))

# ---- 4. photo wall: equal gutters, cover-cropped, small radius + soft shadow
s = d.slide(3); title(s, '文本框 1')
x0, x1, y0, y1, gt = 0.6, IN(SW) - 0.6, 1.9, 6.45, 0.12
H = y1 - y0; sh = (H - gt) / 2; W = x1 - x0
sw_ = round((W - 2 * gt) * sh * 1.5 / (2 * sh * 1.5 + H * 1.40), 3); big = W - 2 * gt - 2 * sw_
cells = {'图片 5': (x0, y0, big, H), '图片 7': (x0 + big + gt, y0, sw_, sh), '图片 3': (x0 + big + 2 * gt + sw_, y0, sw_, sh),
         '图片 6': (x0 + big + gt, y0 + sh + gt, sw_, sh), '图片 4': (x0 + big + 2 * gt + sw_, y0 + sh + gt, sw_, sh)}
for nm, (x, y, w, h) in cells.items():
    p = find(s, nm); set_box(p, E(x), E(y), E(w), E(h)); cover_crop(d, 'ppt/slides/slide3.xml', p, E(w), E(h))
    style_shape(p, radius=0.08, shadow={'blur': 16, 'dist': 4, 'alpha': 14})

# ---- 5/6. benchmark tables in the template's table language; colour meaning preserved
TB = L['table']; sem = {'00B050': L['semantic']['best'], '1890FF': L['semantic']['second']}
def table(s, frame_name, hl_col, label_cols, header_h, row_h, y, header_size=None, center=False):
    f = find(s, frame_name)
    b = get_box(f)
    x, _, w, h = style_table(f, header_fill=TB['header_fill'], hl_header_fill=TB['hl_header_fill'], header_color=TB['header_color'],
                             header_size=header_size, body_fill=TB['body_fill'], hl_col=hl_col, hl_fill=TB['hl_fill'], hl_color=TB['hl_color'],
                             label_cols=label_cols, label_color=TB['label_color'], category_color=TB['category_color'],
                             value_color=TB['value_color'], color_map=sem, inner=TB['inner'], group=TB['group'], bottom=TB['bottom'],
                             header_h=header_h, row_h=row_h)
    x = (SW - w) // 2 if center else x
    set_box(f, x, y, w, h)
    insert(s, shape(s, x, y, w, h, fill='FFFFFF', shadow=TB['shadow'], name='table-shadow'), before=f)
    return x, y, w, h

def note(sp, right, top, width_in):
    set_box(sp, right - E(width_in), top, E(width_in), E(0.22))
    set_body(sp, insets=(0, 0, 0, 0)); set_paras(sp, algn='r')
    set_runs(sp, color=L['note'], sz=B['type']['note_pt'], i=False)

s = d.slide(4); title(s, '文本框 4'); remove(find(s, '矩形 1'))
x, y, w, h = table(s, '表格 2', 2, (0, 1), E(0.52), E(0.30), E(1.80), center=True)
note(find(s, '灯片编号占位符 4'), x + w, y + h + E(0.22), 8)

s = d.slide(5); title(s, '文本框 4')
subtitle(s, find(s, '文本框 29'), 10, bold_means_number=False)
x, y, w, h = table(s, '表格 16', 1, (0,), E(0.44), E(0.38), E(2.35), header_size=11)
note(find(s, '矩形 5'), x + w, y + h + E(0.22), 7)
grp = find(s, '组合 8'); gb = get_box(grp)
set_box(grp, SW - E(0.6) - gb[2], y + h + E(0.44) - gb[3], gb[2], gb[3])
for sp in grp.iter(P + 'sp'):
    italic = any(r.get('i') == '1' for r in runs(sp))
    set_runs(sp, color=L['note'] if italic else L['text'], sz=9 if italic else 14, i=False)
cp = chart_part(d, 'ppt/slides/slide5.xml', grp.find('.//' + P + 'graphicFrame'))
ct = d.tree(cp); sers = chart_series(ct)
CH = L['chart']
style_series(sers[0], fill=CH['other'], label_color=CH['label'], label_size=14)
style_series(sers[1], fill=CH['hero'], label_color=CH['hero_label'], label_size=18, label_bold=True)
style_chart_text(ct, CH['label'], 11)

# ---- 7. architecture diagram drawn for dark: context-aware recolour
s = d.slide(6); title(s, '文本框 4')
M = B['dark_to_light_map']
recolor(s, text=M['text'], line=M['line'], fill=M['fill'],
        special={'copy-346': {'text': L['bright']}, 'copy-350': {'text': L['muted']}, 'copy-348': {'text': L['text']},
                 'copy-206': {'text': L['primary']}, 'copy-9': {'text': L['primary']}})

d.pack(out)
print('wrote', out)
