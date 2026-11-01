# deckkit 速查（底层工具）

平时用 `compose.py` 加 story.yaml 就够了。下面这些底层函数只在两种情况下用：给引擎写新的块；或者用户明确只要 L1 换皮，而原稿结构复杂（动画、嵌入对象），不适合重排。完整示例见 `examples/legacy/dark-to-light.py`。

```python
import sys; sys.path.insert(0, 'SKILL_DIR/scripts')
from deckkit import *
```

单位约定：位置和尺寸都用 EMU，`E(英寸)` 把英寸换成 EMU，`IN(emu)` 换回英寸；字号用 pt；颜色写成 `'RRGGBB'`，不带 `#`。

## 文件包

| 函数 | 作用 |
|---|---|
| `d = Deck.unpack(pptx, dir)` | 每次都从原稿重新解包，保证脚本可以反复重跑 |
| `d.slide(n)` / `d.tree(part)` | 拿到某页或某个部件的 lxml 树（有缓存） |
| `d.slide_numbers()` | 按放映顺序列出 slide 文件编号 |
| `slide_size(d)` | 页面尺寸 `(cx, cy)`，单位 EMU |
| `d.add_media(file)` | 把文件拷进 `ppt/media` 并登记类型，返回 `'../media/x'` |
| `d.add_rel(part, target)` | 新增一条关系，返回 rId |
| `d.set_rel_target(part, old, new)` | 换掉某条关系指向的目标，比如换一张图 |
| `d.rels(part)` / `d.resolve(part, target)` / `d.image_of(part, pic)` | 查关系、解析路径、找到图片文件 |
| `d.pack(out)` | 保存、清理没人引用的文件、打包 |

## 找元素和取位置

| 函数 | 作用 |
|---|---|
| `find(tree, '名称')` | 按选择窗格里的名称找元素（`deck inspect` 里能看到名称） |
| `find_text(tree, '某段文字')` | 找到第一个包含这段文字的元素 |
| `text_of(el)` / `name_of(el)` | 取文字 / 取名称 |
| `walk(tree)` | 按绘制顺序列出所有元素，坐标已换算成页面坐标（含组合里的子元素） |
| `get_box(el)` / `set_box(el, x, y, w, h)` | 读位置 / 改位置。改组合时子元素会跟着走 |
| `remove(el)` / `insert(tree, el, before=/after=/back=True)` | 删除 / 插入 |
| `next_id(tree)` | 下一个可用的元素 id |

## 文字

| 函数 | 作用 |
|---|---|
| `runs(el)` / `run_color(rpr)` | 列出所有文字格式节点（rPr/defRPr/endParaRPr）/ 读颜色，返回 `'RRGGBB'` 或 `'scheme:bg1'` |
| `set_run_fill(rpr, hex)` / `set_font(rpr, latin, ea)` | 设颜色 / 设字体，自动保持元素顺序 |
| `set_runs(el, color=, sz=, b=, i=, font=, where=)` | 批量改文字格式，`where(rpr)` 用来筛选 |
| `replace_fonts(tree, {'苹方 特粗': '微软雅黑'})` | 全页替换字体 |
| `set_body(sp, anchor=, wrap=, insets=, autofit=)` | 文本框属性：对齐方式、换行、内边距、自动调整 |
| `set_paras(sp, algn=, line=125, before=, after=)` | 段落属性：对齐、行距（百分比）、段前段后（pt） |
| `normalize_title(tree, sp, color, sz, y, h)` | 统一标题位置：全稿同一个位置、字号、颜色、对齐 |
| `textbox(tree, x, y, w, h, [[(文字, pt, 是否加粗, 'RRGGBB'), ...]], anchor=, algn=)` | 新建文本框，参数里每个子列表是一段 |

## 形状与图片

| 函数 | 作用 |
|---|---|
| `shape(tree, x, y, w, h, fill=, line=, radius=英寸, shadow={...})` | 新建矩形或圆角矩形 |
| `style_shape(el, fill=, line=, radius=, shadow=)` | 改已有形状。传 `None` 清除该项，不传保持原样 |
| `fill_xml(fill)` | 填充写法：`'RRGGBB'`、`('RRGGBB', 透明度%)`、`('grad', 角度, [(位置%, 'RRGGBB', 透明度%或None), ...])` |
| `line` | 写法：`('RRGGBB', 线宽pt[, 透明度%])` |
| `shadow` | 写法：`{'blur': pt, 'dist': pt, 'dir': 度, 'color': 'RRGGBB', 'alpha': %}` |
| `picture(tree, rid, x, y, w, h, radius=, shadow=)` | 新建图片元素 |
| `add_picture(d, n, file, x, y, w=或h=)` | 往第 n 页加图，给宽或高之一，另一边按比例 |
| `add_full_bleed(d, n, file)` | 第 n 页铺一张满版图，放在最底层 |
| `cover_crop(d, part, pic, w, h)` | 改尺寸并居中裁切，填满不变形 |
| `tone_image(src, dst, mode='dark'\|'white')` | 白色 Logo 或图标转深色版（或反过来），保留透明度 |
| `image_luma(file, box)` | 图片某一区域的平均颜色，用来判断上面该放深字还是浅字 |

## 表格与图表

- `style_table(frame, header_fill=, hl_col=, hl_fill=, color_map={'00B050': 新绿}, inner=, group=, bottom=, header_h=, row_h=, label_cols=(0,), ...)`
  一次改完整张表：边线、底色、对齐、行高、文字颜色，返回 `(x, y, w, h)`。`color_map` 用来**保住颜色的含义**：原来是绿色的值换成新的绿，不会被统一刷掉。
- `table_col_x(frame, col)`：某一列的 x 坐标和宽度，用来在这一列下面垫高亮底。
- `chart_part(d, slide_part, frame)` → `d.tree(...)`：拿到图表的 XML 树。
- `chart_series(tree)`：列出图表里的数据系列。
- `style_series(ser, fill=, label_color=, label_size=, label_bold=)`：改单个系列的颜色和数据标签。
- `style_chart_text(tree, color, size)`：改图例和坐标轴文字。

## 换模板与换色

- `swap_master_art(d, bg_image=, logo_image=, logo_box=)`：在每个母版上自动找到满版背景图和左上角的 Logo，替换掉；母版上没有背景图的，直接设为图片背景。
- `recolor(tree, text={...}, line={...}, fill={...}, special={'形状名': {'text': 'RRGGBB'}})`：按文字、线条、填充分别换色。
  - 键可以写 `'scheme:bg1'`（主题色），也可以写 `'102B43*alpha'`（只匹配带透明度的这个颜色）。
  - 换完会自动把变成不透明的空白框沉到底层，不让它们盖住文字。
- `contrast(rgb1, rgb2)` / `hex_rgb()` / `blend()`：自己做对比度检查时用。
