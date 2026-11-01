# story.yaml 格式

story 只描述**说什么**和**怎么组织**，不写坐标，一般也不写字号。几何、字号、断行、对齐全由引擎按 `design/system.json` 决定。完整实例：`examples/story-example.yaml`。

```yaml
deck:
  source: 原稿.pptx        # 原稿：图片(sN:名称)和 keep 从这里取；母版也从这里来
  brand: iflytek           # brands/<name>/brand.json
  template: brand | keep   # keep：沿用原稿母版（背景、Logo 都不换），用户说「不变原始模板」时用
  slots: {title_y: 0.86}   # 可选：覆盖设计系统的标题位置。原稿 Logo 占着左上角时，把标题放到 Logo 下方，就能用满整行宽
  theme: light             # light | dark
  scenario: keynote        # hall | briefing | keynote | default
  words: [医保影像云, 泛影像云]   # 可选：断行时不许拆开的专有名词
slides:
  - title: 解决方案（一）：智能质控
    subtitle: "如何评价跨院调阅影像质量？— 解决“**不敢用**”"
    conclusion: "建议……**重点**……"     # 可选：底部蓝色结论条（全稿最响的一句话）
    note: "*……；数据截至……"           # 可选：页脚注，固定在左下，全稿同一规格
    valign: top | middle               # 内容整体的竖直位置，middle 取视觉中心（偏上）
    anchor_y: 2.4                      # 可选：内容从这条线开始。同一种版式的几页用同一条线
    row_gap: 0.24                      # 行距（英寸），默认取 space.m
    rows: [ ... ]
```

## 文字标记（所有 text 字段通用）

- `**…**` 表示强调，用品牌色加粗。强调的应该是意义单位：「**708分**」「**讯飞星火X2**」「**不敢用**」，不是孤零零的一个数字，也不是整句。
- `\n` 表示语义断点。不写的话，引擎会自己断行：用分词，不拆词、不拆「数字+单位」、不把「压缩率 62.4%」这样的标签和数字分开；优先在逗号、顿号、全角空格、书名号处断；各行长短均衡。只在你**确实想要**某种断法时才写 `\n`，比如「语音及语言信息处理\n国家工程研究中心」。
- 并列短语之间用全角空格 `　` 隔开，引擎会把它当作首选断点。

## 页面布局

| layout | 用途 | 主要字段 |
|---|---|---|
| `content`（默认） | 标题 + 副标题 + rows + 可选结论条 | title（写 `\n` 时成为两行等重标题，比如使命对句）, subtitle, rows, conclusion, note |
| `cover` | 封面：满版照片 + 大标题 | photo (`brand:…`), title, meta: [单位, 日期] |
| `statement` | 收尾/金句页：满版照片 + 大字 | photo, title, tone: light（深色字，配明亮的图）/ dark（白字加压暗层）, text_y |
| `question` | 过渡问题页 | title |
| `original` | 原稿某页原样保留（形状、版式、背景都照搬），用于本来就好的页，比如模板封面 | src: 页号 |

## rows 和 cells

一行（row）由若干格（cell）组成，格宽用 12 栏网格的 `span` 表示，同一行各格的 span 加起来是 12。格里的块（block）从上往下堆。

```yaml
rows:
  - h: auto | fill | 2.4      # auto 按内容高度；fill 占满剩下的高度；数字表示固定英寸
    connector: arrow          # 相邻两格之间，在栏间距上放一个浅色箭头（A → B）
    panel: none | glass | tint | line   # 整行各格的默认面板
    valign: top | middle | bottom       # 格内块的竖直位置；同一行默认顶对齐
    cells:
      - span: 4
        panel: glass          # 可以单独覆盖整行的设置
        gap: 0.2              # 块之间的距离
        valign: middle
        blocks: [ ... ]
```

面板语言（`system.json › panel`），全稿只选一种主语言：

- `glass`：半透明白色渐变，加一条细亮边和极轻的阴影，背景色会透过来。用在渐变背景上需要分区的地方。
- `none`：不加容器，只靠留白、细线（rule）和字号来分区。最高级，优先考虑。
- `frame`：大小一致的浅底透明框，带一圈浅品牌色细边。适合双模块、三模块并列，小标题放在框外上方。
- `tint`：极淡的品牌色底。`line`：只有一圈细边框。
- **不要**用不透明的白卡片压在渐变背景上，看起来像贴了膏药。

## 块（blocks）

| type | 用途 | 字段 |
|---|---|---|
| `text` | 文字 | text, role (title/subtitle/lead/h3/body/takeaway/caption/note/label/marker/banner；先定角色：页结论、模块的补充结论 takeaway、证据、注), align l/c/r, color (primary/title/text/body/muted/note/white/十六进制), size（破格时用）, max_lines |
| `head` | 小标题，可带编号 | text, marker: "01" |
| `rule` | 分隔线 | weight: hairline / rule, w（英寸，可选，配 align: c 时居中） |
| `stat` | 大数字 | value, unit（约为数字的一半，不小于 14pt）, label, align, pt, trend: up/down（渐变趋势箭头） |
| `stats` | 一排大数字，字号统一 | items: [{value, unit, label}], pt, cols（每行几个，超出就排成网格）, row_gap |
| `rings` | 百分比圆环 | items: [{value, display, label}], size |
| `list` | 列表 | items: [{icon, title, text} 或纯字符串], marker: icon/dot/none（number 在讯飞稿里读作 AI 味，引擎会提示）, divider: true, columns: 2, role, gap |
| `table` | 原生表格 | data（二维数组，`\n` 换行、`**` 强调）, note（表注，紧贴表下，全稿同一规格；不写时引擎放「注：数据来源【待补充】」并列入 TODO；确实不需要时写 `note: false`）, stretch: true（单表撑满所在格）, header_rows, label_cols, highlight_col, highlight_row, merges: [[r0,c0,r1,c1]], align: {列号: l}, pt, cell_pad, row_pad。同一排的几张表自动等高表头、底边对齐 |
| `bars` | 柱状图（用形状画） | title, items: [{label, value, display}], highlight: [序号], h, min, max。分组对比：series: [甲, 乙], items: [{label, values: [a, b], display: [..]}], highlight_series（默认最后一组，品牌渐变；其余安静灰），自动带图例 |
| `timeline` | 横向时间轴 | items: [{label, text}] |
| `flow` | 流程图（替代粘贴进来的小字流程图） | items: [{text, key: true}], links: [节点之间的标签], dir: v / h |
| `pedestal` | 现画的玻璃圆盘（兜底，不推荐） | 只给没有部件库的品牌用；品牌包有 `components.json` 时引擎拒绝它，请用 `motif`。确需使用写 `force: true` |
| `delta` | 前后对比的两个数 | label, from, to, from_label, to_label, pt。栏宽时左右排，栏窄时上下排 |
| `motif` | 品牌部件里的并列要点（设计师的盘子、浅碗、圆环） | motif: bowl / bowl-flat / ring, items: [{title, text}], dir: h / v, size（部件宽，英寸）, gap, title_size。文字只放进设计师留的文字区；放不下就报错，不会遮挡 |
| `badge` | 单个图标徽章（兜底用，慎用） | icon, size, tone: solid / soft, rings |
| `logos` | Logo 墙（等大 Logo 格） | items: [`s13:图片 11` / 路径 / {text}], cols, tile_w, tile_h |
| `image` | 图片 | src (`s9:图片 10` / `brand:名称` / 路径), kind: info / photo, fit: contain / cover（只有 photo 能用 cover）, h, w, align, frame: soft / none, backdrop: dark（原图文字是配深底设计的）, caption, small_ok（示意图本来就不用细看时，关掉「图太小」提示） |
| `keep` | 把原稿某页的一组形状原样搬过来（等比缩放、可换色） | src: 页号, names: [...], h, recolor: {旧色: 新色} |
| `arrow` | 两格之间的方向箭头（放在窄格里） | — |
| `cols` | 格内并排的小栏：图和它旁边的一句话、模块里的一组并列短语、一条「底座」带 | cols: [{w: 权重, blocks: [...], valign}], gap, dividers: true, valign, panel: tint（整组垫一条浅色带）, pad（不带底色时也可给同样的内边距，让上下两组对齐在同一套栏上） |
| `spacer` | 留空 | h |

## 引擎的输出

- `ERROR`：必须改。
- `WARN`：逐条判断，比如图太小、大图分辨率不够、结论条字号被拉低。
- `TODO`：需要作者补的信息，比如表格的数据来源。交付时原样列给用户。

行与行之间的距离不会小于 `space.row_min`（0.2 英寸）。放不下就删字或者调整结构，不要靠挤间距。

## 引擎会提醒的东西（WARN，逐条判断）

- 并列模块轻重不均：几个并排的框，其中一个下面空出一大截。给它补一句对应的话，或者重排；确属有意，就在行上写 `allow_imbalance: true`。
- 文字压力大：同一栏从上到下叠了三段以上文字。把总领句提成副标题，或者用窄栏加宽栏的结构。
- 讯飞品牌下，每用一个图标都会被提示复核一次。

## 引擎会拒绝的东西（按设计反馈处理）

- 自造的分隔符，比如中文短语之间夹的「·」「／」「|」「　·　」。改写成句子，或者用换行、顿号、加号。确实需要时在 deck 里写 `allow_separators: true`。
- 立在圆盘上的标题折成了两行。

- 一行内容高于可用高度。报错会写明哪一格最高，以及这格各块的高度。
- 表格在最小字号下仍然放不下。改法：缩短单元格、加语义断点，或者给表格更多栏。
- 文字在角色的最小字号下仍放不下（也包括超出 max_lines）。
- 对信息类图片用 `fit: cover`（也就是裁切）。
- 单个不可拆的词宽过整列。

**不要靠改 system.json 里的最小字号来绕过报错。** 要改设计系统，只能是因为它对整套稿都不合适。

## 图标

`icon` 填 [Lucide](https://lucide.dev) 的图标名，共 1539 个，存在 `design/icons.json` 里，许可证见 `ICONS-LICENSE`。引擎把它们画成原生矢量线条，可以在 PowerPoint 里改色。名字写错时，报错会给出相近的名字。常用的有：

- 质控、安全：shield-check, scan-eye
- 提醒：bell-ring
- 时间、速度：timer, zap
- 智能分析：scan-search, brain-circuit
- 远程、终端：monitor-smartphone, video
- 云、平台：cloud, layers, cloud-cog
- 共享、网络：share-2, network, workflow
- 跨境、全球：earth, globe
- 医疗：hospital, stethoscope, activity, microscope
- 合作：handshake
- 算力：cpu
- 数据：database
- 增长、指标：trending-up, target
- 人才、用户：users

图标不是锚点，内容才是。只有在和文字意思严丝合缝、画得精致时才用；用也要轻，不能比文字还显眼。拿不准就不用。
