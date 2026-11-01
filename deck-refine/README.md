# deck-refine · PPT 精修

把已有的 PPT 改得明显更好、更高级：重新组织、重新排版、换模板（例如深色稿换成讯飞白底）。用于领导本人上台讲的场合：展厅大屏、中心组报告、大会主旨报告。交付的文件在 Windows PowerPoint 和 WPS 里都能直接放映。

## 设计取向（v0.2）

v0.1 是在原稿的坐标上逐个修改，问题出在原稿的偶然性上：字号不统一、渲染器随手换行、内容溢出、白框像膏药、截图被裁，规则越补越多。v0.2 改成**两层分工**：

- **模型写 story.yaml**：每页说什么、怎么组织，语义断点 `\n`、强调 `**…**`、栏宽、用哪种块。创造力花在这里。
- **引擎 compose.py 按设计系统排版**：
  - 设计系统是 `design/system.json`，包括 12 栏网格、间距阶梯、字号角色和面板语言；
  - 引擎量字并分词断行：不拆词，不拆「数字+单位」，标签和数字不分家，各行长短均衡；
  - 全稿统一标题和副标题字号；
  - 并排的块顶端对齐；
  - 信息图只缩放、不裁切；
  - 放不下就报错，绝不溢出。规范在这里自动保证。
- **独立评审**：另起一个子代理，按 `references/taste.md` 的原则看渲染图挑问题。同一类问题出现两次，就改引擎或设计系统，不逐条加规则。

v0.4.2：可以**沿用原稿模板**。`deck.template: keep` 不换母版（背景、Logo 原样），标题让位按原稿 Logo 的实际位置算（`deck.slots` 可把标题放到 Logo 下方）；`layout: original` 把本来就好的页（比如模板封面）整页原样搬过来。新增 `cols`（格内并排的小栏，可带一条浅色底座带 `panel: tint`）、分组柱状图（`bars › series`）、大数字网格（`stats › cols`）。

v0.4.1：加了两项版面检查：并列模块轻重不均、同一栏文字压力过大。引擎只提示问题，解法交给模型判断，可以补一句对应的话、把总领句提成副标题，也可以改成窄栏加宽栏。

v0.4 改了装饰的来源，也改了文字角色：
- **装饰用设计师原件，不再现画**：品牌包里的 `components.pptx`（用户提供的盘子、浅碗、圆环素材）由 `motif` 块原样克隆、只缩放。文字只进设计师留好的文字区，放不下就报错，所以文字和装饰永远不会互相遮挡。品牌有部件库时，引擎拒绝现画的 pedestal。
- **图标宁缺毋滥**：默认不用。讯飞的 `icon_policy: strict` 下，每用一个图标都会被提示复核：它和文字是否严丝合缝、是否精致、是否比文字轻。
- **分清文字角色**：页结论（结论条）、模块补充结论（takeaway，正文字号）和注（小号灰字）各有规格。每张表都有注，不知道来源时放「注：数据来源【待补充】」，并在 TODO 里列给作者。
- **同排表格是一个对齐组**：字号、表头、表高都统一，注落在同一条基线上，补充结论排在它们后面。
- **呼吸感**：行距下限、小标题与内容的最小间距；结论条按自己的行数定高度。
- **满版大图要 4K**：低于 3000px 的封面和尾页大图会进 TODO。品牌包里的两张官方图是 1672px 原图去块后放大到 3840px 的过渡版本。

v0.3 在这之上补了三层：
- **版式语汇**（`references/patterns.md`）：问题页、圆盘托举、带图标的清单、双模块等大框、数据主角、A → B、前后对比（delta）、证据加要点、流程、表格加注、Logo 墙、结论条、页脚注、金句页，以及整份稿子的节奏。它们是可以组合的词，不是模板。
- **讲者的声音**：taste 第 6 条。AI 味的根源是不信任讲者，所以要去掉编号、自造的分隔符、对应关系的解释、为了完整补的字。引擎会拒绝自造的分隔符。
- **品牌家常做法**：`brand.json › house_style`，记录用户明确表达过的偏好。换品牌就换这一节。
- **新的原生部件**：
  - 1539 个 Lucide 矢量图标，可在 PowerPoint 里改色；
  - 图标徽章、玻璃圆盘、趋势箭头、delta；
  - 等大浅底框（frame），同排表格自动统一字号、表头和底线；
  - 统一的表注和页脚注；
  - Logo 墙，自动去白底、统一视觉高度；
  - 明亮的金句页；
  - 栏间箭头连接。

品牌可以插拔：`brands/<品牌>/` 放配色、背景、Logo 和参考图。

## 目录

```
skills/deck-refine/
  SKILL.md                   工作流
  AGENTS.md                  其他 agent 的适配说明
  design/system.json         设计系统（网格 / 间距 / 字号角色 / 面板 / 线 / 图片）
  design/words.txt           断行时不许拆开的专有名词
  design/icons.json          Lucide 图标（ISC 许可证，见 ICONS-LICENSE），由 tools/build_icons.py 生成
  scripts/extract.py         原稿 → content.md（文字、候选强调、图片、表格、图表）
  scripts/compose.py         story.yaml → pptx（排版引擎）
  scripts/deck.py            doctor / inspect / sheet / render / slim / brand / verify
  scripts/deckkit.py         底层 XML 工具（引擎和旧示例在用）
  references/                story（格式）/ patterns（版式语汇）/ taste（审美原则）/ scenarios / pitfalls / deckkit-api
  examples/story-example.yaml  完整 17 页实例
  brands/iflytek/            讯飞品牌包（内部）
```

## 快速试用

```bash
pip install python-pptx lxml pillow pyyaml jieba
python skills/deck-refine/scripts/extract.py 原稿.pptx > content.md
python skills/deck-refine/scripts/compose.py story.yaml --out 新稿.pptx
python skills/deck-refine/scripts/deck.py render 新稿.pptx --dpi 80 --out r/
python skills/deck-refine/scripts/deck.py verify 原稿.pptx 新稿.pptx --level L2 --scenario keynote
```
