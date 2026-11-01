# 给其他 agent（Codex 等）的说明

按 `SKILL.md` 的流程做即可，所有脚本都是普通的 Python 3。依赖：lxml、Pillow、python-pptx、PyYAML；断行最好装上 jieba（没有会退回按字断）；预览需要 LibreOffice 和 pdftoppm。和 Claude 不同的地方：

- SKILL.md 里的 AskUserQuestion，换成在对话里一次问清三件事：场合、自由度、风格。
- SendUserFile 换成直接告诉用户输出文件的路径。
- 有子代理就照常起独立评审；没有就自己按 `references/taste.md` 的「常见失败」一节，再对照渲染图逐页看一遍。
- 核心命令：
  - `python scripts/extract.py 原稿.pptx > content.md`
  - 写 `story.yaml`（格式见 `references/story.md`）
  - `python scripts/compose.py story.yaml --out 新稿.pptx`
  - `python scripts/deck.py render|verify ...`
