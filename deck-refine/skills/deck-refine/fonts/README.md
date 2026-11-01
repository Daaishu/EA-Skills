# 预览字体（可选，不随开源发布）

把 Windows 电脑 `C:\Windows\Fonts` 里的这几个文件放进本目录：

- `msyh.ttc`、`msyhbd.ttc`（微软雅黑常规、粗体）。有 `msyhl.ttc`（细体）也一起放。
- `bahnschrift.ttf`（可选，大数字用）

然后跑一次 `python scripts/deck.py doctor`，它会把这些字体装进预览环境。装好后，本地渲染的字宽就和 PowerPoint、WPS 里一致了，长标题会不会换行能看准。

这些字体有版权，只能自己用，不要提交到公开仓库（`.gitignore` 已排除）。
