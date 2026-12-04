# OfficeDiff

Beyond Compare 式的 **Excel / Word 并排比较浏览器**，连格式一起比较。

- 左右双栏对齐显示，插入/删除的位置有空白占位，同步滚动
- 单元格的值、公式、字体、颜色、填充、边框、对齐、数字格式；Word 的文字、run 格式、段落格式、表格、页眉页脚
- 上一处/下一处导航、缩略图条、过滤（全部/仅差异/仅相同）、详情面板
- 文件保存后自动刷新
- 起始页选择文件：系统文件对话框、拖放、粘贴路径、最近比较记录

## 安装与运行

需要 Python 3.11+。

```bash
python -m venv .venv
.venv/bin/pip install -e .          # Windows: .venv\Scripts\pip install -e .
officediff                          # 打开浏览器，在页面上选择两个文件
officediff old.xlsx new.xlsx        # 直接比较
officediff old.docx new.docx --no-browser --port 8800
officediff old.xlsx new.xlsx --json diff.json   # 只输出 JSON
```

## 开发

```bash
.venv/bin/pip install -e '.[dev]'
.venv/bin/pytest -q
```

`--json` 输出格式与本地 HTTP API 见 [docs/CONTRACT.md](docs/CONTRACT.md)。

## License

MIT

## 发布包

`packaging/build_release.sh` 会在 `dist/`（可用环境变量 `RELEASES_DIR` 指定）生成 `OfficeDiff-v<版本>/` 和对应的 zip：包含源码、内置的 openpyxl，以及 `OfficeDiff.bat`（Windows，把两个文件拖到上面即可）。目标电脑只需要 Python 3.11+。用法见包内的 `使用说明.md`。
