# OfficeDiff

Beyond Compare 式的 **Excel / Word 并排比较浏览器**，连格式一起比较。

- 左右双栏对齐显示，插入/删除的位置有空白占位，同步滚动
- 单元格的值、公式、字体、颜色、填充、边框、对齐、数字格式；Word 的文字、run 格式、段落格式、表格、页眉页脚
- 上一处/下一处导航、缩略图条、过滤（全部/仅差异/仅相同）、详情面板
- 文件保存后自动刷新
- 起始页选择文件：系统文件对话框、拖放、粘贴路径、最近比较记录

## 安装与运行

需要 Python 3.11+。

**发布包（Windows 推荐）**：从 Releases 下载 zip，**解压前**把 zip 拖到同一页面提供的 `unblock.py` 上解除下载锁定（或右键 → 属性 → 勾选"解除锁定"，或 PowerShell：`Unblock-File <zip>`），解压后双击 `OfficeDiff.pyw`。浏览器会打开选择文件页面，无需 pip 安装。也可以双击 `OfficeDiff.bat`，它会自动寻找 `py` / `python3` / `python` 等可用的 Python。详见包内 `使用说明.md`。

**pip 安装**：

```bash
py -m pip install --user https://github.com/AceNanako0721/OfficeDiff/archive/refs/tags/v0.3.4.zip
py -m officediff                    # 打开浏览器，在页面上选择两个文件
py -m officediff old.xlsx new.xlsx  # 直接比较
```

（`py` 可换成 `python` / `python3`。）

**源码运行**：

```bash
python -m venv .venv
.venv/bin/pip install -e .          # Windows: .venv\Scripts\pip install -e .
officediff                          # 或 python -m officediff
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

`packaging/build_release.sh` 会在 `dist/`（可用环境变量 `RELEASES_DIR` 指定）生成 `OfficeDiff-v<版本>/` 和对应的 zip：包含源码、内置的 openpyxl，以及 `OfficeDiff.pyw` / `OfficeDiff.bat` 启动器。目标电脑只需要 Python 3.11+。用法见包内的 `使用说明.md`。
