# 数据格式与 HTTP API

`officediff --json` 输出的结果，以及浏览器界面使用的本地 HTTP API，都遵循本文的格式。

通用约定：

- 所有结果都是可直接 `json.dumps` 的 dict/list/str/int/float/bool/None。
- **对齐坐标**：引擎把两侧对齐成同一套行（Excel 行 / Word 块）序列，前端按对齐序号渲染。原始坐标（Excel 1 起始的行号列号）保留在条目里供显示。
- **status** 取值：`same` | `modified` | `added`（仅右侧有）| `removed`（仅左侧有）。
- **change** 对象：`{"prop": "font.bold", "l": <左值>, "r": <右值>}`。`prop` 用下面规定的属性名，值是 JSON 标量（颜色统一为 `"#RRGGBB"` 大写，没有为 `null`）。
- 文本比较受 `DiffOptions`（`officediff/core/options.py`）控制；被 `ignored_props` 忽略的属性不得出现在 changes 里，也不得让 status 变成 modified。
- `compare_formatting=False` 时只比较值/文本。

## Python 入口

```python
from officediff.core.options import DiffOptions
from officediff.excel.diff import diff_workbooks   # (left_path, right_path, options) -> dict
from officediff.word.diff import diff_documents    # (left_path, right_path, options) -> dict
```

两个函数都返回下面定义的顶层对象。读取失败时抛异常（服务负责转成错误信息）。

---

## Excel 结果

```jsonc
{
  "kind": "excel",
  "summary": {"sheets": 3, "value": 12, "format": 5, "added_rows": 2, "removed_rows": 1,
              "added_cols": 0, "removed_cols": 0, "sheet_changes": 1},
  "sheets": [ Sheet, ... ]
}
```

### Sheet

```jsonc
{
  "name_l": "Sheet1",            // 左侧表名，added 时为 null
  "name_r": "Sheet1",            // 右侧表名，removed 时为 null
  "status": "modified",
  "summary": {"value": 3, "format": 2, "added_rows": 1, "removed_rows": 0,
              "added_cols": 0, "removed_cols": 0, "sheet_changes": 1},
  "rows": [ {"l": 1, "r": 1, "hl": 15.0, "hr": 15.0, "hidden_l": false, "hidden_r": false,
             "status": "same", "sl": 3} ], // 对齐行；l/r 为原始行号或 null；hl/hr 为行高（pt）；sl/sr（可选）整行格式的样式下标
  "cols": [ {"l": 1, "r": 1, "wl": 9.14, "wr": 9.14, "hidden_l": false, "hidden_r": false,
             "status": "same", "sl": 3} ], // 对齐列；wl/wr 为 Excel 列宽（文件中的 width，含边距）；sl/sr（可选）整列格式
  "styles": [ Style, ... ],                // 样式表，单元格用下标引用；两侧共用
  "cells": [ Cell, ... ],                  // 稀疏：只列出至少一侧非空（值或非默认样式）的单元格，按 (ar, ac) 排序
  "merges_l": [[ar1, ac1, ar2, ac2]],      // 合并区域，对齐坐标（0 起始，含端点）
  "merges_r": [[ar1, ac1, ar2, ac2]],
  "sheet_changes": [ {"prop": "freeze_panes", "l": "A2", "r": "B2"} ],
  "freeze_l": [1, 0], "freeze_r": [1, 0],  // 冻结窗格：冻结的行数、列数（原始），无则 [0,0]
  "mdw_l": 7, "mdw_r": 8,                  // 默认字体的最大数字宽度（px）；列宽像素 = trunc(width × mdw + 0.5)
  "dw_l": 9.14, "dw_r": 9.0                // 未设置宽度的列的默认列宽（width 单位）
}
```

文件中不存在的单元格按 Excel 的规则显示整行格式（`sl`/`sr`），没有整行格式时显示整列格式。

行/列 `status`：两侧都有且该行（列）内存在差异单元格为 `modified`，否则 `same`；单侧为 `added`/`removed`。位于新增/删除列中的单元格不会让行变成 modified（反之亦然）。

`summary.value` 计 `value` 与 `both` 单元格，`summary.format` 只计 `format` 单元格。

公式按相对引用形式（R1C1 式，`$` 绝对部分保持不变）比较，所以插入/删除行列导致的引用平移不算差异；`changes` 中的 l/r 仍显示原 A1 公式。

### sheet_changes 属性名

| prop | l / r |
|---|---|
| `name` | 表名（改名配对） |
| `visibility` | `visible` / `hidden` / `veryHidden` |
| `tab_color` | `"#RRGGBB"` 或 null |
| `freeze_panes` | A1 字符串或 null |
| `merge` | 仅该侧存在的合并区域，逗号分隔（原始坐标） |
| `conditional_formatting` / `data_validation` | 仅该侧存在的规则摘要，换行分隔 |
| `col_width.<右侧列字母>` / `col_hidden.<列>` | 数字 / bool |
| `row_height.<右侧行号>` / `row_hidden.<行>` | 数字 / bool |
| `truncated` | 超出内存预算时的中文说明（不计入 summary）。预算：单表单侧 200 万单元格；仅有格式的空单元格超过 30 万时两侧都不比较；整个结果超过 50 万单元格后，后续工作表只列出差异单元格 |

### Cell

```jsonc
{
  "ar": 0, "ac": 2,                 // 对齐行、列下标（0 起始，指向 rows/cols）
  "l": {"v": "1,234.50", "raw": 1234.5, "t": "n", "f": "=SUM(A1:A3)", "s": 0, "c": "#FF0000"?} | null,
  "r": {...} | null,
  "d": "same" | "value" | "format" | "both" | "added" | "removed",
  "changes": [ {"prop": "value", "l": "1,234.50", "r": "1,300.00"},
               {"prop": "formula", "l": "=SUM(A1:A3)", "r": "=SUM(A1:A4)"},
               {"prop": "font.bold", "l": false, "r": true} ]
}
```

- `v` 显示文本（按 number_format 尽量格式化；日期没有格式代码时为 `YYYY-MM-DD`/带时间时 `YYYY-MM-DD HH:MM:SS`）；`raw` 原始值（日期转 ISO 字符串）；`t`：`n` 数字、`s` 文本、`b` 布尔、`d` 日期、`e` 错误、`z` 空。
- `f` 公式文本（以 `=` 开头）或 `null`；比较公式时值取缓存值（data_only）。
- `c`（可选）数字格式里的颜色（如 `[Red]` → `"#FF0000"`），显示时覆盖字体颜色。`v` 按数字格式渲染，包括日期/时间格式代码（`yyyy/mm/dd (aaa)`、`h:mm`、`[h]:mm` 等）和文字分段（`"検収"@`）。
- `d`：`value` 值或公式不同；`format` 只有样式不同；`both` 两者都有；`added`/`removed` 单侧有内容（另一侧为空单元格或整行/列不存在）。
- `same` 的单元格也要列出（前端要渲染内容），`changes` 为空数组。

### Style（单元格样式，属性名即 change 的 prop）

只写非默认值的键；默认值（Calibri 11、无填充等）可省略。前端按缺省处理。

| prop | 值 |
|---|---|
| `font.name` | 字体名 |
| `font.size` | 数字（pt） |
| `font.bold` / `font.italic` / `font.strike` | bool |
| `font.underline` | `"single"` / `"double"` / … / null |
| `font.color` | `"#RRGGBB"`（主题色、索引色须解析成 RGB，带 tint 时计算后的结果） |
| `font.vertAlign` | `"superscript"` / `"subscript"` / null |
| `fill.color` | `"#RRGGBB"`（solid 填充的前景色）或 null |
| `fill.pattern` | 非 solid 的图案名，或 null |
| `border.left` / `border.right` / `border.top` / `border.bottom` | `"thin #000000"` 形式（线型 + 颜色），无边框 null |
| `align.horizontal` / `align.vertical` | Excel 原值（`center`、`right`、`top` …） |
| `align.wrap` | bool |
| `align.indent` | int |
| `align.rotation` | int |
| `number_format` | 字符串（`General` 视为默认） |
| `protection.locked` | bool（默认 true） |

---

## Word 结果

```jsonc
{
  "kind": "word",
  "summary": {"blocks": 120, "modified": 4, "added": 2, "removed": 1, "format": 3},
  "rstyles": [ RunStyle, ... ],   // run 样式表
  "pstyles": [ ParaStyle, ... ],  // 段落样式表
  "parts": [ {"part": "body", "label": "正文", "items": [ Item, ... ]},
             {"part": "header", "label": "页眉", "items": [...]},
             {"part": "footer", "label": "页脚", "items": [...]} ]
}
```

`parts` 至少有 `body`；页眉页脚为空时省略（default/first/even 各变体合并到同一个 part）。summary 的 `modified` 只计文字有变化的块，仅格式变化的块计入 `format`；`blocks` 为顶层对齐块数（表格算 1）。

### Item（一个对齐块）

段落：

```jsonc
{
  "kind": "p",
  "status": "same" | "modified" | "added" | "removed",
  "fmt_only": false,                       // modified 且文字完全相同、只有格式差异
  "l": {"ps": 0, "label": "1.", "segs": [Seg, ...]} | null,
  "r": {"ps": 0, "label": "1.", "segs": [Seg, ...]} | null,
  "changes": [ {"prop": "para.align", "l": "left", "r": "center"} ]   // 段落级属性变化
}
```

- `label`：编号/项目符号文字（尽力渲染，例如 `"1."`、`"(a)"`、`"•"`），无则 null。
- Seg：`{"t": "文字", "s": <rstyles 下标>, "d": "eq" | "del" | "ins" | "fmt", "c": [change...]}`
  - 左侧 segs 的 d 只用 `eq`/`del`/`fmt`，右侧只用 `eq`/`ins`/`fmt`；`c` 只在 `fmt` 时出现，列出该片段的 run 格式变化。
  - 两侧 segs 按文字依次拼接即为原段落文本。
  - 非文字对象用占位：`{"t": "[图片]", "obj": "image", ...}`、`{"t": "\t", "obj": "tab"}`、`{"t": "\n", "obj": "break"}`。图片以内容哈希比较（seg 带 `"hash"`）。段落 `changes` 可能含 `para.numbering`（列表格式描述，不含序号本身，插入列表项不会让后续项都变成 modified）。

表格：

```jsonc
{
  "kind": "tbl",
  "status": "same" | "modified" | "added" | "removed",
  "rows": [ {
    "status": "same" | "modified" | "added" | "removed",
    "cells": [ {
      "l": {"span": 1, "vmerge": null | "restart" | "continue", "shading": "#RRGGBB" | null, "width": 2000} | null,
      "r": {...} | null,
      "items": [ Item, ... ]               // 单元格内部的对齐段落（可嵌套表格）
    } ]
  } ],
  "changes": [ {"prop": "table.style", "l": "...", "r": "..."} ]
}
```

表格 Item 也带 `fmt_only`。`changes` 中除 `table.style`/`table.align`/`table.width`/`table.layout`/`table.indent`/`table.border.<side>` 外，还可能有单元格属性变化 `{"prop": "cell.shading"|"cell.width"|"cell.span"|"cell.vmerge", "l", "r", "row": <对齐行下标>, "col": <单元格下标>}`，对应行会标为 modified。

added/removed 的表格同样使用这个结构，另一侧为 null，单元格 items 的 status 全部为 added/removed。`width` 单位 twip（缺省 null）。

### RunStyle（只写非默认键；默认值视为 null/false）

| prop | 值 |
|---|---|
| `font.ascii` / `font.eastAsia` | 字体名（解析主题字体后的实际名称） |
| `font.size` | 数字（pt） |
| `font.bold` / `font.italic` / `font.strike` / `font.dstrike` / `font.caps` / `font.smallCaps` / `font.hidden` | bool |
| `font.underline` | `"single"` 等，null 为无 |
| `font.color` | `"#RRGGBB"` |
| `font.highlight` | `"#RRGGBB"`（高亮色名称换算成 RGB） |
| `font.shading` | `"#RRGGBB"` |
| `font.vertAlign` | `"superscript"` / `"subscript"` / null |
| `font.spacing` | 字间距（pt） |

### ParaStyle

| prop | 值 |
|---|---|
| `para.style` | 样式显示名（例如 `"Heading 1"` / `"見出し 1"`） |
| `para.align` | `left` / `center` / `right` / `both` / `distribute` |
| `para.indent.left` / `para.indent.right` / `para.indent.firstLine` / `para.indent.hanging` | pt |
| `para.spacing.before` / `para.spacing.after` | pt |
| `para.spacing.line` | 数字；`para.spacing.lineRule` 为 `auto`（倍数，240=1 倍 → 存 1.0）或 `exact`/`atLeast`（pt） |
| `para.outline` | 大纲级别 int |
| `para.keepNext` / `para.pageBreakBefore` | bool |
| `para.shading` | `"#RRGGBB"` |

格式解析必须是**生效值**：docDefaults → 段落样式链（basedOn）→ 字符样式链 → 直接格式。

---

## HTTP API（`officediff/server.py`）

| 路径 | 说明 |
|---|---|
| `GET /` | 前端页面（`officediff/web/index.html`） |
| `GET /static/<file>` | `officediff/web/` 下的静态文件 |
| `GET /api/meta` | `{"kind", "version", "left": FileInfo, "right": FileInfo, "options", "error": str|null, "computed_at"}` |
| `GET /api/diff` | 完整结果。Excel 时各 sheet 去掉 `rows`/`cols`/`cells`/`styles`/`merges_*`，只保留表名、status、summary、sheet_changes |
| `GET /api/sheet/<i>` | Excel 第 i 个 sheet 的完整对象 |
| `POST /api/options` | body 为 DiffOptions 的部分字段；重新计算，返回新的 meta |
| `POST /api/swap` | 左右互换并重新计算，返回新的 meta |
| `POST /api/files` | body `{"left": path, "right": path}`：换比较对象 |
| `POST /api/stat` | body `{"path": 路径}`（可带引号）：检查文件，返回 `{"path","name","size","mtime","kind"}`；不存在或类型不支持时 400 |
| `POST /api/pick` | body `{"side": "left"|"right", "current": 当前路径}`：在本机弹出系统文件选择框。选中返回同 `/api/stat`，取消返回 `{"path": null}`，本机没有图形界面时 501 |
| `POST /api/upload?name=<文件名>` | 请求体为文件内容：保存为本次会话的临时副本，返回同 `/api/stat` 并带 `"uploaded": true`。上限 512MB |
| `GET /api/recent` | 最近比较过的路径组合（不含上传副本）：`[{"left","right","kind","time","exists"}]` |
| `GET /api/events` | SSE。结果更新时推送 `event: update` + `data: {"version": n}`；每 5 秒发送 `: ping` |

FileInfo：`{"path", "name", "size", "mtime"}`（mtime 为 ISO 字符串）。未选择文件时 `left`/`right` 为 null，`kind` 为 null，`/api/diff` 返回 null，前端显示选择文件页面。`meta.uploaded` 为 `{"left": bool, "right": bool}`，表示该侧是否为上传副本。

`version` 每次重新计算加 1。前端收到 update 后重新拉取 meta/diff，并尽量保持当前 sheet、滚动位置和选中项。
