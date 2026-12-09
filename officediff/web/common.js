// Shared helpers: escaping, Chinese labels for change props, value formatting.

export const esc = (s) =>
  String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

export function colLetter(n) {
  if (!n) return "";
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export const PROP_LABELS = {
  value: "值",
  formula: "公式",
  "font.name": "字体",
  "font.ascii": "西文字体",
  "font.eastAsia": "中文字体",
  "font.size": "字号",
  "font.bold": "加粗",
  "font.italic": "倾斜",
  "font.strike": "删除线",
  "font.dstrike": "双删除线",
  "font.underline": "下划线",
  "font.color": "字体颜色",
  "font.vertAlign": "上标/下标",
  "font.caps": "全部大写",
  "font.smallCaps": "小型大写",
  "font.hidden": "隐藏文字",
  "font.highlight": "突出显示",
  "font.shading": "文字底纹",
  "font.spacing": "字符间距",
  "fill.color": "填充颜色",
  "fill.pattern": "填充图案",
  "border.left": "左边框",
  "border.right": "右边框",
  "border.top": "上边框",
  "border.bottom": "下边框",
  "align.horizontal": "水平对齐",
  "align.vertical": "垂直对齐",
  "align.wrap": "自动换行",
  "align.shrink": "缩小字体填充",
  "align.indent": "缩进",
  "align.rotation": "文字旋转",
  number_format: "数字格式",
  "protection.locked": "锁定",
  freeze_panes: "冻结窗格",
  tab_color: "标签颜色",
  merge: "合并单元格",
  merges: "合并单元格",
  conditional_formatting: "条件格式",
  data_validation: "数据验证",
  "para.style": "段落样式",
  "para.align": "段落对齐",
  "para.indent.left": "左缩进",
  "para.indent.right": "右缩进",
  "para.indent.firstLine": "首行缩进",
  "para.indent.hanging": "悬挂缩进",
  "para.spacing.before": "段前间距",
  "para.spacing.after": "段后间距",
  "para.spacing.line": "行距",
  "para.spacing.lineRule": "行距规则",
  "para.outline": "大纲级别",
  "para.keepNext": "与下段同页",
  "para.pageBreakBefore": "段前分页",
  "para.shading": "段落底纹",
  "table.style": "表格样式",
  "table.width": "表格宽度",
  "table.align": "表格对齐",
  label: "编号",
  "para.numbering": "列表格式",
  "cell.shading": "单元格底纹",
  "cell.width": "单元格宽度",
  "cell.span": "合并列数",
  "cell.vmerge": "纵向合并",
  "table.layout": "表格布局",
  "table.indent": "表格缩进",
};

export function propLabel(p) {
  if (PROP_LABELS[p]) return PROP_LABELS[p];
  let m = /^col_width\.(.+)$/.exec(p);
  if (m) return `列宽 ${m[1]}`;
  m = /^table\.border\.(.+)$/.exec(p);
  if (m) return `表格边框（${m[1]}）`;
  m = /^row_height\.(.+)$/.exec(p);
  if (m) return `行高 ${m[1]}`;
  m = /^(col|row)_hidden\.(.+)$/.exec(p);
  if (m) return `${m[1] === "col" ? "列" : "行"} ${m[2]} 隐藏`;
  return p;
}

const VALUE_WORDS = {
  left: "左对齐", center: "居中", right: "右对齐", both: "两端对齐", justify: "两端对齐",
  distribute: "分散对齐", distributed: "分散对齐", top: "顶端", bottom: "底端",
  general: "常规", fill: "填充", centerContinuous: "跨列居中",
  single: "单线", double: "双线", singleAccounting: "会计单线", doubleAccounting: "会计双线",
  superscript: "上标", subscript: "下标", auto: "倍数", exact: "固定值", atLeast: "最小值",
  thin: "细线", medium: "中线", thick: "粗线", dashed: "虚线", dotted: "点线", hair: "极细线",
  mediumDashed: "中虚线", dashDot: "点划线", mediumDashDot: "中点划线", dashDotDot: "双点划线",
  slantDashDot: "斜点划线", mediumDashDotDot: "中双点划线",
};

const COLOR_RE = /^#[0-9A-Fa-f]{6}$/;

/** Only allow #hex colours into inline styles. */
export const cssColor = (c, dflt = "transparent") => (typeof c === "string" && /^#[0-9A-Fa-f]{3,8}$/.test(c) ? c : dflt);

export function swatch(color) {
  return `<span class="sw" style="background:${cssColor(color)}"></span>`;
}

const PT_PROPS = /^(font\.size|font\.spacing|para\.indent|para\.spacing\.(before|after))/;

/** Human-friendly HTML for a change value. */
export function fmtValue(v, prop = "") {
  if (v === null || v === undefined) return `<span class="nil">（无）</span>`;
  if (v === true) return "是";
  if (v === false) return "否";
  if (typeof v === "number") {
    const n = Number.isInteger(v) ? String(v) : String(+v.toFixed(3));
    if (PT_PROPS.test(prop)) return `${n} pt`;
    if (prop === "para.spacing.line") return n;
    return n;
  }
  const s = String(v);
  if (COLOR_RE.test(s)) return `${swatch(s)}<code>${s.toUpperCase()}</code>`;
  if (prop.startsWith("border.")) {
    const [style, color] = s.split(/\s+/);
    const w = VALUE_WORDS[style] || style;
    return `<span class="bdsample bd-${esc(style)}" style="border-bottom-color:${cssColor(color, "#000")}"></span>${esc(w)}${color ? " " + swatch(color) + `<code>${esc(color)}</code>` : ""}`;
  }
  if (VALUE_WORDS[s] && !["value", "formula", "font.name", "font.ascii", "font.eastAsia"].includes(prop))
    return `${esc(VALUE_WORDS[s])} <span class="muted">${esc(s)}</span>`;
  if (prop === "formula" || prop === "number_format") return `<code>${esc(s)}</code>`;
  return esc(s);
}

export function changeTable(changes, extraRows = "") {
  if (!changes?.length && !extraRows) return "";
  const rows = (changes || [])
    .map(
      (c) =>
        `<tr><th>${esc(propLabel(c.prop))}<span class="propkey">${esc(c.prop)}</span></th><td class="cl">${fmtValue(c.l, c.prop)}</td><td class="cr">${fmtValue(c.r, c.prop)}</td></tr>`,
    )
    .join("");
  return `<table class="chg"><thead><tr><th>属性</th><th>左</th><th>右</th></tr></thead><tbody>${extraRows}${rows}</tbody></table>`;
}

export function changeTooltip(changes) {
  return (changes || [])
    .map((c) => `<div><b>${esc(propLabel(c.prop))}</b>：${fmtValue(c.l, c.prop)} → ${fmtValue(c.r, c.prop)}</div>`)
    .join("");
}

export function fmtTime(iso) {
  if (!iso) return "";
  return iso.replace("T", " ");
}

export function fmtSize(n) {
  if (n == null) return "";
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}
