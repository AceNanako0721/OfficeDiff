// Word view: aligned blocks rendered as document-like rows, one CSS grid row
// per aligned item (left | gutter | right), so both sides share row heights
// and scroll together.  Tables are flattened into one aligned row per table
// row; cell contents are paired item by item and height-equalised.

import { esc, changeTable, changeTooltip, propLabel, fmtValue, cssColor } from "./common.js";
import { Overview } from "./overview.js";

const ST_LABEL = { modified: "修改", added: "新增", removed: "删除", same: "相同", fmt: "仅格式变化" };
const KIND_SYM = { mod: "≠", fmt: "≈", added: "+", removed: "−" };
// single quotes: these strings go into style="..." attributes
const BODY_FONT = `'Calibri','Carlito','DengXian','等线','Microsoft YaHei','PingFang SC','Noto Sans CJK SC',sans-serif`;
const twip2px = (t) => t / 15;

function kindOf(it) {
  if (it.status === "added" || it.status === "removed") return it.status;
  if (it.status === "modified") return it.fmt_only ? "fmt" : "mod";
  return "same";
}

export class WordView {
  constructor(app, host, result) {
    this.app = app;
    this.host = host;
    this.res = result;
    this.filter = app.filter;
    this.expanded = new Set();
    this.selIdx = -1;
    this.fmtList = [];
    this._rcss = new Map();
    this._pcss = new Map();
    this._flatten();
    this.host.innerHTML = `<div class="wd-main"><div class="wd-scroll"><div class="wd-doc"></div></div><canvas class="overview"></canvas></div>`;
    this.scroller = host.querySelector(".wd-scroll");
    this.doc = host.querySelector(".wd-doc");
    this.overview = new Overview(host.querySelector("canvas.overview"), this);
    this.scroller.addEventListener("scroll", () => this.overview.draw());
    this.doc.addEventListener("click", (e) => this._onClick(e));
    this.doc.addEventListener("mouseover", (e) => {
      const s = e.target.closest("[data-fid]");
      if (s) app.showTooltip(`<div class="tt-title">格式变化</div>${changeTooltip(this.fmtList[+s.dataset.fid])}`, s);
    });
    this.doc.addEventListener("mouseout", (e) => {
      if (e.target.closest("[data-fid]")) app.hideTooltip();
    });
    let w = 0;
    this.ro = new ResizeObserver(() => {
      if (this.scroller.clientWidth === w) return;
      w = this.scroller.clientWidth;
      clearTimeout(this._rt);
      this._rt = setTimeout(() => this._afterRender(), 60);
    });
    this.ro.observe(this.scroller);
    this._render();
  }

  destroy() {
    this.ro.disconnect();
    this.overview.destroy();
    this.host.innerHTML = "";
  }

  // ------------------------------------------------------------------ data
  _flatten() {
    const ent = [];
    const units = [];
    for (const part of this.res.parts || []) {
      ent.push({ type: "part", label: part.label || part.part, part: part.part });
      for (const it of part.items || []) {
        if (it.kind === "tbl") {
          const widths = this._tblWidths(it);
          const rows = it.rows || [];
          const cellChgRows = new Set((it.changes || []).filter((c) => c.row != null).map((c) => c.row));
          const tblChanges = (it.changes || []).filter((c) => c.row == null);
          rows.forEach((row, ri) => {
            const e = { type: "trow", tbl: it, row, ri, first: ri === 0, last: ri === rows.length - 1, widths, part: part.part };
            e.kind = kindOf(row);
            // modified row whose cell paragraphs differ only in formatting -> format-only
            if (e.kind === "mod" && (row.cells || []).every((c) => (c.items || []).every((x) => x.status === "same" || (x.status === "modified" && x.fmt_only))))
              e.kind = "fmt";
            if (e.kind === "same" && cellChgRows.has(ri)) e.kind = "fmt";
            if (ri === 0 && tblChanges.length && e.kind === "same") e.kind = "fmt";
            if (ri === 0) e.tblChanges = tblChanges;
            ent.push(e);
            if (e.kind !== "same") units.push(e);
          });
          if (!rows.length && it.status !== "same") {
            const e = { type: "trow", tbl: it, row: { status: it.status, cells: [] }, ri: 0, first: true, last: true, widths, kind: kindOf(it), part: part.part };
            ent.push(e);
            units.push(e);
          }
        } else {
          const e = { type: "p", item: it, kind: kindOf(it), part: part.part };
          ent.push(e);
          if (e.kind !== "same") units.push(e);
        }
      }
    }
    ent.forEach((e, i) => (e.idx = i));
    this.ent = ent;
    this.units = units;
  }

  _tblWidths(t) {
    // column widths per side from the first row with info (twip -> px)
    let n = 0;
    for (const r of t.rows || []) n = Math.max(n, (r.cells || []).length);
    return n;
  }

  // ---------------------------------------------------------------- styles
  _runCss(si) {
    let v = this._rcss.get(si);
    if (v !== undefined) return v;
    const s = this.res.rstyles?.[si] || {};
    const css = [];
    const fam = [s["font.ascii"], s["font.eastAsia"]].filter(Boolean).map((f) => `'${String(f).replace(/['"<>&]/g, "")}'`);
    if (fam.length) css.push(`font-family:${fam.join(",")},${BODY_FONT}`);
    if (s["font.size"]) css.push(`font-size:${s["font.size"]}pt`);
    if (s["font.bold"]) css.push("font-weight:700");
    if (s["font.italic"]) css.push("font-style:italic");
    const deco = [];
    if (s["font.underline"] && s["font.underline"] !== "none") deco.push("underline");
    if (s["font.strike"] || s["font.dstrike"]) deco.push("line-through");
    if (deco.length) css.push(`text-decoration-line:${deco.join(" ")}`);
    if (s["font.dstrike"] || s["font.underline"] === "double") css.push("text-decoration-style:double");
    if (s["font.color"]) css.push(`color:${cssColor(s["font.color"])}`);
    if (s["font.highlight"]) css.push(`background-color:${cssColor(s["font.highlight"])}`);
    else if (s["font.shading"]) css.push(`background-color:${cssColor(s["font.shading"])}`);
    if (s["font.vertAlign"] === "superscript") css.push("vertical-align:super;font-size:smaller");
    if (s["font.vertAlign"] === "subscript") css.push("vertical-align:sub;font-size:smaller");
    if (s["font.caps"]) css.push("text-transform:uppercase");
    if (s["font.smallCaps"]) css.push("font-variant:small-caps");
    if (s["font.hidden"]) css.push("opacity:.45;text-decoration:underline dotted");
    if (s["font.spacing"]) css.push(`letter-spacing:${s["font.spacing"]}pt`);
    v = css.join(";");
    this._rcss.set(si, v);
    return v;
  }

  _paraCss(pi) {
    let v = this._pcss.get(pi);
    if (v !== undefined) return v;
    const s = this.res.pstyles?.[pi] || {};
    const css = [];
    const al = s["para.align"];
    if (al) css.push(`text-align:${al === "both" || al === "distribute" ? "justify" : al}`);
    const left = (s["para.indent.left"] || 0);
    const hang = s["para.indent.hanging"] || 0;
    const first = s["para.indent.firstLine"] || 0;
    if (left) css.push(`padding-left:${left}pt`);
    if (s["para.indent.right"]) css.push(`padding-right:${s["para.indent.right"]}pt`);
    if (hang) css.push(`text-indent:-${hang}pt`);
    else if (first) css.push(`text-indent:${first}pt`);
    if (s["para.spacing.before"]) css.push(`margin-top:${s["para.spacing.before"]}pt`);
    if (s["para.spacing.after"] != null) css.push(`margin-bottom:${s["para.spacing.after"]}pt`);
    const line = s["para.spacing.line"];
    if (line) {
      if (s["para.spacing.lineRule"] === "exact") css.push(`line-height:${line}pt`);
      else if (s["para.spacing.lineRule"] === "atLeast") css.push(`line-height:max(${line}pt,1.2em)`);
      else css.push(`line-height:${(line * 1.2).toFixed(3)}`);
    }
    if (s["para.shading"]) css.push(`background:${cssColor(s["para.shading"])}`);
    if (s["para.pageBreakBefore"]) css.push("border-top:1px dashed #b9c2cf");
    v = css.join(";");
    this._pcss.set(pi, v);
    return v;
  }

  // ---------------------------------------------------------------- render
  _segsHtml(segs) {
    return (segs || [])
      .map((g) => {
        let inner;
        if (g.obj === "tab") inner = `<span class="w-tab">\t</span>`;
        else if (g.obj === "break") inner = "<br>";
        else if (g.obj === "image") inner = `<span class="w-img" title="图片${g.hash ? " " + esc(g.hash) : ""}">图片</span>`;
        else if (g.obj) inner = `<span class="w-obj">${esc(g.t)}</span>`;
        else inner = esc(g.t);
        const st = g.s != null ? this._runCss(g.s) : "";
        let cls = "sg";
        let extra = "";
        if (g.d === "del") cls += " sg-del";
        else if (g.d === "ins") cls += " sg-ins";
        else if (g.d === "fmt") {
          cls += " sg-fmt";
          this.fmtList.push(g.c || []);
          extra = ` data-fid="${this.fmtList.length - 1}"`;
        }
        return `<span class="${cls}" style="${st}"${extra}>${inner}</span>`;
      })
      .join("");
  }

  _paraHtml(sd, pairId) {
    if (!sd) return `<div class="wph" data-pair="${pairId}"></div>`;
    const label = sd.label ? `<span class="w-label">${esc(sd.label)}</span>` : "";
    const ps = this.res.pstyles?.[sd.ps] || {};
    const title = ps["para.style"] ? ` title="${esc(ps["para.style"])}"` : "";
    const segs = this._segsHtml(sd.segs);
    return `<div class="wp" data-pair="${pairId}" style="${this._paraCss(sd.ps)}"${title}>${label}${segs || "&#8203;"}</div>`;
  }

  _itemsHtml(items, side, pfx) {
    return (items || [])
      .map((it, k) => {
        const id = `${pfx}.${k}`;
        const kind = kindOf(it);
        const cls = kind === "same" || (it.kind !== "tbl" && !it[side]) ? "" : ` wk-${kind}`;
        if (it.kind === "tbl") {
          const has = (it.rows || []).some((r) => (r.cells || []).some((c) => c[side]));
          if (!has) return `<div class="wph" data-pair="${id}"></div>`;
          return `<div class="wnest${cls}" data-pair="${id}">${this._tableHtml(it, side, id)}</div>`;
        }
        return `<div class="wi${cls}">${this._paraHtml(it[side], id)}</div>`;
      })
      .join("");
  }

  _tableHtml(t, side, pfx) {
    const rows = (t.rows || [])
      .map((r, ri) => {
        if (!(r.cells || []).some((c) => c[side])) return "";
        return `<tr>${this._cellsHtml(r, side, `${pfx}.${ri}`)}</tr>`;
      })
      .join("");
    return `<table class="wt nested"><tbody>${rows}</tbody></table>`;
  }

  _cellsHtml(row, side, pfx) {
    return (row.cells || [])
      .map((c, ci) => {
        const info = c[side];
        if (!info) return `<td class="wc gapc"></td>`;
        if (info.vmerge === "continue") return `<td class="wc vcont"${info.span > 1 ? ` colspan="${info.span}"` : ""}></td>`;
        const st = [];
        if (info.width) st.push(`width:${twip2px(info.width)}px`);
        if (info.shading) st.push(`background:${cssColor(info.shading)}`);
        const span = info.span > 1 ? ` colspan="${info.span}"` : "";
        return `<td class="wc${info.vmerge === "restart" ? " vstart" : ""}"${span} style="${st.join(";")}">${this._itemsHtml(c.items, side, `${pfx}.${ci}`)}</td>`;
      })
      .join("");
  }

  _colgroup(row, side) {
    const cols = [];
    for (const c of row.cells || []) {
      const info = c[side] || c.l || c.r;
      const w = info?.width ? twip2px(info.width) : null;
      cols.push(`<col${w ? ` style="width:${w}px"` : ""}${info?.span > 1 ? ` span="${info.span}"` : ""}>`);
    }
    return `<colgroup>${cols.join("")}</colgroup>`;
  }

  _tableWidth(row, side) {
    let w = 0;
    for (const c of row.cells || []) {
      const info = c[side] || c.l || c.r;
      if (!info?.width) return null;
      w += twip2px(info.width);
    }
    return w;
  }

  _sideHtml(e, side) {
    if (e.type === "p") return this._paraHtml(e.item[side], `p${e.idx}`);
    // table row
    const r = e.row;
    const present = (r.cells || []).some((c) => c[side]) || (r.status !== "added" && side === "l") || (r.status !== "removed" && side === "r");
    if (!present || (side === "l" && r.status === "added") || (side === "r" && r.status === "removed"))
      return `<div class="wph trow"></div>`;
    const tw = this._tableWidth(r, side);
    const cls = `wt${e.first ? " first" : ""}${e.last ? " last" : ""}`;
    return `<table class="${cls}"${tw ? ` style="width:${tw}px"` : ""}>${this._colgroup(r, side)}<tbody><tr>${this._cellsHtml(r, side, `t${e.idx}`)}</tr></tbody></table>`;
  }

  _rowHtml(e) {
    if (e.type === "part") return `<div class="wpart" data-ent="${e.idx}"><span>${esc(e.label)}</span></div>`;
    const sel = this.selIdx >= 0 && this.units[this.selIdx] === e;
    const k = e.kind;
    const cls = `wr k-${k}${sel ? " sel" : ""}${e.type === "trow" ? " is-trow" : ""}${e.exp ? " exp" : ""}`;
    return `<div class="${cls}" data-ent="${e.idx}"><div class="wd l">${this._sideHtml(e, "l")}</div><div class="wg">${sel ? "▶" : KIND_SYM[k] || ""}</div><div class="wd r">${this._sideHtml(e, "r")}</div></div>`;
  }

  _visibleEntries() {
    const f = this.filter;
    if (f === "all") return this.ent.map((e) => ({ e }));
    const out = [];
    let hidden = [];
    const flush = () => {
      if (!hidden.length) return;
      const key = hidden[0].idx;
      if (this.expanded.has(key)) hidden.forEach((h) => out.push({ e: h, exp: true }));
      else out.push({ sep: true, n: hidden.length, key });
      hidden = [];
    };
    for (const e of this.ent) {
      if (e.type === "part") { flush(); out.push({ e }); continue; }
      const show = f === "diff" ? e.kind !== "same" : e.kind === "same";
      if (show) { flush(); out.push({ e }); } else hidden.push(e);
    }
    flush();
    return out;
  }

  _render() {
    this.fmtList = [];
    const html = this._visibleEntries()
      .map((v) => {
        if (v.sep) {
          const what = this.filter === "same" ? "处差异" : "段相同内容";
          return `<div class="wsep" data-sep="${v.key}"><span>… 省略 ${v.n} ${what} …（点击展开）</span></div>`;
        }
        v.e.exp = !!v.exp;
        return this._rowHtml(v.e);
      })
      .join("");
    this.doc.innerHTML = html || `<div class="empty-note">没有可显示的内容</div>`;
    this._afterRender();
  }

  _afterRender() {
    // equalise heights of paired items inside table cells
    const rows = this.doc.querySelectorAll(".wr.is-trow");
    const reset = [];
    for (const row of rows) {
      const L = row.querySelectorAll(".wd.l [data-pair]");
      if (!L.length) continue;
      const R = new Map();
      row.querySelectorAll(".wd.r [data-pair]").forEach((el) => R.set(el.dataset.pair, el));
      for (const a of L) {
        const b = R.get(a.dataset.pair);
        if (b) reset.push([a, b]);
      }
    }
    for (const [a, b] of reset) a.style.minHeight = b.style.minHeight = "";
    const hs = reset.map(([a, b]) => Math.max(a.offsetHeight, b.offsetHeight));
    reset.forEach(([a, b], i) => (a.style.minHeight = b.style.minHeight = hs[i] + "px"));
    this._measure();
  }

  _measure() {
    this._marks = [];
    this._pos = new Map();
    let prev = null;
    for (const el of this.doc.children) {
      const i = el.dataset.ent;
      if (i == null) { prev = null; continue; }
      const e = this.ent[+i];
      const y = el.offsetTop, h = el.offsetHeight;
      this._pos.set(e, { y, h });
      if (!e.kind || e.kind === "same") { prev = null; continue; }
      if (prev && prev.k === e.kind && Math.abs(prev.y + prev.h - y) < 1) prev.h += h;
      else this._marks.push((prev = { y, h, k: e.kind }));
    }
    this.total = this.doc.offsetHeight;
    this.overview.invalidate();
  }

  // ------------------------------------------------------------ interaction
  _onClick(e) {
    const sep = e.target.closest("[data-sep]");
    if (sep) {
      this.expanded.add(+sep.dataset.sep);
      const top = this.scroller.scrollTop;
      this._render();
      this.scroller.scrollTop = top;
      return;
    }
    const row = e.target.closest(".wr[data-ent]");
    if (!row) return;
    const ent = this.ent[+row.dataset.ent];
    const i = this.units.indexOf(ent);
    if (i >= 0) this.app.selectUnit(i);
    else this.app.selectUnit(-1, ent);
  }

  setFilter(f) {
    if (this.filter === f) return;
    const anchor = this._topEntry();
    this.filter = f;
    this.expanded.clear();
    this._render();
    const p = anchor && this._pos.get(anchor);
    if (p) this.scroller.scrollTop = p.y;
  }

  _topEntry() {
    const top = this.scroller.scrollTop;
    for (const [e, p] of this._pos || []) if (p.y + p.h > top) return e;
    return null;
  }

  select(i, target, { scroll = true } = {}) {
    const old = this.doc.querySelector(".wr.sel");
    this.selIdx = i;
    this.cursor = i < 0 ? target : null;
    const ent = i >= 0 ? this.units[i] : null;
    if (ent && !this._pos.has(ent)) {
      // hidden by filter: expand its separator
      const vis = this._visibleEntries();
      for (const v of vis) if (v.sep && ent.idx >= v.key && ent.idx < v.key + v.n) this.expanded.add(v.key);
      this._render();
    } else {
      if (old) {
        old.classList.remove("sel");
        const oe = this.ent[+old.dataset.ent];
        old.querySelector(".wg").textContent = KIND_SYM[oe.kind] || "";
      }
      const el = ent && this.doc.querySelector(`.wr[data-ent="${ent.idx}"]`);
      if (el) {
        el.classList.add("sel");
        el.querySelector(".wg").textContent = "▶";
      }
    }
    if (ent && scroll) {
      const p = this._pos.get(ent);
      if (p) this.scroller.scrollTop = p.y + p.h / 2 - this.scroller.clientHeight / 2;
    }
    this.overview.draw();
  }

  metrics() {
    return { total: this.total || 1, top: this.scroller.scrollTop, view: this.scroller.clientHeight };
  }
  marks() {
    return this._marks || [];
  }
  selected() {
    const ent = this.units[this.selIdx];
    return ent ? this._pos?.get(ent) || null : null;
  }
  scrollTo(top) {
    this.scroller.scrollTop = top;
  }

  getState() {
    const u = this.units[this.selIdx];
    return { top: this.scroller.scrollTop, sel: u ? this._key(u) : null, expanded: [...this.expanded] };
  }
  _key(e) {
    return { part: e.part, idx: e.idx, type: e.type, ri: e.ri };
  }
  restoreState(st) {
    if (!st) return;
    if (st.expanded?.length) {
      st.expanded.forEach((x) => this.expanded.add(x));
      this._render();
    }
    this.scroller.scrollTop = st.top;
  }
  matchUnit(old) {
    if (!old) return -1;
    let i = this.units.findIndex((u) => u.idx === old.idx && u.type === old.type);
    if (i < 0) i = this.units.findIndex((u) => u.idx >= old.idx);
    return i;
  }

  // -------------------------------------------------------------- details
  _plain(segs, mark) {
    return (segs || [])
      .map((g) => {
        const t = g.obj === "tab" ? "→" : g.obj === "break" ? "↵" : esc(g.t);
        if (g.d === mark) return `<span class="sg-${mark}">${t}</span>`;
        if (g.d === "fmt") return `<span class="sg-fmt">${t}</span>`;
        return t;
      })
      .join("");
  }

  _fmtRows(item) {
    // run-format changes per fmt segment (left side carries the same list)
    const out = [];
    const segs = item.l?.segs || item.r?.segs || [];
    for (const g of segs) {
      if (g.d !== "fmt" || !g.c) continue;
      const snip = g.t.length > 18 ? g.t.slice(0, 18) + "…" : g.t;
      for (const c of g.c)
        out.push(`<tr><th>${esc(propLabel(c.prop))}<span class="propkey">「${esc(snip)}」</span></th><td class="cl">${fmtValue(c.l, c.prop)}</td><td class="cr">${fmtValue(c.r, c.prop)}</td></tr>`);
    }
    return out.join("");
  }

  _paraDetails(it) {
    const textRow =
      `<tr class="${it.status === "same" ? "ctx" : ""}"><th>文字</th><td class="cl wtext">${it.l ? this._plain(it.l.segs, "del") : '<span class="nil">（无）</span>'}</td>` +
      `<td class="cr wtext">${it.r ? this._plain(it.r.segs, "ins") : '<span class="nil">（无）</span>'}</td></tr>`;
    const ps = (sd) => (sd ? this.res.pstyles?.[sd.ps]?.["para.style"] : null);
    const styleRow = ps(it.l) || ps(it.r) ? `<tr class="ctx"><th>段落样式</th><td class="cl">${esc(ps(it.l) ?? "")}</td><td class="cr">${esc(ps(it.r) ?? "")}</td></tr>` : "";
    return changeTable(it.changes, textRow + styleRow + this._fmtRows(it));
  }

  detailsHtml(i, target) {
    const e = i >= 0 ? this.units[i] : target;
    if (!e) {
      const s = this.res.summary || {};
      return { title: "文档", body: `<div class="pad">共 ${s.blocks ?? 0} 块 · 修改 ${s.modified ?? 0} · 仅格式 ${s.format ?? 0} · 新增 ${s.added ?? 0} · 删除 ${s.removed ?? 0}</div>` };
    }
    const partLabel = (this.res.parts.find((p) => p.part === e.part) || {}).label || "";
    if (e.type === "p") {
      const it = e.item;
      const st = e.kind === "fmt" ? ST_LABEL.fmt : ST_LABEL[it.status];
      return { title: `${partLabel} · 段落 · ${st}`, kind: e.kind, body: this._paraDetails(it) };
    }
    // table row
    const t = e.tbl;
    const rowLbl = `${partLabel} · 表格第 ${e.ri + 1} 行 · ${e.kind === "fmt" ? ST_LABEL.fmt : ST_LABEL[e.row.status] || ""}`;
    const parts = [];
    if (e.tblChanges?.length) parts.push(`<div class="dsub">表格属性</div>` + changeTable(e.tblChanges));
    const cellChg = (t.changes || []).filter((c) => c.row === e.ri);
    if (cellChg.length)
      parts.push(`<div class="dsub">单元格属性</div>` + changeTable(cellChg.map((c) => ({ ...c, prop: `${c.prop}` }))));
    (e.row.cells || []).forEach((c, ci) => {
      (c.items || []).forEach((it) => {
        if (it.status === "same" || it.kind !== "p") return;
        parts.push(`<div class="dsub">第 ${ci + 1} 列</div>` + this._paraDetails(it));
      });
    });
    return { title: rowLbl, kind: e.kind, body: parts.join("") || `<div class="muted pad">无单元格内容差异</div>` };
  }
}
