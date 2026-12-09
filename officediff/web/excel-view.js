// Excel sheet view: two virtualised grids sharing one vertical scroll position.
//
// Layout (per pane):  [fixed area: row numbers + frozen cols] [h-scroll area]
// each area stacks header / frozen-rows band / body.  The whole stage is
// sticky inside one vertical scroller whose spacer gives the total height;
// body layers are translated by -scrollTop, and only the rows/cols near the
// viewport are rendered.

import { esc, colLetter, changeTable, fmtValue, cssColor } from "./common.js";
import { Overview } from "./overview.js";

const HDR_H = 22;
const SEP_H = 24;
const BUF_ROWS = 24;
const BUF_COLS = 3;
const pt2px = (pt) => (pt * 4) / 3;
const wch2px = (w) => Math.max(6, Math.round(w * 7 + 5));

const D_LABEL = { value: "内容修改", format: "仅格式变化", both: "内容和格式修改", added: "新增", removed: "删除", same: "相同" };
const KIND_SYM = { mod: "≠", fmt: "≈", added: "+", removed: "−" };

const BORDER_CSS = {
  thin: "1px solid", hair: "1px solid", medium: "2px solid", thick: "3px solid",
  dashed: "1px dashed", mediumDashed: "2px dashed", dotted: "1px dotted", double: "3px double",
  dashDot: "1px dashed", mediumDashDot: "2px dashed", dashDotDot: "1px dotted",
  mediumDashDotDot: "2px dotted", slantDashDot: "2px dashed",
};

function borderCss(v) {
  if (!v) return null;
  const [st, color] = String(v).split(/\s+/);
  return `${BORDER_CSS[st] || "1px solid"} ${cssColor(color, "#000")}`;
}

// single quotes: these strings go into style="..." attributes
const FONT_STACK = `'Calibri','Carlito','Microsoft YaHei','PingFang SC','Noto Sans CJK SC','Noto Sans SC',sans-serif`;
function fontFamily(name) {
  return name ? `'${String(name).replace(/['"<>&]/g, "")}',${FONT_STACK}` : FONT_STACK;
}

function bsearch(arr, x, n) {
  // largest i in [0, n) with arr[i] <= x
  let lo = 0, hi = n - 1, ans = 0;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (arr[mid] <= x) { ans = mid; lo = mid + 1; } else hi = mid - 1;
  }
  return ans;
}

let measureCtx = null;
function textWidth(text, font) {
  if (!measureCtx) measureCtx = document.createElement("canvas").getContext("2d");
  measureCtx.font = font;
  return measureCtx.measureText(text).width;
}

export class ExcelView {
  constructor(app, host, sheet, sheetIndex) {
    this.app = app;
    this.host = host;
    this.sheet = sheet;
    this.sheetIndex = sheetIndex;
    this.filter = app.filter;
    this.expanded = new Set();
    this.sel = null; // {type, ar, ac, ar1, ...}
    this.rendered = null;
    this._raf = 0;
    this._prep();
    this._buildDom();
    this._layout();
    this.overview = new Overview(this.ovCanvas, this);
    this._render(true);
  }

  // ------------------------------------------------------------------ data
  _prep() {
    const s = this.sheet;
    const rows = (this.rows = s.rows || []);
    const cols = (this.cols = s.cols || []);
    this.styles = s.styles || [];
    const nR = (this.nR = rows.length);
    let nC = (this.nC = cols.length);
    this.cellAt = new Array(nR);
    for (const c of s.cells || []) {
      let m = this.cellAt[c.ar];
      if (!m) m = this.cellAt[c.ar] = new Map();
      m.set(c.ac, c);
    }
    // column geometry (same widths on both sides so the panes line up)
    this.colW = new Float64Array(nC);
    this.colX = new Float64Array(nC + 1);
    for (let i = 0; i < nC; i++) {
      const c = cols[i];
      this.colW[i] = Math.max(c.l != null ? this._colPx(c.wl, "l") : 0, c.r != null ? this._colPx(c.wr, "r") : 0) || this._colPx(null, "l");
      this.colX[i + 1] = this.colX[i] + this.colW[i];
    }
    nC = this._addSpillColumns();
    // row kinds
    this.rowKind = new Array(nR);
    for (let ar = 0; ar < nR; ar++) {
      const r = rows[ar];
      if (r.l == null) { this.rowKind[ar] = "added"; continue; }
      if (r.r == null) { this.rowKind[ar] = "removed"; continue; }
      let k = "same";
      const m = this.cellAt[ar];
      if (m) {
        for (const c of m.values()) {
          if (c.d === "same") continue;
          const col = cols[c.ac];
          if (!col || col.l == null || col.r == null) continue;
          if (c.d === "format") { if (k === "same") k = "fmt"; } else { k = "mod"; break; }
        }
      }
      this.rowKind[ar] = k;
    }
    // frozen panes -> aligned counts (max of both sides so rows stay aligned)
    const frozen = (list, side, n) => {
      if (!n) return 0;
      let cnt = 0;
      for (let i = 0; i < list.length; i++) if (list[i][side] != null && list[i][side] <= n) cnt = i + 1;
      return cnt;
    };
    const fl = s.freeze_l || [0, 0], fr = s.freeze_r || [0, 0];
    this.F = Math.min(nR, Math.max(frozen(rows, "l", fl[0]), frozen(rows, "r", fr[0])));
    this.FC = Math.min(nC, Math.max(frozen(cols, "l", fl[1]), frozen(cols, "r", fr[1])));
    // merges: map covered cell -> merge, per side
    this.merge = { l: new Map(), r: new Map() };
    this.mergeList = { l: s.merges_l || [], r: s.merges_r || [] };
    for (const side of ["l", "r"]) {
      for (const m of this.mergeList[side]) {
        for (let a = m[0]; a <= m[2]; a++) for (let b = m[1]; b <= m[3]; b++) this.merge[side].set(a * nC + b, m);
      }
    }
    // row-number column width
    let maxNum = 1;
    for (const r of rows) maxNum = Math.max(maxNum, r.l || 0, r.r || 0);
    this.rnW = Math.max(34, String(maxNum).length * 8 + 14);
    this.fixedW = this.rnW + this.colX[this.FC];
    this.scrollW = this.colX[nC] - this.colX[this.FC];
    this._units();
    this._display();
  }

  /** Excel column width (``width`` units: digits of the default font,
   *  padding included) to pixels. */
  _colPx(w, side) {
    const s = this.sheet;
    const mdw = s["mdw_" + side] || s.mdw_l || s.mdw_r;
    if (!mdw) return wch2px(w ?? 8.43); // old payloads
    const dw = s["dw_" + side] ?? s.dw_l ?? s.dw_r ?? 8.43;
    return Math.max(0, Math.trunc((w ?? dw) * mdw + 0.5)) || 6;
  }

  /** Text that runs past the last used column is still visible in Excel
   *  (the sheet goes on to XFD).  Append empty columns so it is here too. */
  _addSpillColumns() {
    const nC0 = this.nC;
    if (!nC0) return nC0;
    const total = this.colX[nC0];
    let need = total;
    for (let ar = 0; ar < this.nR; ar++) {
      const m = this.cellAt[ar];
      if (!m) continue;
      for (const c of m.values()) {
        for (const side of ["l", "r"]) {
          const cd = c[side];
          if (!cd || cd.t !== "s" || !cd.v) continue;
          const x = this.colX[c.ac];
          // cheap upper bound (CJK at 20pt ≈ 27px/char) before measuring
          if (x + cd.v.length * 27 <= need) continue;
          const st = this._styleCss(cd.s);
          if (st.wrap || st.shrink || this._spillDir(st.h) !== "r") continue;
          need = Math.max(need, x + textWidth(cd.v, st.font) + 12 + (st.indent || 0));
        }
      }
    }
    if (need <= total) return nC0;
    let lastL = 0, lastR = 0;
    for (const c of this.cols) { lastL = Math.max(lastL, c.l || 0); lastR = Math.max(lastR, c.r || 0); }
    const w = Math.max(this._colPx(null, "l"), this._colPx(null, "r"));
    const add = Math.min(Math.ceil((need - total) / w) + 1, 16384 - Math.max(lastL, lastR), 2000);
    if (add <= 0) return nC0;
    const n = nC0 + add;
    const colW = new Float64Array(n), colX = new Float64Array(n + 1);
    colW.set(this.colW);
    colX.set(this.colX);
    for (let i = nC0; i < n; i++) {
      const k = i - nC0 + 1;
      this.cols.push({ l: lastL + k, r: lastR + k, status: "same", spill: true });
      colW[i] = w;
      colX[i + 1] = colX[i] + w;
    }
    this.colW = colW;
    this.colX = colX;
    return (this.nC = n);
  }

  /** Which way a text cell overflows: "r" (left/general), "l" (right), "c" (center), null (none). */
  _spillDir(h) {
    if (!h || h === "general" || h === "left") return "r";
    if (h === "right") return "l";
    if (h === "center") return "c";
    return null;
  }

  /** Overflowing text of one row/side: Map srcAc -> {x0, x1} in colX space.
   *  Like Excel, text runs over neighbours without a value (fills included)
   *  and stops at a neighbour with a value, a merged cell or the frozen-column
   *  edge. */
  _rowSpills(side, ar) {
    const key = ar * 2 + (side === "l" ? 0 : 1);
    if (!this._spills) this._spills = new Map();
    let out = this._spills.get(key);
    if (out) return out;
    out = new Map();
    const m = this.cellAt[ar];
    const row = this.rows[ar];
    if (m && row[side] != null) {
      const mergeMap = this.merge[side];
      const nC = this.nC;
      const blocked = (ac) => {
        if (mergeMap.size && mergeMap.has(ar * nC + ac)) return true;
        const cd = m.get(ac)?.[side];
        return !!(cd && cd.v !== "" && cd.v != null);
      };
      for (const c of m.values()) {
        const cd = c[side];
        if (!cd || cd.t !== "s" || !cd.v) continue;
        const ac = c.ac;
        if (this.cols[ac][side] == null || (mergeMap.size && mergeMap.has(ar * nC + ac))) continue;
        const st = this._styleCss(cd.s);
        if (st.h === "centerContinuous" && !st.wrap) {
          // "Center across selection": centred over the following empty
          // cells that carry the same alignment.
          let a = ac + 1;
          while (a < nC && !blocked(a) && this._styleCss(m.get(a)?.[side]?.s).h === "centerContinuous") a++;
          if (a > ac + 1) {
            const x0 = this.colX[ac], x1 = this.colX[a];
            const tw = textWidth(cd.v, st.font) + 7;
            out.set(ac, { x0, x1, fit: st.shrink && tw > x1 - x0 ? (x1 - x0 - 7) / (tw - 7) : 0 });
            continue;
          }
        }
        const dir = this._spillDir(st.h);
        if (st.wrap || st.shrink || !dir) continue;
        const x0 = this.colX[ac], x1 = this.colX[ac + 1];
        // surely fits: even full-width glyphs (≈1em, +bold) take ≤ 1.5 × size(pt) px
        if (cd.v.length * st.size * 1.5 + 7 + (st.indent || 0) < x1 - x0) continue;
        const tw = textWidth(cd.v, st.font) + 7 + (st.indent || 0);
        if (tw <= x1 - x0 + 0.5) continue;
        const lo = 0, hi = nC;
        let L = x0, R = x1;
        if (dir === "r" || dir === "c") {
          const want = dir === "r" ? x0 + tw : x1 + (tw - (x1 - x0)) / 2;
          for (let a = ac + 1; a < hi && R < want && !blocked(a); a++) R = this.colX[a + 1];
          R = Math.min(R, want);
        }
        if (dir === "l" || dir === "c") {
          const want = dir === "l" ? x1 - tw : x0 - (tw - (x1 - x0)) / 2;
          for (let a = ac - 1; a >= lo && L > want && !blocked(a); a--) L = this.colX[a];
          L = Math.max(L, want);
        }
        if (dir === "c") { const e = Math.min(x0 - L, R - x1); L = x0 - e; R = x1 + e; }
        if (R - L > x1 - x0 + 0.5) out.set(ac, { x0: L, x1: R });
      }
    }
    this._spills.set(key, out);
    return out;
  }

  _units() {
    const u = [];
    const s = this.sheet;
    if (s.sheet_changes?.length) u.push({ type: "sheet" });
    this.cols.forEach((c, ac) => {
      if (c.l == null || c.r == null) u.push({ type: "col", ac, k: c.l == null ? "added" : "removed" });
    });
    let ar = 0;
    while (ar < this.nR) {
      const k = this.rowKind[ar];
      if (k === "added" || k === "removed") {
        const a0 = ar;
        while (ar + 1 < this.nR && this.rowKind[ar + 1] === k) ar++;
        u.push({ type: "rows", ar: a0, ar1: ar, k });
      } else if (k !== "same") {
        const m = this.cellAt[ar];
        const list = [...m.values()].filter((c) => {
          const col = this.cols[c.ac];
          return c.d !== "same" && col.l != null && col.r != null;
        });
        list.sort((a, b) => a.ac - b.ac);
        for (const c of list) u.push({ type: "cell", ar, ac: c.ac, k: c.d === "format" ? "fmt" : "mod" });
      }
      ar++;
    }
    this.units = u;
  }

  _rowH(ar) {
    const r = this.rows[ar];
    const h = Math.max(r.l != null ? r.hl ?? 15 : 0, r.r != null ? r.hr ?? 15 : 0) || 15;
    return Math.max(8, Math.round(pt2px(h)));
  }

  _display() {
    const f = this.filter;
    const ent = [];
    const vis = (ar) => f === "all" || (f === "diff" ? this.rowKind[ar] !== "same" : this.rowKind[ar] === "same");
    let ar = this.F;
    while (ar < this.nR) {
      if (vis(ar)) { ent.push({ ar }); ar++; continue; }
      const a0 = ar;
      while (ar < this.nR && !vis(ar)) ar++;
      if (this.expanded.has(a0)) for (let x = a0; x < ar; x++) ent.push({ ar: x, exp: true });
      else ent.push({ sep: true, from: a0, to: ar - 1, n: ar - a0 });
    }
    this.ent = ent;
    const tops = (this.tops = new Float64Array(ent.length + 1));
    this.dispIdx = new Int32Array(this.nR).fill(-1);
    for (let i = 0; i < ent.length; i++) {
      const e = ent[i];
      e.h = e.sep ? SEP_H : this._rowH(e.ar);
      tops[i + 1] = tops[i] + e.h;
      if (!e.sep) this.dispIdx[e.ar] = i;
    }
    this.bodyTotal = tops[ent.length];
    // frozen band
    this.fent = [];
    let y = 0;
    for (let a = 0; a < this.F; a++) {
      const h = this._rowH(a);
      this.fent.push({ ar: a, h, top: y });
      y += h;
    }
    this.frozenH = y;
    this._marks = null;
  }

  // ------------------------------------------------------------------- DOM
  _paneHtml(side) {
    const band = (cls) =>
      `<div class="xl-hdr"><div class="lay ${cls}-hdr"></div></div>` +
      `<div class="xl-frz"><div class="lay ${cls}-frz"></div></div>` +
      `<div class="xl-body"><div class="lay ${cls}-body"></div></div>`;
    return `<div class="xl-pane" data-side="${side}">
      <div class="xl-fixed">${band("fx")}<div class="xl-hpad"></div></div>
      <div class="xl-scroll"><div class="xl-canvas">${band("sc")}</div></div>
    </div>`;
  }

  _buildDom() {
    this.host.innerHTML = `<div class="xl-main">
      <div class="xl-vscroll"><div class="xl-stage">
        ${this._paneHtml("l")}
        <div class="xl-gutter"><div class="xl-hdr"></div><div class="xl-frz"><div class="lay g-frz"></div></div><div class="xl-body"><div class="lay g-body"></div></div><div class="xl-hpad"></div></div>
        ${this._paneHtml("r")}
      </div><div class="xl-spacer"></div></div>
      <canvas class="overview"></canvas>
    </div>`;
    const q = (s, el = this.host) => el.querySelector(s);
    this.vscroll = q(".xl-vscroll");
    this.spacer = q(".xl-spacer");
    this.ovCanvas = q("canvas.overview");
    this.panes = {};
    for (const side of ["l", "r"]) {
      const p = q(`.xl-pane[data-side=${side}]`);
      this.panes[side] = {
        el: p,
        fixed: q(".xl-fixed", p),
        scroll: q(".xl-scroll", p),
        canvas: q(".xl-canvas", p),
        fxHdr: q(".fx-hdr", p), fxFrz: q(".fx-frz", p), fxBody: q(".fx-body", p),
        scHdr: q(".sc-hdr", p), scFrz: q(".sc-frz", p), scBody: q(".sc-body", p),
        bodyEl: q(".xl-scroll .xl-body", p),
      };
    }
    this.gFrz = q(".g-frz");
    this.gBody = q(".g-body");

    this.vscroll.addEventListener("scroll", () => this._schedule());
    let syncing = false;
    for (const side of ["l", "r"]) {
      const other = side === "l" ? "r" : "l";
      this.panes[side].scroll.addEventListener("scroll", () => {
        if (syncing) { syncing = false; return; }
        const x = this.panes[side].scroll.scrollLeft;
        if (this.panes[other].scroll.scrollLeft !== x) {
          syncing = true;
          this.panes[other].scroll.scrollLeft = x;
        }
        this._schedule();
      });
      // vertical wheel over the h-scroll area -> main vertical scroller
      this.panes[side].scroll.addEventListener(
        "wheel",
        (e) => {
          if (Math.abs(e.deltaY) > Math.abs(e.deltaX) && !e.shiftKey) {
            this.vscroll.scrollTop += e.deltaMode === 1 ? e.deltaY * 20 : e.deltaY;
            e.preventDefault();
          }
        },
        { passive: false },
      );
    }
    this.host.querySelector(".xl-stage").addEventListener("click", (e) => this._onClick(e));
    this.ro = new ResizeObserver(() => {
      this._layout();
      this._render(true);
    });
    this.ro.observe(this.vscroll);
  }

  _layout() {
    const p0 = this.panes.l;
    const hbar = p0.scroll.offsetHeight - p0.scroll.clientHeight;
    for (const side of ["l", "r"]) {
      const p = this.panes[side];
      p.fixed.style.width = this.fixedW + "px";
      p.canvas.style.width = Math.max(this.scrollW, 1) + "px";
      p.el.style.setProperty("--frz-h", this.frozenH + "px");
    }
    this.host.querySelector(".xl-gutter").style.setProperty("--frz-h", this.frozenH + "px");
    this.host.querySelectorAll(".xl-hpad").forEach((el) => (el.style.height = hbar + "px"));
    this.host.querySelectorAll(".xl-frz").forEach((el) => (el.style.height = this.frozenH + "px"));
    this.viewH = Math.max(0, p0.bodyEl.clientHeight);
    this.viewW = p0.scroll.clientWidth;
    this.spacer.style.height = Math.max(0, this.bodyTotal - this.viewH) + "px";
  }

  destroy() {
    this.ro?.disconnect();
    this.overview?.destroy();
    cancelAnimationFrame(this._raf);
    this.host.innerHTML = "";
  }

  // ---------------------------------------------------------------- render
  _schedule() {
    if (this._raf) return;
    this._raf = requestAnimationFrame(() => {
      this._raf = 0;
      this._render(false);
    });
  }

  _colRange() {
    const x0 = this.panes.l.scroll.scrollLeft + this.colX[this.FC];
    const x1 = x0 + this.viewW;
    let c0 = bsearch(this.colX, x0, this.nC);
    let c1 = bsearch(this.colX, x1, this.nC);
    return [Math.max(this.FC, c0), Math.max(this.FC, Math.min(this.nC - 1, c1))];
  }

  _render(force) {
    const top = this.vscroll.scrollTop;
    const n = this.ent.length;
    const i0 = n ? bsearch(this.tops, top, n) : 0;
    const i1 = n ? bsearch(this.tops, top + this.viewH, n) : -1;
    const [c0, c1] = this._colRange();
    const R = this.rendered;
    if (force || !R || i0 < R.i0 || i1 > R.i1 || c0 < R.c0 || c1 > R.c1) {
      this.rendered = {
        i0: Math.max(0, i0 - BUF_ROWS),
        i1: Math.min(n - 1, i1 + BUF_ROWS),
        c0: Math.max(this.FC, c0 - BUF_COLS),
        c1: Math.min(this.nC - 1, c1 + BUF_COLS),
      };
      this._paint();
    }
    const t = `translateY(${-top}px)`;
    for (const side of ["l", "r"]) {
      this.panes[side].fxBody.style.transform = t;
      this.panes[side].scBody.style.transform = t;
    }
    this.gBody.style.transform = t;
    this.overview?.draw();
  }

  _paint() {
    const R = this.rendered;
    const body = [];
    for (let i = R.i0; i <= R.i1; i++) body.push({ ...this.ent[i], top: this.tops[i] });
    const fixedCols = [];
    for (let ac = 0; ac < this.FC; ac++) fixedCols.push(ac);
    const scCols = [];
    for (let ac = R.c0; ac <= R.c1; ac++) scCols.push(ac);
    const fxX = (ac) => this.rnW + this.colX[ac];
    const scX = (ac) => this.colX[ac] - this.colX[this.FC];
    for (const side of ["l", "r"]) {
      const p = this.panes[side];
      p.fxHdr.innerHTML = this._hdrHtml(side, fixedCols, fxX, true);
      p.scHdr.innerHTML = this._hdrHtml(side, scCols, scX, false);
      p.fxFrz.innerHTML = this._rowsHtml(side, this.fent, fixedCols, fxX, true, true);
      p.scFrz.innerHTML = this._rowsHtml(side, this.fent, scCols, scX, false, true);
      p.fxBody.innerHTML = this._rowsHtml(side, body, fixedCols, fxX, true, false);
      p.scBody.innerHTML = this._rowsHtml(side, body, scCols, scX, false, false);
      const grid = this._gridGradient(scCols, scX);
      p.scFrz.style.setProperty("--grid", grid);
      p.scBody.style.setProperty("--grid", grid);
      const fgrid = this._gridGradient(fixedCols, fxX);
      p.fxFrz.style.setProperty("--grid", fgrid);
      p.fxBody.style.setProperty("--grid", fgrid);
    }
    this.gFrz.innerHTML = this._gutterHtml(this.fent);
    this.gBody.innerHTML = this._gutterHtml(body);
  }

  _gridGradient(cols, X) {
    if (!cols.length) return "none";
    const stops = [];
    for (const ac of cols) {
      const x = X(ac) + this.colW[ac];
      stops.push(`transparent ${x - 1}px`, `var(--gridline) ${x - 1}px`, `var(--gridline) ${x}px`, `transparent ${x}px`);
    }
    return `linear-gradient(90deg,${stops.join(",")})`;
  }

  _hdrHtml(side, cols, X, fixed) {
    const out = [];
    if (fixed) out.push(`<div class="xh corner" style="left:0;width:${this.rnW}px">${side === "l" ? "左" : "右"}</div>`);
    const selAc = this.sel && (this.sel.type === "cell" || this.sel.type === "col") ? this.sel.ac : -1;
    for (const ac of cols) {
      const c = this.cols[ac];
      const num = c[side];
      const hid = side === "l" ? c.hidden_l : c.hidden_r;
      let cls = "xh";
      if (num == null) cls += " gap";
      else if (c.status === "added" || c.status === "removed") cls += " k-" + c.status;
      else if (c.status === "modified") cls += " k-mod";
      if (hid) cls += " hid";
      if (ac === selAc) cls += " selcol";
      out.push(
        `<div class="${cls}" style="left:${X(ac)}px;width:${this.colW[ac]}px" title="${num == null ? "此侧无此列" : (hid ? "隐藏列 " : "") + colLetter(num)}">${num == null ? "" : colLetter(num)}</div>`,
      );
    }
    return out.join("");
  }

  _gutterHtml(entries) {
    const out = [];
    const selRows = this._selRows();
    for (const e of entries) {
      if (e.sep) { out.push(`<div class="gm sep" style="top:${e.top}px;height:${e.h}px"></div>`); continue; }
      const k = this.rowKind[e.ar];
      const sel = selRows && e.ar >= selRows[0] && e.ar <= selRows[1];
      if (k === "same" && !sel) continue;
      out.push(`<div class="gm k-${k}${sel ? " sel" : ""}" style="top:${e.top}px;height:${e.h}px">${sel && e.ar === selRows[0] ? "▶" : KIND_SYM[k] || ""}</div>`);
    }
    return out.join("");
  }

  _selRows() {
    const s = this.sel;
    if (!s) return null;
    if (s.type === "cell") return [s.ar, s.ar];
    if (s.type === "rows") return [s.ar, s.ar1];
    return null;
  }

  _styleCss(si) {
    if (!this._sc) this._sc = new Map();
    let v = this._sc.get(si);
    if (v) return v;
    const st = this.styles[si] || {};
    const css = [];
    const tx = [];
    // a filled cell hides the gridlines, including the row's bottom one
    if (st["fill.color"]) css.push(`background:${cssColor(st["fill.color"])}`);
    else if (st["fill.pattern"]) css.push(`background:repeating-linear-gradient(45deg,#ddd 0 2px,transparent 2px 4px)`);
    if (st["font.name"]) tx.push(`font-family:${fontFamily(st["font.name"])}`);
    const size = st["font.size"] ?? 11;
    if (size !== 11) tx.push(`font-size:${+size || 11}pt`);
    if (st["font.bold"]) tx.push("font-weight:700");
    if (st["font.italic"]) tx.push("font-style:italic");
    const deco = [];
    if (st["font.underline"]) deco.push("underline");
    if (st["font.strike"]) deco.push("line-through");
    if (deco.length) tx.push(`text-decoration:${deco.join(" ")}`);
    if (st["font.underline"] === "double" || st["font.underline"] === "doubleAccounting") tx.push("text-decoration-style:double");
    if (st["font.color"]) tx.push(`color:${cssColor(st["font.color"], "#000")}`);
    const va = st["align.vertical"];
    tx.push(`align-items:${va === "top" ? "flex-start" : va === "center" || va === "justify" || va === "distributed" ? "center" : "flex-end"}`);
    if (st["align.wrap"]) tx.push("white-space:pre-wrap;word-break:break-all");
    if (st["align.indent"]) tx.push(`padding-left:${3 + st["align.indent"] * 9}px`);
    const bd = [];
    for (const side of ["left", "right", "top", "bottom"]) {
      const b = borderCss(st["border." + side]);
      if (b) bd.push(`border-${side}:${b}`);
    }
    const font = `${st["font.italic"] ? "italic " : ""}${st["font.bold"] ? "700 " : ""}${size}pt ${fontFamily(st["font.name"])}`;
    v = { cell: css.join(";"), tx: tx.join(";"), bd: bd.join(";"), h: st["align.horizontal"], wrap: !!st["align.wrap"], font, va: st["font.vertAlign"], indent: (st["align.indent"] || 0) * 9, shrink: !!st["align.shrink"] && !st["align.wrap"], size: +size || 11, general: !st.number_format || st.number_format === "General" };
    this._sc.set(si, v);
    return v;
  }

  _justify(h, t) {
    if (h === "center" || h === "centerContinuous") return "center";
    if (h === "right") return "flex-end";
    if (h === "left" || h === "fill" || h === "justify" || h === "distributed") return "flex-start";
    return t === "n" || t === "d" ? "flex-end" : t === "b" || t === "e" ? "center" : "flex-start";
  }

  /** Numbers never overflow in Excel: General ones lose digits (then go
   *  scientific), formatted ones and dates show "####". */
  _fitNumber(cd, st, w) {
    const room = w - 7;
    if (room <= 0 || textWidth(cd.v, st.font) <= room) return cd.v;
    const raw = cd.raw;
    if (cd.t === "n" && st.general && typeof raw === "number" && isFinite(raw)) {
      const fits = (t) => textWidth(t, st.font) <= room;
      const a = Math.abs(raw);
      if (a >= 1e-4 && a < 1e11) {
        for (let p = 10; p >= 1; p--) {
          let t = raw.toPrecision(p);
          if (t.includes("e")) break;
          if (t.includes(".")) t = t.replace(/\.?0+$/, "");
          if (fits(t)) return t;
        }
      }
      for (let d = 5; d >= 0; d--) {
        const [m, e] = raw.toExponential(d).split("e");
        const t = `${d ? m.replace(/\.?0+$/, "") : m}E${e[0] === "-" ? "-" : "+"}${e.replace(/^[-+]/, "").padStart(2, "0")}`;
        if (fits(t)) return t;
      }
    }
    const hw = textWidth("#", st.font) || 7;
    return "#".repeat(Math.max(1, Math.floor(room / hw)));
  }

  _cellInner(cd, st, w) {
    const just = this._justify(st.h, cd.t);
    let text = esc((cd.t === "n" || cd.t === "d") && w && !st.wrap && !st.shrink ? this._fitNumber(cd, st, w) : cd.v);
    let fit = "";
    if (st.shrink && cd.v && w) {
      // "Shrink to fit": Excel scales the font down until the text fits.
      const tw = textWidth(cd.v, st.font) + st.indent;
      const room = w - 7;
      if (tw > room && room > 0) fit = `;font-size:${Math.max(1, (st.size * room) / tw).toFixed(2)}pt`;
    }
    if (st.va === "superscript") text = `<sup>${text}</sup>`;
    else if (st.va === "subscript") text = `<sub>${text}</sub>`;
    const title = cd.f ? ` title="${esc(cd.f)}"` : "";
    const fc = cd.c ? `;color:${cd.c}` : ""; // colour from the number format ([Red])
    return `<div class="tx" style="justify-content:${just};${st.tx}${fit}${fc}"${title}>${text}</div>`;
  }

  _rowsHtml(side, entries, cols, X, fixed, frozenBand) {
    const out = [];
    const nC = this.nC;
    const W = cols.length ? X(cols[cols.length - 1]) + this.colW[cols[cols.length - 1]] : fixed ? this.rnW : 0;
    const selRows = this._selRows();
    const mergeMap = this.merge[side];
    const sel = this.sel;
    for (const e of entries) {
      if (e.sep) {
        const lbl = this.filter === "same" ? `省略 ${e.n} 行差异` : `省略 ${e.n} 行相同内容`;
        out.push(
          `<div class="xsep" data-sep="${e.from}" style="top:${e.top}px;height:${e.h}px;width:${Math.max(W, 1)}px">` +
            (fixed ? `<span class="lbl">⋯</span>` : `<span class="lbl sticky">… ${lbl} …（点击展开）</span>`) +
            `</div>`,
        );
        continue;
      }
      const ar = e.ar;
      const row = this.rows[ar];
      const num = row[side];
      const kind = this.rowKind[ar];
      const isSelRow = selRows && ar >= selRows[0] && ar <= selRows[1];
      if (num == null) {
        out.push(`<div class="xr gap" style="top:${e.top}px;height:${e.h}px;width:${W}px">${fixed ? `<div class="rn gap" style="width:${this.rnW}px"></div>` : ""}</div>`);
        continue;
      }
      const hidden = side === "l" ? row.hidden_l : row.hidden_r;
      const parts = [];
      if (fixed) {
        parts.push(
          `<div class="rn k-${kind}${isSelRow ? " selrow" : ""}${hidden ? " hid" : ""}" style="width:${this.rnW}px" title="${hidden ? "隐藏行 " : ""}第 ${num} 行">${num}</div>`,
        );
      }
      const m = this.cellAt[ar];
      const bothRow = row.l != null && row.r != null;
      const spills = this._rowSpills(side, ar);
      const masks = [];
      const rowFmt = row["s" + side];
      for (let ci = 0; ci < cols.length; ci++) {
        const ac = cols[ci];
        const col = this.cols[ac];
        const x = X(ac);
        const w = this.colW[ac];
        if (col[side] == null) {
          parts.push(`<div class="xc gapc" style="left:${x}px;width:${w}px"></div>`);
          continue;
        }
        if (mergeMap.size && mergeMap.has(ar * nC + ac)) continue;
        const c = m && m.get(ac);
        const cd = c && c[side];
        if (!cd) {
          // no cell in the file: Excel paints the row's (else the column's) format
          const fs = rowFmt ?? col["s" + side];
          if (fs != null) {
            const fst = this._styleCss(fs);
            if (fst.cell || fst.bd) {
              parts.push(`<div class="xc${fst.cell ? " fill" : ""}" style="left:${x}px;width:${w}px;${fst.cell}">${fst.bd ? `<div class="bd" style="${fst.bd}"></div>` : ""}</div>`);
            }
          }
          if (!c) continue;
        }
        let cls = "xc";
        if (bothRow && c.d !== "same" && col.l != null && col.r != null) {
          cls += c.d === "format" ? " df" : c.d === "added" ? " da" : c.d === "removed" ? " dr" : " dv";
        }
        if (!cd) {
          if (cls !== "xc") parts.push(`<div class="${cls} empty" data-ac="${ac}" style="left:${x}px;width:${w}px"></div>`);
          continue;
        }
        const st = this._styleCss(cd.s);
        const spilled = spills.has(ac);
        parts.push(
          `<div class="${cls}${st.cell ? " fill" : ""}" style="left:${x}px;width:${w}px;${st.cell}">` +
            (st.bd ? `<div class="bd" style="${st.bd}"></div>` : "") +
            (spilled ? "" : this._cellInner(cd, st, w)) +
            `</div>`,
        );
      }
      // Overflowing text: a mask under the cells hides the gridlines it runs
      // over (fills of the neighbours stay visible), the text goes on top.
      if (spills.size && cols.length) {
        const off = X(cols[0]) - this.colX[cols[0]];
        const vx0 = this.colX[cols[0]], vx1 = this.colX[cols[cols.length - 1] + 1];
        for (const [ac, b] of spills) {
          if (b.x1 <= vx0 || b.x0 >= vx1) continue;
          const cd = m.get(ac)[side];
          const st = this._styleCss(cd.s);
          const left = b.x0 + off, width = b.x1 - b.x0;
          masks.push(`<div class="xsm" style="left:${left}px;width:${width - 1}px"></div>`);
          const d = bothRow && this.cols[ac].l != null && this.cols[ac].r != null ? m.get(ac).d : "same";
          const em = d === "value" || d === "both" || d === "added" || d === "removed" ? " em" : "";
          const title = cd.f ? ` title="${esc(cd.f)}"` : "";
          let text = esc(cd.v);
          if (st.va === "superscript") text = `<sup>${text}</sup>`;
          else if (st.va === "subscript") text = `<sub>${text}</sub>`;
          parts.push(
            `<div class="xc xsp${em}" style="left:${left}px;width:${width}px"><div class="tx" style="justify-content:${this._justify(st.h, cd.t)};${st.tx}${b.fit ? `;font-size:${Math.max(1, st.size * b.fit).toFixed(2)}pt` : ""}${cd.c ? `;color:${cd.c}` : ""}"${title}>${text}</div></div>`,
          );
        }
      }
      if (masks.length) parts.unshift(...masks);
      out.push(
        `<div class="xr k-${kind}${e.exp ? " exp" : ""}${hidden ? " hid" : ""}" data-ar="${ar}" style="top:${e.top}px;height:${e.h}px;width:${W}px">${parts.join("")}</div>`,
      );
    }
    // merged ranges (drawn above the rows so they can span several)
    out.push(this._mergesHtml(side, entries, cols, X, frozenBand));
    // selection box
    if (sel) out.push(this._selHtml(side, entries, cols, X, fixed, frozenBand));
    return out.join("");
  }

  _rowTopIn(ar, frozenBand) {
    if (frozenBand) return ar < this.F ? this.fent[ar].top : null;
    const i = this.dispIdx[ar];
    return i < 0 ? null : this.tops[i];
  }

  _mergeBox(m, cols, X, frozenBand) {
    const top = this._rowTopIn(m[0], frozenBand);
    if (top == null) return null;
    let bottom = top;
    for (let a = m[0]; a <= m[2]; a++) {
      const t = this._rowTopIn(a, frozenBand);
      if (t == null || Math.abs(t - bottom) > 0.5) break;
      bottom = t + this._rowH(a);
    }
    // full geometry; the area's overflow clips the part outside it
    const left = X(m[1]);
    return { top, left, width: X(m[3]) + this.colW[m[3]] - left, height: bottom - top };
  }

  _mergesHtml(side, entries, cols, X, frozenBand) {
    const list = this.mergeList[side];
    if (!list.length || !entries.length || !cols.length) return "";
    const firstAr = entries.find((e) => !e.sep)?.ar ?? 0;
    const lastAr = [...entries].reverse().find((e) => !e.sep)?.ar ?? -1;
    const out = [];
    for (const m of list) {
      if (m[2] < firstAr || m[0] > lastAr) continue;
      if (frozenBand !== m[0] < this.F) continue;
      if (m[3] < cols[0] || m[1] > cols[cols.length - 1]) continue;
      const box = this._mergeBox(m, cols, X, frozenBand);
      if (!box) continue;
      const c = this.cellAt[m[0]]?.get(m[1]);
      const cd = c?.[side];
      let cls = "xc xm";
      if (c && c.d !== "same" && this.rows[m[0]].l != null && this.rows[m[0]].r != null) cls += c.d === "format" ? " df" : " dv";
      let inner = "", css = "background:#fff";
      if (cd) {
        const st = this._styleCss(cd.s);
        css = st.cell || "background:#fff";
        inner = (st.bd ? `<div class="bd" style="${st.bd}"></div>` : "") + this._cellInner(cd, st, box.width);
      }
      out.push(`<div class="${cls}" data-ar="${m[0]}" data-ac="${m[1]}" style="top:${box.top}px;left:${box.left}px;width:${box.width}px;height:${box.height}px;${css}">${inner}</div>`);
    }
    return out.join("");
  }

  _selHtml(side, entries, cols, X, fixed, frozenBand) {
    const s = this.sel;
    const W = cols.length ? X(cols[cols.length - 1]) + this.colW[cols[cols.length - 1]] : this.rnW;
    const cls = `selbox${s.cursor ? " cursor" : ""}`;
    if (s.type === "cell") {
      if (frozenBand !== s.ar < this.F) return "";
      if (!cols.includes(s.ac)) {
        // highlight the row number only (fixed area)
        return "";
      }
      const m = this.merge[side].get(s.ar * this.nC + s.ac);
      let box;
      if (m) box = this._mergeBox(m, cols, X, frozenBand);
      if (!box) {
        const top = this._rowTopIn(s.ar, frozenBand);
        if (top == null) return "";
        box = { top, left: X(s.ac), width: this.colW[s.ac], height: this._rowH(s.ar) };
      }
      return `<div class="${cls}" style="top:${box.top - 1}px;left:${box.left - 1}px;width:${box.width + 1}px;height:${box.height + 1}px"></div>`;
    }
    if (s.type === "rows") {
      if (frozenBand) return "";
      const t0 = this._rowTopIn(s.ar, false);
      const t1 = this._rowTopIn(s.ar1, false);
      if (t0 == null || t1 == null) return "";
      return `<div class="${cls}" style="top:${t0 - 1}px;left:0;width:${W}px;height:${t1 + this._rowH(s.ar1) - t0 + 1}px"></div>`;
    }
    if (s.type === "col") {
      if (!cols.includes(s.ac) || !entries.length) return "";
      const last = entries[entries.length - 1];
      const t0 = entries[0].top;
      return `<div class="${cls} colsel" style="top:${t0}px;left:${X(s.ac) - 1}px;width:${this.colW[s.ac] + 1}px;height:${last.top + last.h - t0}px"></div>`;
    }
    return "";
  }

  // ------------------------------------------------------------ interaction
  _onClick(e) {
    const sep = e.target.closest("[data-sep]");
    if (sep) {
      this.expanded.add(+sep.dataset.sep);
      this._rebuild();
      return;
    }
    const rowEl = e.target.closest(".xr[data-ar], .xm[data-ar]");
    const hdr = e.target.closest(".xh");
    let ar = rowEl ? +rowEl.dataset.ar : null;
    // column from x position
    const pane = e.target.closest(".xl-pane");
    if (!pane) return;
    const side = pane.dataset.side;
    const p = this.panes[side];
    let ac = null;
    const fixedRect = p.fixed.getBoundingClientRect();
    if (e.clientX < fixedRect.right) {
      const x = e.clientX - fixedRect.left - this.rnW;
      if (x >= 0) ac = bsearch(this.colX, x, this.nC);
    } else {
      const r = p.canvas.getBoundingClientRect();
      const x = e.clientX - r.left + this.colX[this.FC];
      ac = bsearch(this.colX, x, this.nC);
    }
    if (e.target.closest(".xm")) ac = +e.target.closest(".xm").dataset.ac;
    if (hdr && ac != null) {
      const i = this.units.findIndex((u) => u.type === "col" && u.ac === ac);
      if (i >= 0) return this.app.selectUnit(i);
      return;
    }
    if (ar == null) return;
    // merged anchor
    const m = ac != null && this.merge[side].get(ar * this.nC + ac);
    if (m) { ar = m[0]; ac = m[1]; }
    let i = this.units.findIndex((u) => u.type === "cell" && u.ar === ar && u.ac === ac);
    if (i < 0) i = this.units.findIndex((u) => u.type === "rows" && ar >= u.ar && ar <= u.ar1);
    if (i < 0 && ac != null) i = this.units.findIndex((u) => u.type === "col" && u.ac === ac);
    if (i >= 0) return this.app.selectUnit(i);
    // plain cell: show as cursor
    this.app.selectUnit(-1, { type: "cell", ar, ac: ac ?? 0, cursor: true });
  }

  _rebuild() {
    const top = this.vscroll.scrollTop;
    const anchorAr = this.ent[bsearch(this.tops, top, this.ent.length)]?.ar;
    this._display();
    this._layout();
    if (anchorAr != null && this.dispIdx[anchorAr] >= 0) this.vscroll.scrollTop = this.tops[this.dispIdx[anchorAr]];
    this.overview.invalidate();
    this._render(true);
  }

  setFilter(f) {
    if (this.filter === f) return;
    this.filter = f;
    this.expanded.clear();
    this._rebuild();
  }

  /** Select a unit (index into this.units) or a free cursor target. */
  select(i, target, { scroll = true } = {}) {
    this.sel = i >= 0 ? this.units[i] : target || null;
    if (this.sel && scroll) this._scrollTo(this.sel);
    this.overview.draw();
    this._render(true);
  }

  _ensureVisible(ar) {
    if (ar < this.F || this.dispIdx[ar] >= 0) return;
    // expand the separator that hides it
    for (const e of this.ent) if (e.sep && ar >= e.from && ar <= e.to) this.expanded.add(e.from);
    this._display();
    this._layout();
    this.overview.invalidate();
  }

  _scrollTo(u) {
    let ar = null, ar1 = null;
    if (u.type === "cell") ar = ar1 = u.ar;
    else if (u.type === "rows") { ar = u.ar; ar1 = u.ar1; }
    if (ar != null) {
      this._ensureVisible(ar);
      if (ar1 !== ar) this._ensureVisible(ar1);
      if (ar >= this.F) {
        const t0 = this.tops[this.dispIdx[ar]];
        const t1 = this.tops[this.dispIdx[ar1]] + this._rowH(ar1);
        const target = (t0 + t1) / 2 - this.viewH / 2;
        this.vscroll.scrollTop = Math.max(0, Math.min(target, t0));
      }
    }
    const ac = u.type === "cell" || u.type === "col" ? u.ac : null;
    if (ac != null && ac >= this.FC) {
      const x = this.colX[ac] - this.colX[this.FC];
      const w = this.colW[ac];
      const sl = this.panes.l.scroll.scrollLeft;
      if (x < sl || x + w > sl + this.viewW) {
        const nx = Math.max(0, x - this.viewW / 3);
        this.panes.l.scroll.scrollLeft = nx;
        this.panes.r.scroll.scrollLeft = nx;
      }
    }
  }

  // ------------------------------------------------------------- overview
  metrics() {
    return { total: this.bodyTotal, top: this.vscroll.scrollTop, view: this.viewH };
  }
  marks() {
    if (this._marks) return this._marks;
    const out = [];
    let prev = null;
    for (let i = 0; i < this.ent.length; i++) {
      const e = this.ent[i];
      if (e.sep) { prev = null; continue; }
      const k = this.rowKind[e.ar];
      if (k === "same") { prev = null; continue; }
      if (prev && prev.k === k && Math.abs(prev.y + prev.h - this.tops[i]) < 0.5) prev.h += e.h;
      else out.push((prev = { y: this.tops[i], h: e.h, k }));
    }
    return (this._marks = out);
  }
  selected() {
    const r = this._selRows();
    if (!r || r[0] < this.F) return null;
    const i0 = this.dispIdx[r[0]], i1 = this.dispIdx[r[1]];
    if (i0 < 0 || i1 < 0) return null;
    return { y: this.tops[i0], h: this.tops[i1] + this.ent[i1].h - this.tops[i0] };
  }
  scrollTo(top) {
    this.vscroll.scrollTop = top;
  }

  // ---------------------------------------------------------------- state
  getState() {
    return {
      top: this.vscroll.scrollTop,
      left: this.panes.l.scroll.scrollLeft,
      sel: this.sel ? { ...this.sel } : null,
      expanded: [...this.expanded],
    };
  }
  restoreState(st) {
    if (!st) return;
    st.expanded?.forEach((x) => this.expanded.add(x));
    if (st.expanded?.length) this._rebuild();
    this.vscroll.scrollTop = st.top;
    this.panes.l.scroll.scrollLeft = st.left;
    this.panes.r.scroll.scrollLeft = st.left;
    this._render(true);
  }
  /** Find the unit index best matching a previous selection. */
  matchUnit(old) {
    if (!old) return -1;
    const eq = (u) =>
      u.type === old.type &&
      (old.type === "sheet" || (old.type === "col" ? u.ac === old.ac : old.type === "rows" ? u.ar === old.ar : u.ar === old.ar && u.ac === old.ac));
    let i = this.units.findIndex(eq);
    if (i >= 0) return i;
    // nearest unit at or after the old row
    if (old.ar != null) i = this.units.findIndex((u) => u.ar != null && u.ar >= old.ar);
    return i;
  }

  // -------------------------------------------------------------- details
  _addr(ar, ac, side) {
    const r = this.rows[ar]?.[side];
    const c = this.cols[ac]?.[side];
    return r != null && c != null ? colLetter(c) + r : "—";
  }

  detailsHtml(i, target) {
    const u = i >= 0 ? this.units[i] : target;
    if (!u) return this.sheetSummaryHtml();
    const s = this.sheet;
    if (u.type === "sheet") {
      return { title: "工作表级差异", body: changeTable(s.sheet_changes) };
    }
    if (u.type === "col") {
      const c = this.cols[u.ac];
      const t = c.l == null ? `右侧新增第 ${colLetter(c.r)} 列` : `左侧第 ${colLetter(c.l)} 列在右侧已删除`;
      const cells = [];
      for (let ar = 0; ar < this.nR && cells.length < 8; ar++) {
        const cell = this.cellAt[ar]?.get(u.ac);
        const cd = cell?.[c.l == null ? "r" : "l"];
        if (cd && cd.v !== "") cells.push(`<li><span class="muted">${this._addr(ar, u.ac, c.l == null ? "r" : "l")}</span> ${esc(cd.v)}</li>`);
      }
      return { title: t, kind: u.k, body: cells.length ? `<ul class="vals">${cells.join("")}</ul>` : "" };
    }
    if (u.type === "rows") {
      const side = u.k === "added" ? "r" : "l";
      const a = this.rows[u.ar][side], b = this.rows[u.ar1][side];
      const n = u.ar1 - u.ar + 1;
      const t = u.k === "added" ? `右侧新增 ${n} 行（第 ${a}${n > 1 ? "–" + b : ""} 行）` : `左侧删除 ${n} 行（第 ${a}${n > 1 ? "–" + b : ""} 行）`;
      const lines = [];
      for (let ar = u.ar; ar <= u.ar1 && lines.length < 6; ar++) {
        const m = this.cellAt[ar];
        const vals = m ? [...m.values()].filter((c) => c[side]?.v).sort((x, y) => x.ac - y.ac).map((c) => esc(c[side].v)) : [];
        lines.push(`<li><span class="muted">第 ${this.rows[ar][side]} 行</span> ${vals.join(" <span class=\"muted\">|</span> ")}</li>`);
      }
      if (n > 6) lines.push(`<li class="muted">… 共 ${n} 行</li>`);
      return { title: t, kind: u.k, body: `<ul class="vals">${lines.join("")}</ul>` };
    }
    // cell
    const c = this.cellAt[u.ar]?.get(u.ac);
    const addr = `左 ${this._addr(u.ar, u.ac, "l")} ↔ 右 ${this._addr(u.ar, u.ac, "r")}`;
    if (!c) return { title: `单元格 ${addr}`, body: `<div class="muted pad">两侧均为空单元格</div>` };
    const l = c.l, r = c.r;
    const changed = new Set((c.changes || []).map((x) => x.prop));
    const ctx = [];
    if (!changed.has("value"))
      ctx.push(`<tr class="ctx"><th>值</th><td class="cl">${esc(l?.v ?? "")}</td><td class="cr">${esc(r?.v ?? "")}</td></tr>`);
    if (!changed.has("formula") && (l?.f || r?.f))
      ctx.push(`<tr class="ctx"><th>公式</th><td class="cl">${fmtValue(l?.f ?? null, "formula")}</td><td class="cr">${fmtValue(r?.f ?? null, "formula")}</td></tr>`);
    const kind = c.d === "format" ? "fmt" : c.d === "same" ? "same" : c.d === "added" ? "added" : c.d === "removed" ? "removed" : "mod";
    return {
      title: `单元格 ${addr} · ${D_LABEL[c.d] || ""}`,
      kind,
      body: changeTable(c.changes, ctx.join("")) || `<div class="muted pad">无差异</div>`,
    };
  }

  sheetSummaryHtml() {
    const s = this.sheet.summary || {};
    return {
      title: `工作表「${this.sheet.name_r ?? this.sheet.name_l}」`,
      body: `<div class="pad">内容修改 ${s.value ?? 0} 处 · 仅格式 ${s.format ?? 0} 处 · 新增行 ${s.added_rows ?? 0} · 删除行 ${s.removed_rows ?? 0} · 新增列 ${s.added_cols ?? 0} · 删除列 ${s.removed_cols ?? 0} · 工作表级 ${s.sheet_changes ?? 0}</div>`,
    };
  }
}
