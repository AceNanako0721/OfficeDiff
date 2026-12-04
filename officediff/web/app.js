// App shell: toolbar, sheet tabs, details panel, keyboard, live updates.

import { esc, fmtTime, fmtSize, propLabel } from "./common.js";
import { ExcelView } from "./excel-view.js";
import { WordView } from "./word-view.js";
import { StartView } from "./start-view.js";

const $ = (s) => document.querySelector(s);

async function getJSON(url, opts) {
  const r = await fetch(url, { cache: "no-store", ...opts });
  const data = await r.json().catch(() => null);
  if (!r.ok) throw new Error(data?.error || `${r.status} ${r.statusText}`);
  return data;
}

class App {
  constructor() {
    this.meta = null;
    this.diff = null;
    this.view = null;
    this.sheetIdx = 0;
    this.sel = -1;
    this.target = null;
    this.filter = "all";
    this.version = -1;
    this.loading = false;
    this.mode = null; // "start" | "diff"
    this.start = null;
    this._bind();
    this._connect();
    this.reload(false);
  }

  // --------------------------------------------------------------- loading
  async reload(keep) {
    if (this.mode === "start" && keep) return; // don't yank the user off the start page
    if (this.loading) { this._again = keep; return; }
    this.loading = true;
    try {
      const meta = await getJSON("/api/meta");
      const diff = await getJSON("/api/diff");
      const prevState = keep && this.view ? this.view.getState() : null;
      const prevSheet = this.diff?.kind === "excel" ? this.diff.sheets[this.sheetIdx] : null;
      this.meta = meta;
      this.diff = diff;
      this.version = meta.version;
      this._renderMeta();
      if (!diff && !meta.demo) {
        this.showStart({ error: meta.error ? `比较失败：${meta.error}` : null });
        return;
      } else if (!diff) {
        this._setView(null);
        $("#view").innerHTML = `<div class="empty-note">没有可显示的结果</div>`;
      } else if (diff.kind === "excel") {
        let idx = 0;
        if (prevSheet) {
          const j = diff.sheets.findIndex((s) => s.name_l === prevSheet.name_l && s.name_r === prevSheet.name_r);
          idx = j >= 0 ? j : Math.min(this.sheetIdx, diff.sheets.length - 1);
        } else {
          const j = diff.sheets.findIndex((s) => s.status !== "same");
          idx = j >= 0 ? j : 0;
        }
        await this.loadSheet(idx, prevState);
      } else {
        this._setView(new WordView(this, this._viewHost(), diff), prevState);
      }
      if (keep) this.toast("已更新");
    } catch (err) {
      this.status(`加载失败：${err.message}`, true);
    } finally {
      this.loading = false;
      if (this._again !== undefined) {
        const k = this._again;
        this._again = undefined;
        this.reload(k);
      }
    }
  }

  // ------------------------------------------------------------ start page
  showStart({ error = null } = {}) {
    const m = this.meta || {};
    if (this.view) { this.view.destroy(); this.view = null; }
    if (this.start) this.start.destroy();
    this.mode = "start";
    document.body.classList.add("mode-start");
    this.status("");
    this.start = new StartView(this, $("#view"), {
      left: m.left, right: m.right, uploaded: m.uploaded, error, canReturn: !!this.diff,
    });
  }

  _closeStart() {
    if (this.start) { this.start.destroy(); this.start = null; }
    this.mode = "diff";
    document.body.classList.remove("mode-start");
  }

  leaveStart() {
    this._closeStart();
    this.reload(false);
  }

  enterDiff(meta) {
    this.version = meta.version;
    this.sheetIdx = 0;
    this.sel = -1;
    this.diff = null;
    this.leaveStart();
  }

  async quit() {
    this.quitting = true;
    try { await fetch("/api/quit", { method: "POST" }); } catch { /* already gone */ }
    if (this.es) this.es.close();
    document.body.innerHTML =
      `<div class="quit-note"><div class="brand">OfficeDiff</div><p>已退出，可以关闭此页面。</p><p class="muted">需要再次使用时，重新启动 OfficeDiff 即可。</p></div>`;
    document.title = "OfficeDiff（已退出）";
  }

  overlay(msg) {
    const o = $("#overlay");
    if (!msg) return o.classList.add("hidden");
    o.querySelector(".ov-text").textContent = msg;
    o.classList.remove("hidden");
  }

  _viewHost() {
    if (this.start) this._closeStart();
    if (this.view) {
      this.view.destroy();
      this.view = null;
    }
    const v = $("#view");
    v.innerHTML = "";
    return v;
  }

  async loadSheet(i, prevState = null) {
    this.sheetIdx = i;
    this._renderTabs();
    const meta = this.diff.sheets[i];
    let sheet;
    try {
      sheet = await getJSON(`/api/sheet/${i}`);
    } catch (err) {
      this.status(`读取工作表失败：${err.message}`, true);
      return;
    }
    this._renderSheetbar(sheet);
    this._setView(new ExcelView(this, this._viewHost(), sheet, i), prevState);
    if (!prevState) this.view.sheetSummary = meta;
  }

  _setView(v, prevState = null) {
    if (this.view && this.view !== v) this.view.destroy();
    this.view = v;
    this.sel = -1;
    this.target = null;
    if (!v) return this._renderNav();
    if (prevState) {
      v.restoreState(prevState);
      const i = v.matchUnit(prevState.sel);
      if (i >= 0) this.selectUnit(i, null, { scroll: false });
      else this._renderDetails();
    } else {
      this._renderDetails();
    }
    this._renderNav();
  }

  // ------------------------------------------------------------ selection
  selectUnit(i, target = null, opts = {}) {
    if (!this.view) return;
    this.sel = i;
    this.target = i >= 0 ? null : target;
    this.view.select(i, target, opts);
    this._renderNav();
    this._renderDetails();
  }

  async go(delta) {
    const v = this.view;
    if (!v) return;
    if (this.filter === "same") this.setFilter("all");
    const n = v.units.length;
    let next = this.sel < 0 ? (delta > 0 ? this._firstAfterCursor() : this._lastBeforeCursor()) : this.sel + delta;
    if (next >= 0 && next < n) return this.selectUnit(next);
    // move across sheets (Excel)
    if (this.diff?.kind === "excel") {
      const sheets = this.diff.sheets;
      for (let k = this.sheetIdx + delta; k >= 0 && k < sheets.length; k += delta) {
        if (sheets[k].status === "same") continue;
        await this.loadSheet(k);
        const m = this.view.units.length;
        if (m) this.selectUnit(delta > 0 ? 0 : m - 1);
        this.toast(`已切换到工作表「${sheets[k].name_r ?? sheets[k].name_l}」`);
        return;
      }
    }
    this.toast(delta > 0 ? "已经是最后一处差异" : "已经是第一处差异");
  }

  _firstAfterCursor() {
    const t = this.target;
    if (t && t.ar != null) {
      const i = this.view.units.findIndex((u) => u.ar != null && u.ar > t.ar);
      return i < 0 ? this.view.units.length : i;
    }
    if (t && t.idx != null) {
      const i = this.view.units.findIndex((u) => u.idx > t.idx);
      return i < 0 ? this.view.units.length : i;
    }
    return 0;
  }
  _lastBeforeCursor() {
    const t = this.target;
    const u = this.view.units;
    if (t && t.ar != null) { for (let i = u.length - 1; i >= 0; i--) if (u[i].ar != null && u[i].ar < t.ar) return i; return -1; }
    if (t && t.idx != null) { for (let i = u.length - 1; i >= 0; i--) if (u[i].idx < t.idx) return i; return -1; }
    return u.length - 1;
  }

  goEdge(last) {
    if (!this.view?.units.length) return;
    if (this.filter === "same") this.setFilter("all");
    this.selectUnit(last ? this.view.units.length - 1 : 0);
  }

  setFilter(f) {
    this.filter = f;
    document.querySelectorAll("#filter button").forEach((b) => b.classList.toggle("on", b.dataset.f === f));
    this.view?.setFilter(f);
  }

  // -------------------------------------------------------------- toolbar
  _bind() {
    $("#btn-open").onclick = () => this.showStart();
    $("#btn-quit").onclick = () => this.quit();
    $("#btn-prev").onclick = () => this.go(-1);
    $("#btn-next").onclick = () => this.go(1);
    $("#btn-first").onclick = () => this.goEdge(false);
    $("#btn-last").onclick = () => this.goEdge(true);
    document.querySelectorAll("#filter button").forEach((b) => (b.onclick = () => this.setFilter(b.dataset.f)));
    $("#btn-swap").onclick = () => this._post("/api/swap", {}, "正在互换左右…");
    const pop = $("#opts-pop");
    $("#btn-opts").onclick = (e) => {
      e.stopPropagation();
      pop.classList.toggle("hidden");
      if (!pop.classList.contains("hidden")) this._fillOptions();
    };
    pop.onclick = (e) => e.stopPropagation();
    document.addEventListener("click", () => pop.classList.add("hidden"));
    $("#opts-apply").onclick = () => {
      const o = {};
      pop.querySelectorAll("[data-opt]").forEach((cb) => {
        if (cb.dataset.opt === "values_only") o.compare_formatting = !cb.checked;
        else o[cb.dataset.opt] = cb.checked;
      });
      o.ignored_props = $("#opt-ignored").value.split(/[,，\s]+/).map((s) => s.trim()).filter(Boolean);
      pop.classList.add("hidden");
      this._post("/api/options", o, "正在重新比较…");
    };
    $("#details-toggle").onclick = () => {
      const d = $("#details");
      d.classList.toggle("collapsed");
      $("#details-toggle").textContent = d.classList.contains("collapsed") ? "▸" : "▾";
    };
    this._bindResizer();
    document.addEventListener("keydown", (e) => this._onKey(e));
  }

  _bindResizer() {
    const rz = $("#details-resizer");
    const d = $("#details");
    rz.addEventListener("pointerdown", (e) => {
      rz.setPointerCapture(e.pointerId);
      const y0 = e.clientY, h0 = d.offsetHeight;
      const move = (ev) => (d.style.height = Math.max(60, Math.min(window.innerHeight * 0.6, h0 - (ev.clientY - y0))) + "px");
      const up = () => {
        rz.removeEventListener("pointermove", move);
        rz.removeEventListener("pointerup", up);
      };
      rz.addEventListener("pointermove", move);
      rz.addEventListener("pointerup", up);
    });
  }

  _fillOptions() {
    const o = this.meta?.options || {};
    $("#opts-pop").querySelectorAll("[data-opt]").forEach((cb) => {
      cb.checked = cb.dataset.opt === "values_only" ? o.compare_formatting === false : !!o[cb.dataset.opt];
    });
    $("#opt-ignored").value = (o.ignored_props || []).join(", ");
  }

  async _post(url, body, msg) {
    this.status(msg);
    try {
      await getJSON(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
      // the SSE update triggers the reload; reload now as well in case events are down
      if (!this.es || this.es.readyState !== 1) this.reload(true);
    } catch (err) {
      this.status(`操作失败：${err.message}`, true);
      this.toast(err.message);
    }
  }

  _onKey(e) {
    if (this.mode === "start") return;
    const tag = e.target.tagName;
    if (tag === "INPUT" || tag === "TEXTAREA") return;
    const k = e.key;
    if ((e.altKey && k === "ArrowDown") || k === "F8" || (!e.ctrlKey && !e.altKey && !e.metaKey && (k === "n" || k === "N"))) {
      e.preventDefault();
      this.go(1);
    } else if ((e.altKey && k === "ArrowUp") || k === "F7" || (!e.ctrlKey && !e.altKey && !e.metaKey && (k === "p" || k === "P"))) {
      e.preventDefault();
      this.go(-1);
    } else if (k === "Home" && !e.altKey) {
      e.preventDefault();
      this.goEdge(false);
    } else if (k === "End" && !e.altKey) {
      e.preventDefault();
      this.goEdge(true);
    } else if (k === "Escape") {
      $("#opts-pop").classList.add("hidden");
      $("#tabs .tabs-menu")?.classList.add("hidden");
    } else if (this.diff?.kind === "excel" && e.ctrlKey && (k === "PageDown" || k === "PageUp")) {
      e.preventDefault();
      const n = this.diff.sheets.length;
      this.loadSheet((this.sheetIdx + (k === "PageDown" ? 1 : n - 1)) % n);
    }
  }

  // -------------------------------------------------------------- render
  _renderMeta() {
    const m = this.meta;
    const file = (f, side) => {
      if (!f) return `<span class="side-tag ${side}">${side === "l" ? "左" : "右"}</span><span class="muted">${m.demo ? "演示数据" : "（未选择）"}</span>`;
      return `<span class="side-tag ${side}">${side === "l" ? "左" : "右"}</span><span class="fname" title="${esc(f.path)}">${esc(f.name)}</span>` +
        `<span class="fmeta">${esc(fmtTime(f.mtime))}${f.size != null ? " · " + fmtSize(f.size) : ""}</span><span class="fpath">${esc(f.path)}</span>`;
    };
    $("#file-l").innerHTML = file(m.left, "l");
    $("#file-r").innerHTML = file(m.right, "r");
    const b = $("#banner");
    if (m.error) {
      b.innerHTML = `<b>比较出错：</b>${esc(m.error)}${this.diff ? "（显示的是上一次成功的结果）" : ""}`;
      b.classList.remove("hidden");
    } else b.classList.add("hidden");
    $("#btn-swap").disabled = !!m.demo;
    $("#btn-swap").title = m.demo ? "演示模式不支持互换" : "左右互换";
    const kind = m.kind === "excel" ? "Excel" : m.kind === "word" ? "Word" : "";
    this.status(`${kind}${m.demo ? "（演示）" : ""} · 比较于 ${fmtTime(m.computed_at)} · 版本 ${m.version}`);
    this._renderSummary();
    $("#tabs").classList.toggle("hidden", this.diff?.kind !== "excel");
    $("#sheetbar").classList.add("hidden");
    document.body.dataset.kind = m.kind || "";
  }

  _renderSummary() {
    const s = this.diff?.summary;
    if (!s) return ($("#summary").textContent = "");
    if (this.diff.kind === "excel") {
      $("#summary").innerHTML = `${s.sheets} 个工作表 · 内容修改 <b>${s.value}</b> · 仅格式 <b>${s.format}</b> · 新增行 <b>${s.added_rows}</b> · 删除行 <b>${s.removed_rows}</b>` +
        (s.added_cols || s.removed_cols ? ` · 列 +${s.added_cols}/−${s.removed_cols}` : "") + (s.sheet_changes ? ` · 工作表级 <b>${s.sheet_changes}</b>` : "");
    } else {
      $("#summary").innerHTML = `${s.blocks} 块 · 修改 <b>${s.modified}</b> · 仅格式 <b>${s.format}</b> · 新增 <b>${s.added}</b> · 删除 <b>${s.removed}</b>`;
    }
  }

  _sheetDiffCount(s) {
    const m = s.summary || {};
    return (m.value || 0) + (m.format || 0) + (m.added_rows || 0) + (m.removed_rows || 0) + (m.added_cols || 0) + (m.removed_cols || 0) + (m.sheet_changes || 0);
  }

  _renderTabs() {
    const tabs = $("#tabs");
    if (this.diff?.kind !== "excel") return tabs.classList.add("hidden");
    tabs.classList.remove("hidden");
    const items = this.diff.sheets.map((s, i) => {
      const name =
        s.name_l && s.name_r && s.name_l !== s.name_r
          ? `${esc(s.name_l)} → ${esc(s.name_r)}`
          : esc(s.name_r ?? s.name_l);
      const n = this._sheetDiffCount(s);
      const st = { added: "新增工作表", removed: "已删除的工作表", modified: `${n} 处差异`, same: "无差异" }[s.status];
      const cnt = s.status === "modified" ? `<span class="cnt">${n}</span>` : s.status === "added" ? `<span class="cnt">新</span>` : s.status === "removed" ? `<span class="cnt">删</span>` : "";
      return { i, name, st, cnt, status: s.status };
    });
    const keep = tabs.querySelector(".tabs-strip")?.scrollLeft || 0;
    tabs.innerHTML = `
      <div class="tabs-nav">
        <button class="tabs-btn" data-nav="-1" title="向左滚动工作表标签">◀</button>
        <button class="tabs-btn" data-nav="1" title="向右滚动工作表标签">▶</button>
        <button class="tabs-btn" data-nav="list" title="全部工作表（${items.length}）">☰</button>
      </div>
      <div class="tabs-strip">${items
        .map((t) => `<button class="tab st-${t.status}${t.i === this.sheetIdx ? " on" : ""}" data-i="${t.i}" title="${esc(t.st)}"><i class="dot"></i>${t.name}${t.cnt}</button>`)
        .join("")}</div>
      <div class="tabs-menu hidden">${items
        .map((t) => `<button class="tabs-item st-${t.status}${t.i === this.sheetIdx ? " on" : ""}" data-i="${t.i}" title="${esc(t.st)}"><i class="dot"></i><span class="nm">${t.name}</span>${t.cnt}</button>`)
        .join("")}</div>`;
    const strip = tabs.querySelector(".tabs-strip");
    const menu = tabs.querySelector(".tabs-menu");
    const pick = (b) => {
      menu.classList.add("hidden");
      if (b.dataset.i != this.sheetIdx) this.loadSheet(+b.dataset.i);
    };
    tabs.querySelectorAll(".tab, .tabs-item").forEach((b) => (b.onclick = () => pick(b)));
    const update = () => {
      const over = strip.scrollWidth > strip.clientWidth + 1;
      tabs.classList.toggle("overflow", over);
      tabs.querySelector('[data-nav="-1"]').disabled = strip.scrollLeft <= 0;
      tabs.querySelector('[data-nav="1"]').disabled = strip.scrollLeft + strip.clientWidth >= strip.scrollWidth - 1;
    };
    tabs.querySelectorAll("[data-nav]").forEach((b) => (b.onclick = (e) => {
      if (b.dataset.nav === "list") {
        e.stopPropagation();
        menu.classList.toggle("hidden");
        menu.querySelector(".on")?.scrollIntoView({ block: "nearest" });
      } else strip.scrollBy({ left: +b.dataset.nav * strip.clientWidth * 0.7, behavior: "smooth" });
    }));
    strip.onwheel = (e) => {
      if (strip.scrollWidth <= strip.clientWidth) return;
      e.preventDefault();
      strip.scrollLeft += Math.abs(e.deltaY) > Math.abs(e.deltaX) ? e.deltaY : e.deltaX;
    };
    strip.onscroll = update;
    if (!this._tabsRO) {
      this._tabsRO = new ResizeObserver(() => this._tabsUpdate?.());
      this._tabsRO.observe(tabs);
      document.addEventListener("click", (e) => {
        if (!e.target.closest?.(".tabs-menu")) $("#tabs .tabs-menu")?.classList.add("hidden");
      });
    }
    this._tabsUpdate = update;
    strip.scrollLeft = keep;
    strip.querySelector(".tab.on")?.scrollIntoView({ inline: "nearest", block: "nearest" });
    update();
  }

  _renderSheetbar(sheet) {
    const bar = $("#sheetbar");
    const ch = sheet.sheet_changes || [];
    if (!ch.length) return bar.classList.add("hidden");
    bar.classList.remove("hidden");
    // One compact line: per-row/column props are grouped into counts, long
    // values are clipped; the full list lives in the details panel.
    const groups = new Map();
    const singles = [];
    for (const c of ch) {
      const m = /^(row_height|row_hidden|col_width|col_hidden)\./.exec(c.prop);
      if (m) groups.set(m[1], (groups.get(m[1]) || 0) + 1);
      else singles.push(c);
    }
    const clip = (t, n = 48) => (t.length > n ? t.slice(0, n - 1) + "…" : t);
    const items = singles.map((c) => `<span class="sb-item" title="${esc(this._propShort(c))}">${esc(clip(this._propShort(c)))}</span>`);
    for (const [k, n] of groups) items.push(`<span class="sb-item">${{ row_height: "行高", row_hidden: "行隐藏", col_width: "列宽", col_hidden: "列隐藏" }[k]} ×${n}</span>`);
    bar.innerHTML = `<span class="sb-title">工作表级差异 ${ch.length} 项</span>${items.join("")}<span class="sb-more">点击查看全部 ▸</span>`;
    bar.onclick = () => {
      const i = this.view?.units.findIndex((u) => u.type === "sheet");
      if (i >= 0) this.selectUnit(i);
    };
  }

  _propShort(c) {
    const v = (x) => (x === null || x === undefined ? "无" : String(x));
    return `${propLabel(c.prop)}：${v(c.l)} → ${v(c.r)}`;
  }

  _renderNav() {
    const v = this.view;
    const n = v ? v.units.length : 0;
    const c = $("#counter");
    if (!v) c.textContent = "—";
    else if (!n) c.innerHTML = `<span class="ok">没有差异</span>`;
    else if (this.sel >= 0) c.innerHTML = `第 <b>${this.sel + 1}</b> / ${n} 处差异`;
    else c.innerHTML = `共 <b>${n}</b> 处差异`;
  }

  _renderDetails() {
    const d = this.view ? this.view.detailsHtml(this.sel, this.target) : null;
    $("#details-title").innerHTML = d ? `${d.kind ? `<i class="lg lg-${d.kind === "mod" ? "mod" : d.kind}"></i>` : ""}${esc(d.title)}` : "详情";
    $("#details-body").innerHTML = d?.body || "";
  }

  // ------------------------------------------------------------- feedback
  status(msg, err = false) {
    const s = $("#status");
    s.textContent = msg;
    s.classList.toggle("err", err);
  }

  toast(msg) {
    const t = $("#toast");
    t.textContent = msg;
    t.classList.add("show");
    clearTimeout(this._tt);
    this._tt = setTimeout(() => t.classList.remove("show"), 1600);
  }

  showTooltip(html, anchor) {
    const tt = $("#tooltip");
    tt.innerHTML = html;
    tt.classList.remove("hidden");
    const r = anchor.getBoundingClientRect();
    const w = tt.offsetWidth, h = tt.offsetHeight;
    let x = Math.min(window.innerWidth - w - 8, Math.max(8, r.left));
    let y = r.bottom + 6;
    if (y + h > window.innerHeight - 8) y = r.top - h - 6;
    tt.style.left = x + "px";
    tt.style.top = y + "px";
  }
  hideTooltip() {
    $("#tooltip").classList.add("hidden");
  }

  // --------------------------------------------------------- live update
  _connect() {
    const es = (this.es = new EventSource("/api/events"));
    es.addEventListener("update", (ev) => {
      let v;
      try { v = JSON.parse(ev.data).version; } catch { return; }
      if (this._lost) { this._lost = false; this.status(this.meta ? `已重新连接 · 版本 ${v}` : "已连接"); }
      if (v !== this.version && this.version !== -1) this.reload(true);
    });
    es.onerror = () => {
      es.close();
      if (this.quitting) return;
      this._lost = true;
      this.status("与服务的连接已断开，正在重连…", true);
      clearTimeout(this._rc);
      this._rc = setTimeout(() => this._connect(), 2000);
    };
  }
}

window.app = new App();
