// Start page: choose the two files to compare (picker, drag & drop, path, recents).

import { esc, fmtTime, fmtSize } from "./common.js";

const SUPPORTED = /\.(xlsx|xlsm|xltx|xltm|docx|docm|dotx|dotm)$/i;
const KIND_LABEL = { excel: "Excel", word: "Word" };

async function api(url, opts = {}) {
  const r = await fetch(url, { cache: "no-store", ...opts });
  const data = await r.json().catch(() => null);
  if (!r.ok) {
    const e = new Error(data?.error || `${r.status} ${r.statusText}`);
    e.status = r.status;
    throw e;
  }
  return data;
}
const postJSON = (url, body) =>
  api(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });

function kindOf(name) {
  return /\.(doc|dot)[xm]$/i.test(name) ? "word" : "excel";
}

export class StartView {
  constructor(app, host, { left, right, uploaded, error, canReturn }) {
    this.app = app;
    this.host = host;
    this.canReturn = canReturn;
    this.slots = {
      left: left ? { ...left, kind: kindOf(left.name), uploaded: !!uploaded?.left } : null,
      right: right ? { ...right, kind: kindOf(right.name), uploaded: !!uploaded?.right } : null,
    };
    this.busy = { left: null, right: null };
    this.msg = error ? { text: error, bad: true } : null;
    this.recent = [];
    this.render();
    this._loadRecent();
    this._onDragOver = (e) => { e.preventDefault(); };
    this._onDrop = (e) => this._dropPage(e);
    document.addEventListener("dragover", this._onDragOver);
    document.addEventListener("drop", this._onDrop);
  }

  destroy() {
    document.removeEventListener("dragover", this._onDragOver);
    document.removeEventListener("drop", this._onDrop);
    this.host.innerHTML = "";
  }

  // ------------------------------------------------------------ rendering
  render() {
    const s = this.slots;
    const ready = s.left && s.right;
    const mismatch = ready && s.left.kind !== s.right.kind;
    this.host.innerHTML = `
      <div class="start">
        <div class="start-inner">
          <h1>选择要比较的两个文件</h1>
          <p class="start-sub">支持 Excel（.xlsx / .xlsm）和 Word（.docx），两侧需为同一类型。可以点“浏览…”选择，也可以把文件直接拖进来（一次拖入两个文件会依次放入左、右）。</p>
          <div class="start-slots">
            ${this._slotHtml("left")}
            <button class="start-swap tb-btn" id="st-swap" title="左右互换" ${s.left || s.right ? "" : "disabled"}>
              <svg viewBox="0 0 16 16"><path d="M2 5h9V2l4 4-4 4V7H2zM14 11H5v3l-4-4 4-4v3h9z"/></svg>
            </button>
            ${this._slotHtml("right")}
          </div>
          <div class="start-actions">
            ${this.canReturn ? `<button class="tb-btn" id="st-back">返回当前比较</button>` : ""}
            <button class="tb-btn primary big" id="st-go" ${ready && !mismatch ? "" : "disabled"}>开始比较</button>
          </div>
          <div class="start-msg ${this.msg?.bad || mismatch ? "bad" : ""}" id="st-msg">${
            mismatch ? "两侧文件类型不同（一个是 Excel，一个是 Word），无法比较。" : this.msg ? esc(this.msg.text) : ""
          }</div>
          ${this._recentHtml()}
        </div>
      </div>`;
    this._wire();
  }

  _slotHtml(side) {
    const f = this.slots[side];
    const busy = this.busy[side];
    const title = side === "left" ? "左侧（旧版本）" : "右侧（新版本）";
    const body = busy
      ? `<div class="slot-busy"><span class="spinner"></span>${esc(busy)}</div>`
      : f
        ? `<div class="slot-file">
             <div class="slot-icon k-${f.kind}">${f.kind === "word" ? "W" : "X"}</div>
             <div class="slot-meta">
               <div class="slot-name" title="${esc(f.path)}">${esc(f.name)}</div>
               <div class="slot-sub">${KIND_LABEL[f.kind]} · ${fmtSize(f.size)}${f.mtime ? " · " + esc(fmtTime(f.mtime)) : ""}</div>
               <div class="slot-sub muted">${f.uploaded ? "已上传的副本：原文件修改后不会自动刷新" : esc(f.path)}</div>
             </div>
             <button class="slot-clear" data-clear="${side}" title="清除">×</button>
           </div>`
        : `<div class="slot-empty">把文件拖到这里</div>`;
    return `
      <section class="slot ${f ? "filled" : ""}" data-side="${side}">
        <div class="slot-title"><span class="side-tag ${side === "left" ? "l" : "r"}">${side === "left" ? "左" : "右"}</span>${title}</div>
        <div class="slot-drop" data-drop="${side}">${body}</div>
        <div class="slot-row">
          <button class="tb-btn" data-browse="${side}">浏览…</button>
          <input type="text" class="slot-path" data-path="${side}" placeholder="或粘贴文件路径后按回车" spellcheck="false">
          <input type="file" class="hidden" data-file="${side}" accept=".xlsx,.xlsm,.xltx,.xltm,.docx,.docm,.dotx,.dotm">
        </div>
      </section>`;
  }

  _recentHtml() {
    const items = this.recent.filter((x) => x.exists).slice(0, 8);
    if (!items.length) return "";
    const base = (p) => p.split(/[\\/]/).pop();
    return `
      <div class="start-recent">
        <div class="recent-title">最近比较</div>
        ${items
          .map(
            (x, i) => `
          <button class="recent-item" data-recent="${i}" title="${esc(x.left)}\n${esc(x.right)}">
            <span class="recent-kind k-${x.kind}">${x.kind === "word" ? "W" : "X"}</span>
            <span class="recent-names">${esc(base(x.left))}<span class="muted"> ↔ </span>${esc(base(x.right))}</span>
            <span class="recent-time muted">${esc(fmtTime(x.time))}</span>
          </button>`,
          )
          .join("")}
      </div>`;
  }

  _wire() {
    const h = this.host;
    h.querySelectorAll("[data-browse]").forEach((b) => (b.onclick = () => this.browse(b.dataset.browse)));
    h.querySelectorAll("[data-file]").forEach((inp) => (inp.onchange = () => {
      if (inp.files[0]) this.upload(inp.dataset.file, inp.files[0]);
    }));
    h.querySelectorAll("[data-path]").forEach((inp) => (inp.onkeydown = (e) => {
      if (e.key === "Enter" && inp.value.trim()) this.setPath(inp.dataset.path, inp.value);
    }));
    h.querySelectorAll("[data-path]").forEach((inp) => (inp.onpaste = () => {
      setTimeout(() => inp.value.trim() && this.setPath(inp.dataset.path, inp.value), 0);
    }));
    h.querySelectorAll("[data-clear]").forEach((b) => (b.onclick = () => {
      this.slots[b.dataset.clear] = null;
      this.render();
    }));
    h.querySelectorAll("[data-drop]").forEach((z) => {
      z.ondragenter = z.ondragover = (e) => { e.preventDefault(); e.stopPropagation(); z.classList.add("over"); };
      z.ondragleave = () => z.classList.remove("over");
      z.ondrop = (e) => {
        e.preventDefault();
        e.stopPropagation();
        z.classList.remove("over");
        const files = [...(e.dataTransfer?.files || [])];
        if (files.length >= 2) this._fillTwo(files);
        else if (files[0]) this.upload(z.dataset.drop, files[0]);
      };
    });
    h.querySelectorAll("[data-recent]").forEach((b) => (b.onclick = () => {
      const x = this.recent.filter((r) => r.exists)[+b.dataset.recent];
      this.compare(x.left, x.right);
    }));
    const sw = h.querySelector("#st-swap");
    if (sw) sw.onclick = () => { [this.slots.left, this.slots.right] = [this.slots.right, this.slots.left]; this.render(); };
    const go = h.querySelector("#st-go");
    if (go) go.onclick = () => this.compare(this.slots.left.path, this.slots.right.path);
    const back = h.querySelector("#st-back");
    if (back) back.onclick = () => this.app.leaveStart();
  }

  _say(text, bad = false) {
    this.msg = text ? { text, bad } : null;
    const m = this.host.querySelector("#st-msg");
    if (m) { m.textContent = text || ""; m.classList.toggle("bad", bad); }
  }

  async _loadRecent() {
    try {
      this.recent = await api("/api/recent");
      if (this.recent.some((x) => x.exists)) this.render();
    } catch { /* recents are optional */ }
  }

  // -------------------------------------------------------------- actions
  async browse(side) {
    this.busy[side] = "等待在弹出的窗口中选择文件…";
    this.render();
    try {
      const r = await postJSON("/api/pick", { side, current: this.slots[side]?.uploaded ? "" : this.slots[side]?.path || "" });
      this.busy[side] = null;
      if (r.path) this.slots[side] = { ...r, uploaded: false };
      this.msg = null;
      this.render();
    } catch (e) {
      this.busy[side] = null;
      this.render();
      if (e.status === 501) {
        // No native dialog here (e.g. remote/headless): use the browser's picker (uploads a copy).
        this.host.querySelector(`[data-file="${side}"]`).click();
      } else {
        this._say(e.message, true);
      }
    }
  }

  async setPath(side, raw) {
    try {
      const r = await postJSON("/api/stat", { path: raw });
      this.slots[side] = { ...r, uploaded: false };
      this.msg = null;
      this.render();
    } catch (e) {
      this._say(e.message, true);
    }
  }

  async upload(side, file) {
    if (!SUPPORTED.test(file.name)) return this._say(`不支持的文件类型：${file.name}（支持 xlsx / xlsm / docx）`, true);
    this.busy[side] = `正在读取 ${file.name}…`;
    this.render();
    try {
      const r = await api(`/api/upload?name=${encodeURIComponent(file.name)}`, { method: "POST", body: file });
      this.slots[side] = { ...r, name: file.name, uploaded: true };
      this.msg = null;
    } catch (e) {
      this.msg = { text: e.message, bad: true };
    }
    this.busy[side] = null;
    this.render();
  }

  _fillTwo(files) {
    this.upload("left", files[0]);
    this.upload("right", files[1]);
  }

  _dropPage(e) {
    e.preventDefault();
    const files = [...(e.dataTransfer?.files || [])];
    if (files.length >= 2) return this._fillTwo(files);
    if (files[0]) this.upload(this.slots.left ? "right" : "left", files[0]);
  }

  async compare(left, right) {
    const go = this.host.querySelector("#st-go");
    if (go) go.disabled = true;
    this.app.overlay("正在比较…（大文件可能需要较长时间）");
    try {
      const meta = await postJSON("/api/files", { left, right });
      this.app.overlay(null);
      if (meta.error) {
        this._say(`比较失败：${meta.error}`, true);
        if (go) go.disabled = false;
        return;
      }
      this.app.enterDiff(meta);
    } catch (e) {
      this.app.overlay(null);
      this._say(e.message, true);
      if (go) go.disabled = false;
    }
  }
}
