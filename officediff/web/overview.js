// Vertical overview bar (BC "thumbnail" strip): a mark for every differing row,
// a viewport indicator, click / drag to jump.  Works on any view that provides
//   metrics()  -> {total, top, view}          content px
//   marks()    -> [{y, h, k}]                 k: added|removed|mod|fmt
//   selected() -> {y, h} | null
//   scrollTo(top)

export const MARK_COLORS = {
  added: "#3fae5a",
  removed: "#e05252",
  mod: "#f08c2e",
  fmt: "#9363e6",
};

export class Overview {
  constructor(canvas, provider) {
    this.cv = canvas;
    this.p = provider;
    this.ctx = canvas.getContext("2d");
    this.base = document.createElement("canvas");
    this.dirty = true;
    this._drag = false;
    canvas.addEventListener("pointerdown", (e) => {
      this._drag = true;
      canvas.setPointerCapture(e.pointerId);
      this._jump(e);
    });
    canvas.addEventListener("pointermove", (e) => this._drag && this._jump(e));
    canvas.addEventListener("pointerup", () => (this._drag = false));
    canvas.title = "差异概览：点击或拖动跳转";
    this.ro = new ResizeObserver(() => {
      this.dirty = true;
      this.draw();
    });
    this.ro.observe(canvas);
  }

  destroy() {
    this.ro.disconnect();
  }

  invalidate() {
    this.dirty = true;
    this.draw();
  }

  _jump(e) {
    const r = this.cv.getBoundingClientRect();
    const m = this.p.metrics();
    const frac = Math.min(1, Math.max(0, (e.clientY - r.top) / r.height));
    this.p.scrollTo(frac * m.total - m.view / 2);
  }

  _renderBase(W, H, dpr) {
    const b = this.base;
    b.width = W * dpr;
    b.height = H * dpr;
    const c = b.getContext("2d");
    c.setTransform(dpr, 0, 0, dpr, 0, 0);
    c.fillStyle = "#f4f5f7";
    c.fillRect(0, 0, W, H);
    const m = this.p.metrics();
    const total = Math.max(1, m.total, m.view);
    const marks = this.p.marks();
    for (const mk of marks) {
      const y = (mk.y / total) * H;
      const h = Math.max(2, (mk.h / total) * H);
      c.fillStyle = MARK_COLORS[mk.k] || "#999";
      // added / removed on the half of the side that has the content (BC style)
      if (mk.k === "added") c.fillRect(W / 2, y, W / 2 - 1, h);
      else if (mk.k === "removed") c.fillRect(1, y, W / 2 - 1, h);
      else c.fillRect(1, y, W - 2, h);
    }
    this.dirty = false;
  }

  draw() {
    const cv = this.cv;
    const W = cv.clientWidth;
    const H = cv.clientHeight;
    if (!W || !H) return;
    const dpr = window.devicePixelRatio || 1;
    if (cv.width !== W * dpr || cv.height !== H * dpr) {
      cv.width = W * dpr;
      cv.height = H * dpr;
      this.dirty = true;
    }
    if (this.dirty) this._renderBase(W, H, dpr);
    const c = this.ctx;
    c.setTransform(1, 0, 0, 1, 0, 0);
    c.drawImage(this.base, 0, 0);
    c.setTransform(dpr, 0, 0, dpr, 0, 0);
    const m = this.p.metrics();
    const total = Math.max(1, m.total, m.view);
    const sel = this.p.selected();
    if (sel) {
      const y = (sel.y / total) * H;
      const h = Math.max(3, (sel.h / total) * H);
      c.fillStyle = "#1d2b3a";
      c.fillRect(0, y - 1, W, h + 2);
    }
    const vy = (m.top / total) * H;
    const vh = Math.max(6, (Math.min(m.view, total) / total) * H);
    c.fillStyle = "rgba(40,80,160,0.13)";
    c.fillRect(0, vy, W, vh);
    c.strokeStyle = "rgba(40,80,160,0.75)";
    c.lineWidth = 1;
    c.strokeRect(0.5, vy + 0.5, W - 1, vh - 1);
  }
}
