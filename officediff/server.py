"""Local HTTP server: serves the web UI, the diff JSON and live-update events.

Standard library only.  One :class:`Session` holds the two compared files,
the current options and the latest result.  A watcher thread polls file
mtimes and recomputes when either file changes; connected browsers are told
through Server-Sent Events (``/api/events``).
"""

from __future__ import annotations

import json
import mimetypes
import threading
import time
import traceback
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable
from urllib.parse import unquote, urlparse

from .core.options import DiffOptions
from .files import PickerUnavailable, Recent, UploadStore, clean_path, pick_file, stat_file

WEB_DIR = Path(__file__).parent / "web"

EXCEL_EXT = {".xlsx", ".xlsm", ".xltx", ".xltm"}
WORD_EXT = {".docx", ".docm", ".dotx", ".dotm"}

_HEAVY_SHEET_KEYS = ("rows", "cols", "cells", "styles", "merges_l", "merges_r")


def detect_kind(left: Path, right: Path) -> str:
    exts = {left.suffix.lower(), right.suffix.lower()}
    if exts <= EXCEL_EXT:
        return "excel"
    if exts <= WORD_EXT:
        return "word"
    raise ValueError(f"不支持的文件组合：{left.name} / {right.name}（支持 xlsx/xlsm 与 docx）")


def _engine(kind: str) -> Callable[[str, str, DiffOptions], dict]:
    if kind == "excel":
        from .excel.diff import diff_workbooks

        return diff_workbooks
    from .word.diff import diff_documents

    return diff_documents


def file_info(p: Path) -> dict:
    try:
        st = p.stat()
        return {
            "path": str(p),
            "name": p.name,
            "size": st.st_size,
            "mtime": datetime.fromtimestamp(st.st_mtime).isoformat(timespec="seconds"),
        }
    except OSError:
        return {"path": str(p), "name": p.name, "size": None, "mtime": None}


class Session:
    def __init__(
        self,
        left: Path | None,
        right: Path | None,
        options: DiffOptions | None = None,
        demo: dict | None = None,
    ):
        self.lock = threading.RLock()
        self.cond = threading.Condition(self.lock)
        self.options = options or DiffOptions()
        self.version = 0
        self.result: dict | None = None
        self.error: str | None = None
        self.computed_at: str | None = None
        self.demo = demo
        self.left = left
        self.right = right
        self.kind = demo["kind"] if demo else (detect_kind(left, right) if left and right else None)
        self._stamp: tuple | None = None
        self.uploads = UploadStore()
        self.clients = 0  # open browser pages (SSE connections)
        self.ever_connected = False
        self.last_client_change = time.monotonic()
        self.recent = Recent()

    # ---- computing -------------------------------------------------------
    def _stamps(self) -> tuple:
        out = []
        for p in (self.left, self.right):
            try:
                st = p.stat()
                out.append((st.st_mtime_ns, st.st_size))
            except (OSError, AttributeError):
                out.append(None)
        return tuple(out)

    def recompute(self) -> None:
        with self.lock:
            if self.demo is not None:
                result, error = self.demo, None
            elif not (self.left and self.right):
                result, error = None, None
            else:
                stamp = self._stamps()
                try:
                    result = _engine(self.kind)(str(self.left), str(self.right), self.options)
                    error = None
                except Exception as e:  # keep last good result, surface the error
                    traceback.print_exc()
                    result, error = self.result, f"{type(e).__name__}: {e}"
                self._stamp = stamp
            self.result = result
            self.error = error
            self.computed_at = datetime.now().isoformat(timespec="seconds")
            self.version += 1
            self.cond.notify_all()

    def watch_forever(self, interval: float = 1.0) -> None:
        while True:
            time.sleep(interval)
            if self.demo is not None or not (self.left and self.right):
                continue
            stamp = self._stamps()
            if stamp == self._stamp:
                continue
            # Wait until the writer has finished (size/mtime stable), then diff.
            time.sleep(0.4)
            if self._stamps() != stamp:
                continue
            self.recompute()

    # ---- views -----------------------------------------------------------
    def meta(self) -> dict:
        with self.lock:
            return {
                "kind": self.kind,
                "version": self.version,
                "left": file_info(self.left) if self.left else None,
                "right": file_info(self.right) if self.right else None,
                "options": self.options.to_dict(),
                "error": self.error,
                "computed_at": self.computed_at,
                "demo": self.demo is not None,
                "uploaded": {"left": self.uploads.owns(self.left), "right": self.uploads.owns(self.right)},
            }

    def diff_view(self) -> dict | None:
        with self.lock:
            r = self.result
            if r is None or r.get("kind") != "excel":
                return r
            light = dict(r)
            light["sheets"] = [
                {k: v for k, v in s.items() if k not in _HEAVY_SHEET_KEYS} for s in r["sheets"]
            ]
            return light

    def sheet(self, i: int) -> dict | None:
        with self.lock:
            r = self.result
            if not r or r.get("kind") != "excel" or not (0 <= i < len(r["sheets"])):
                return None
            return r["sheets"][i]


class Handler(BaseHTTPRequestHandler):
    session: Session  # set by make_server
    server_version = "OfficeDiff"

    def log_message(self, fmt: str, *args: Any) -> None:  # quiet
        pass

    # ---- helpers ---------------------------------------------------------
    def _json(self, obj: Any, status: int = 200) -> None:
        body = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _file(self, path: Path) -> None:
        try:
            path = path.resolve()
            path.relative_to(WEB_DIR.resolve())
            data = path.read_bytes()
        except (OSError, ValueError):
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        ctype = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8"
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _body(self) -> dict:
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        return json.loads(self.rfile.read(n).decode("utf-8"))

    # ---- routes ----------------------------------------------------------
    def do_GET(self) -> None:
        path = unquote(urlparse(self.path).path)
        s = self.session
        if path in ("/", "/index.html"):
            return self._file(WEB_DIR / "index.html")
        if path.startswith("/static/"):
            return self._file(WEB_DIR / path[len("/static/"):])
        if path == "/api/meta":
            return self._json(s.meta())
        if path == "/api/diff":
            return self._json(s.diff_view())
        if path.startswith("/api/sheet/"):
            try:
                sheet = s.sheet(int(path.rsplit("/", 1)[1]))
            except ValueError:
                sheet = None
            if sheet is None:
                return self._json({"error": "no such sheet"}, 404)
            return self._json(sheet)
        if path == "/api/events":
            return self._events()
        if path == "/api/recent":
            return self._json(s.recent.list())
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        url = urlparse(self.path)
        path = url.path
        s = self.session
        if path == "/api/upload":
            return self._upload(url.query)
        if path == "/api/quit":
            self._json({"ok": True})
            threading.Thread(target=self.server.shutdown, daemon=True).start()
            return
        try:
            body = self._body()
        except (ValueError, UnicodeDecodeError):
            return self._json({"error": "bad json"}, 400)
        if s.demo is not None and path != "/api/options":
            return self._json({"error": "demo 模式不支持该操作"}, 400)
        if path == "/api/options":
            with s.lock:
                merged = s.options.to_dict() | body
                s.options = DiffOptions.from_dict(merged)
            s.recompute()
            return self._json(s.meta())
        if path == "/api/swap":
            with s.lock:
                s.left, s.right = s.right, s.left
            s.recompute()
            return self._json(s.meta())
        if path == "/api/files":
            try:
                left = clean_path(body.get("left", ""))
                right = clean_path(body.get("right", ""))
                stat_file(left)
                stat_file(right)
                kind = detect_kind(left, right)
            except ValueError as e:
                return self._json({"error": str(e)}, 400)
            with s.lock:
                s.left, s.right, s.kind = left, right, kind
            s.recompute()
            if not s.error and not (s.uploads.owns(left) or s.uploads.owns(right)):
                s.recent.add(left, right, kind)
            return self._json(s.meta())
        if path == "/api/stat":
            try:
                return self._json(stat_file(clean_path(body.get("path", ""))))
            except ValueError as e:
                return self._json({"error": str(e)}, 400)
        if path == "/api/pick":
            side = "左侧（旧）" if body.get("side") == "left" else "右侧（新）"
            cur = body.get("current") or ""
            init = str(clean_path(cur).parent) if cur else ""
            try:
                picked = pick_file(f"选择{side}文件", init)
            except PickerUnavailable:
                return self._json({"error": "picker_unavailable"}, 501)
            if not picked:
                return self._json({"path": None})
            try:
                return self._json(stat_file(Path(picked)))
            except ValueError as e:
                return self._json({"error": str(e)}, 400)
        self.send_error(HTTPStatus.NOT_FOUND)

    def _upload(self, query: str) -> None:
        from urllib.parse import parse_qs

        name = (parse_qs(query).get("name") or ["upload"])[0]
        n = int(self.headers.get("Content-Length") or 0)
        remaining = [n]

        def chunks():
            while remaining[0] > 0:
                b = self.rfile.read(min(remaining[0], 1 << 20))
                if not b:
                    break
                remaining[0] -= len(b)
                yield b

        try:
            if self.session.demo is not None:
                raise ValueError("demo 模式不支持该操作")
            p = self.session.uploads.save(name, chunks(), n)
            info = stat_file(p)
        except ValueError as e:
            # drain the body so the client sees the JSON error
            for _ in chunks():
                pass
            return self._json({"error": str(e)}, 400)
        info["uploaded"] = True
        return self._json(info)

    def _events(self) -> None:
        s = self.session
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Connection", "keep-alive")
        self.end_headers()
        seen = s.version
        with s.lock:
            s.clients += 1
            s.ever_connected = True
            s.last_client_change = time.monotonic()
        try:
            self.wfile.write(f"event: update\ndata: {json.dumps({'version': seen})}\n\n".encode())
            self.wfile.flush()
            while True:
                with s.cond:
                    s.cond.wait_for(lambda: s.version != seen, timeout=5)
                    version = s.version
                if version != seen:
                    seen = version
                    msg = f"event: update\ndata: {json.dumps({'version': seen})}\n\n"
                else:
                    msg = ": ping\n\n"
                self.wfile.write(msg.encode())
                self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError, OSError):
            return
        finally:
            with s.lock:
                s.clients -= 1
                s.last_client_change = time.monotonic()


def exit_when_closed(session: Session, httpd, grace: float = 10.0, first: float = 300.0) -> None:
    """Shut the server down once no browser page has been open for ``grace``
    seconds (or none connected within ``first`` seconds).  For launches
    without a console window, where closing the page is the natural "quit"."""
    while True:
        time.sleep(2)
        with session.lock:
            idle = time.monotonic() - session.last_client_change
            n, seen = session.clients, session.ever_connected
        if n == 0 and idle > (grace if seen else first):
            httpd.shutdown()
            return


def make_server(session: Session, host: str = "127.0.0.1", port: int = 0) -> ThreadingHTTPServer:
    handler = type("BoundHandler", (Handler,), {"session": session})
    httpd = ThreadingHTTPServer((host, port), handler)
    httpd.daemon_threads = True
    return httpd
