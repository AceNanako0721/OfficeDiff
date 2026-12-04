"""File selection helpers for the start page: native picker, uploads, recents."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
from datetime import datetime
from pathlib import Path

SUPPORTED = {".xlsx", ".xlsm", ".xltx", ".xltm", ".docx", ".docm", ".dotx", ".dotm"}
MAX_UPLOAD = 512 * 1024 * 1024
MAX_RECENT = 12

_PICKER = r"""
import sys
import tkinter as tk
from tkinter import filedialog
root = tk.Tk()
root.withdraw()
root.attributes("-topmost", True)
root.update()
path = filedialog.askopenfilename(
    parent=root,
    title=sys.argv[1],
    initialdir=sys.argv[2] or None,
    filetypes=[("Excel / Word", "*.xlsx *.xlsm *.xltx *.xltm *.docx *.docm *.dotx *.dotm"),
               ("所有文件", "*.*")],
)
root.destroy()
sys.stdout.buffer.write((path or "").encode("utf-8"))
"""

_pick_lock = threading.Lock()


class PickerUnavailable(RuntimeError):
    pass


def clean_path(raw: str) -> Path:
    """Accept pasted paths, including Windows "Copy as path" quotes."""
    s = (raw or "").strip().strip('"').strip("'").strip()
    return Path(s).expanduser()


def stat_file(p: Path) -> dict:
    if not p.is_file():
        raise ValueError(f"找不到文件：{p}")
    if p.suffix.lower() not in SUPPORTED:
        raise ValueError(f"不支持的文件类型：{p.suffix or '（无扩展名）'}（支持 xlsx / xlsm / docx）")
    st = p.stat()
    kind = "word" if p.suffix.lower().startswith((".doc", ".dot")) else "excel"
    return {
        "path": str(p),
        "name": p.name,
        "size": st.st_size,
        "mtime": datetime.fromtimestamp(st.st_mtime).isoformat(timespec="seconds"),
        "kind": kind,
    }


def pick_file(title: str, initial_dir: str | None = None) -> str | None:
    """Open the OS file dialog on this machine.  None when cancelled.

    Runs tkinter in a child process so the dialog never touches the server's
    threads.  Raises PickerUnavailable when no GUI/tkinter is available.
    """
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    with _pick_lock:  # one dialog at a time
        try:
            r = subprocess.run(
                [sys.executable, "-c", _PICKER, title, initial_dir or ""],
                capture_output=True, timeout=600, creationflags=flags,
            )
        except (OSError, subprocess.TimeoutExpired) as e:
            raise PickerUnavailable(str(e)) from e
    if r.returncode != 0:
        raise PickerUnavailable(r.stderr.decode("utf-8", "replace")[-300:])
    out = r.stdout.decode("utf-8", "replace").strip()
    return out or None


class UploadStore:
    """Files dropped onto the page are saved here for the session."""

    def __init__(self) -> None:
        self.root: Path | None = None
        self.n = 0
        self.lock = threading.Lock()

    def save(self, name: str, data_iter, length: int) -> Path:
        name = os.path.basename(name.replace("\\", "/")) or "upload"
        name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
        if Path(name).suffix.lower() not in SUPPORTED:
            raise ValueError(f"不支持的文件类型：{Path(name).suffix or '（无扩展名）'}（支持 xlsx / xlsm / docx）")
        if length > MAX_UPLOAD:
            raise ValueError("文件太大（上限 512MB）")
        with self.lock:
            if self.root is None:
                self.root = Path(tempfile.mkdtemp(prefix="officediff-"))
            self.n += 1
            d = self.root / str(self.n)
            d.mkdir()
        p = d / name
        with open(p, "wb") as f:
            for chunk in data_iter:
                f.write(chunk)
        return p

    def owns(self, p: Path | None) -> bool:
        if p is None or self.root is None:
            return False
        try:
            p.resolve().relative_to(self.root.resolve())
            return True
        except ValueError:
            return False

    def cleanup(self) -> None:
        if self.root is not None:
            shutil.rmtree(self.root, ignore_errors=True)


def _recent_file() -> Path:
    base = os.environ.get("APPDATA") if os.name == "nt" else None
    root = Path(base) / "OfficeDiff" if base else Path.home() / ".officediff"
    return root / "recent.json"


class Recent:
    def __init__(self, path: Path | None = None) -> None:
        self.path = path or _recent_file()
        self.lock = threading.Lock()

    def _load(self) -> list[dict]:
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            return [x for x in data if isinstance(x, dict) and "left" in x and "right" in x]
        except (OSError, ValueError):
            return []

    def list(self) -> list[dict]:
        with self.lock:
            out = []
            for x in self._load():
                x = dict(x)
                x["exists"] = Path(x["left"]).is_file() and Path(x["right"]).is_file()
                out.append(x)
            return out

    def add(self, left: Path, right: Path, kind: str) -> None:
        with self.lock:
            items = [x for x in self._load()
                     if not (x["left"] == str(left) and x["right"] == str(right))]
            items.insert(0, {"left": str(left), "right": str(right), "kind": kind,
                             "time": datetime.now().isoformat(timespec="seconds")})
            try:
                self.path.parent.mkdir(parents=True, exist_ok=True)
                tmp = self.path.with_suffix(".tmp")
                tmp.write_text(json.dumps(items[:MAX_RECENT], ensure_ascii=False, indent=1),
                               encoding="utf-8")
                os.replace(tmp, self.path)
            except OSError:
                pass  # recents are a convenience; never fail a comparison over them
