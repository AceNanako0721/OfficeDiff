#!/usr/bin/env python3
"""解除 Windows 的"网络下载标记"（Mark of the Web）。

用法：把下载的 zip 或解压后的文件夹拖到本文件图标上即可（可一次拖多个）。
也可以双击运行，再把文件夹拖进弹出的窗口后按回车。

原理：Windows 把"来自网络"的标记存放在每个文件的 Zone.Identifier
备用数据流里，删除这个数据流即可，效果与右键 → 属性 → "解除锁定"
或 PowerShell 的 Unblock-File 相同。本脚本只删除这一个数据流，
不修改、不移动任何文件内容。

Usage (English): drop a downloaded .zip or an extracted folder onto this
file, or run it and paste/drag a path into the window.  It deletes the
Zone.Identifier alternate data stream of every file, like Unblock-File.
"""

import os
import sys

STREAM = ":Zone.Identifier"


def _long(p):
    """Prefix long absolute paths so Windows accepts them (> MAX_PATH)."""
    p = os.path.abspath(p)
    if os.name == "nt" and len(p) > 240 and not p.startswith("\\\\?\\"):
        p = "\\\\?\\UNC\\" + p[2:] if p.startswith("\\\\") else "\\\\?\\" + p
    return p


def remove_mark(path):
    """Delete path's Zone.Identifier stream.  True if one was removed."""
    try:
        os.remove(_long(path) + STREAM)
        return True
    except FileNotFoundError:
        return False


def iter_targets(path):
    """The path itself plus, for folders, everything inside it."""
    yield path
    if os.path.isdir(path):
        for root, dirs, files in os.walk(path):
            for name in dirs + files:
                yield os.path.join(root, name)


def unblock(paths, remove=remove_mark, out=print):
    """Unblock every path (files or folders).  Returns (removed, scanned, errors)."""
    removed = scanned = errors = 0
    for top in paths:
        if not os.path.exists(top):
            out("找不到：%s" % top)
            errors += 1
            continue
        n_before = removed
        for p in iter_targets(top):
            scanned += 1
            try:
                if remove(p):
                    removed += 1
            except OSError as e:
                errors += 1
                out("失败：%s（%s）" % (p, e.strerror or e))
        out("%s：解除了 %d 个文件的标记" % (top, removed - n_before))
    return removed, scanned, errors


def clean(raw):
    return raw.strip().strip('"').strip("'").strip()


def ask_paths():
    """Interactive fallback when started without arguments."""
    print("请把要解除锁定的文件夹或 zip 拖进本窗口，然后按回车。")
    print("（直接按回车 = 弹出文件夹选择框）")
    try:
        raw = input("> ")
    except EOFError:
        return []
    if raw.strip():
        return [clean(x) for x in _split(raw) if clean(x)]
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        d = filedialog.askdirectory(title="选择要解除锁定的文件夹",
                                    initialdir=os.path.dirname(os.path.abspath(__file__)))
        root.destroy()
        return [d] if d else []
    except Exception as e:  # no tkinter / no display
        print("无法打开选择框：%s" % e)
        return []


def _split(raw):
    """Split a line holding one or more dragged paths (quoted when they have spaces)."""
    out, cur, quoted = [], "", False
    for ch in raw:
        if ch == '"':
            quoted = not quoted
        elif ch == " " and not quoted:
            if cur:
                out.append(cur)
            cur = ""
        else:
            cur += ch
    if cur:
        out.append(cur)
    # A single unquoted path containing spaces: keep it whole.
    if len(out) > 1 and '"' not in raw and os.path.exists(raw.strip()):
        return [raw.strip()]
    return out


def main(argv):
    pause = "--no-pause" not in argv
    args = [a for a in argv if a != "--no-pause"]
    code = 0
    if os.name != "nt":
        print("只有 Windows 有\"网络下载标记\"，这台电脑上不需要处理。")
    else:
        paths = [clean(a) for a in args] or ask_paths()
        if not paths:
            print("没有选择任何文件夹。")
        else:
            removed, scanned, errors = unblock(paths)
            print()
            print("完成：检查 %d 项，解除 %d 个标记%s。" % (
                scanned, removed, "，%d 个失败" % errors if errors else ""))
            if any(p.lower().endswith(".zip") for p in paths):
                print("提示：zip 已解除锁定，现在解压出来的文件不会再带标记。")
            code = 1 if errors else 0
    if pause and os.name == "nt":
        try:
            input("\n按回车关闭…")
        except EOFError:
            pass
    return code


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
