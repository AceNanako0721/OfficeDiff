#!/usr/bin/env python3
"""Double-click to start OfficeDiff without a console window.

Opens the start page in your browser.  Quit with the "退出" button on the
page; the program also exits by itself shortly after all its pages are closed.
Errors are shown in a message box and written to officediff.log in the temp
folder.
"""
import os
import sys
import tempfile
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
LOG = os.path.join(tempfile.gettempdir(), "officediff.log")


def alert(msg):
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(None, msg, "OfficeDiff", 0x10)
        return
    except Exception:
        pass
    try:
        import tkinter
        from tkinter import messagebox

        root = tkinter.Tk()
        root.withdraw()
        messagebox.showerror("OfficeDiff", msg)
        root.destroy()
        return
    except Exception:
        pass
    sys.__stderr__ and sys.__stderr__.write(msg + "\n")


# pythonw has no console: send output to a log file instead of nowhere.
if sys.stdout is None or sys.stderr is None or os.path.basename(sys.executable).lower().startswith("pythonw"):
    try:
        sys.stdout = sys.stderr = open(LOG, "a", encoding="utf-8", buffering=1)
    except OSError:
        pass

if sys.version_info < (3, 11):
    alert("OfficeDiff 需要 Python 3.11 以上（当前为 %d.%d）。\n"
          "请从 https://www.python.org/downloads/ 安装新版 Python。" % sys.version_info[:2])
    sys.exit(1)

sys.path[:0] = [HERE, os.path.join(HERE, "vendor")]

try:
    from officediff.cli import main

    rc = main(sys.argv[1:] + ["--exit-when-closed"])
except SystemExit as e:
    rc = e.code
except BaseException:
    traceback.print_exc()
    rc = 1
if rc not in (0, None):
    alert("OfficeDiff 启动失败。\n详细信息见：" + LOG)
sys.exit(rc or 0)
