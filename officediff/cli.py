"""Command line entry point: ``officediff LEFT RIGHT``."""

from __future__ import annotations

import argparse
import json
import sys
import threading
import webbrowser
from pathlib import Path

from . import __version__
from .core.options import DiffOptions
from .server import Session, exit_when_closed, make_server


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="officediff",
        description="并排比较两个 Excel 或 Word 文件（含格式），在浏览器中浏览差异。",
    )
    p.add_argument("left", nargs="?", help="左侧（旧）文件")
    p.add_argument("right", nargs="?", help="右侧（新）文件")
    p.add_argument("--port", type=int, default=0, help="监听端口（默认自动分配）")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--no-browser", action="store_true", help="不自动打开浏览器")
    p.add_argument("--no-watch", action="store_true", help="不监视文件变化")
    p.add_argument("--exit-when-closed", action="store_true",
                   help="浏览器页面全部关闭后自动退出（无控制台窗口启动时使用）")
    p.add_argument("--json", metavar="OUT", help="只计算差异并把 JSON 写到 OUT（- 为标准输出），不启动服务")
    p.add_argument("--demo", metavar="RESULT_JSON", help="直接展示一个预先生成的结果 JSON（前端开发用）")
    p.add_argument("--ignore-case", action="store_true")
    p.add_argument("--ignore-whitespace", action="store_true")
    p.add_argument("--no-format", action="store_true", help="只比较值/文字，不比较格式")
    p.add_argument("--version", action="version", version=f"officediff {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    options = DiffOptions(
        ignore_case=args.ignore_case,
        ignore_whitespace=args.ignore_whitespace,
        compare_formatting=not args.no_format,
    )

    demo = None
    left = right = None
    if args.demo:
        demo = json.loads(Path(args.demo).read_text(encoding="utf-8"))
    else:
        # 0 files: start page; 1 file: start page with the left side preset;
        # 2 files: compare right away.
        left = Path(args.left).expanduser() if args.left else None
        right = Path(args.right).expanduser() if args.right else None
        for f in (left, right):
            if f is not None and not f.is_file():
                print(f"找不到文件：{f}", file=sys.stderr)
                return 2
        if args.json and not (left and right):
            print("--json 需要两个文件", file=sys.stderr)
            return 2

    try:
        session = Session(left, right, options, demo=demo)
    except ValueError as e:
        print(e, file=sys.stderr)
        return 2
    session.recompute()

    if args.json:
        if session.error:
            print(session.error, file=sys.stderr)
            return 1
        # Stream to the destination: huge results must not become one string.
        if args.json == "-":
            json.dump(session.result, sys.stdout, ensure_ascii=False, separators=(",", ":"))
            sys.stdout.write("\n")
        else:
            with open(args.json, "w", encoding="utf-8") as fh:
                json.dump(session.result, fh, ensure_ascii=False, separators=(",", ":"))
        return 0

    if session.error:
        print(f"比较失败：{session.error}", file=sys.stderr)

    httpd = make_server(session, args.host, args.port)
    import atexit

    atexit.register(session.uploads.cleanup)
    url = f"http://{args.host}:{httpd.server_address[1]}/"
    print(f"OfficeDiff {__version__}  {url}   （Ctrl+C 退出）")
    if not args.no_watch:
        threading.Thread(target=session.watch_forever, daemon=True).start()
    if args.exit_when_closed:
        threading.Thread(target=exit_when_closed, args=(session, httpd), daemon=True).start()
    if not args.no_browser:
        threading.Timer(0.3, webbrowser.open, args=(url,)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
