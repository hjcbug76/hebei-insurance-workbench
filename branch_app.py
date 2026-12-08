# -*- coding: utf-8 -*-
"""财险地市三险分析器 v2.3 —— 独立可执行程序入口。

双击 EXE（或 python branch_app.py）后：
  1. 本机 127.0.0.1 启动临时 Web 服务，自动打开浏览器；
  2. 可多选上传：C1 分险种月报 + C3 县支月报；
  3. 除原有三险 Excel/专题报告外，另出 freeman 版两个手机版页面
     （河北财险单月全览 / 三险县区查询），结果区可直接在线查看；
  4. 关闭控制台窗口 / Ctrl+C / 页面「退出程序」结束，不留后台进程。

也可用 --cli 走纯命令行模式。
"""
from __future__ import annotations

import argparse
import os
import socket
import sys
import threading
import webbrowser

_BASE = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
if _BASE not in sys.path:
    sys.path.insert(0, _BASE)

from branch_analysis import config                     # noqa: E402
from branch_analysis.pipeline import analyze           # noqa: E402


def safe_print(msg: str = ""):
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        print(msg.encode("gbk", "replace").decode("gbk"), flush=True)


def free_port(preferred: int) -> int:
    for p in range(preferred, preferred + 30):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    raise RuntimeError("找不到可用端口")


def run_cli(args) -> int:
    from branch_analysis.loader import resolve_input
    inp = resolve_input(args.input, os.path.join(_BASE, "input"))
    peers = [p.strip() for p in (args.peers or ",".join(config.PEER_CODES)).split(",") if p.strip()]
    topics = [x.strip() for x in (args.topics or "").split(",") if x.strip()]
    safe_print("[1/3] 读取: " + inp)
    r = analyze(inp, out_dir=args.output, me_code=args.me_code, me_name=args.me_name,
                peers=peers, top_n=args.top_n, month=args.month,
                include_raw=args.include_raw, topics=topics)
    safe_print("[2/3] 完成: %d 行 / %d 地市 / %d 主体" %
               (r.stats["数据行数"], r.stats["地市数"], r.stats["主体数"]))
    safe_print("[3/3] 报告: " + r.report_path)
    for h in r.highlights[:3]:
        safe_print("       - " + h)
    return 0


def run_web(args) -> int:
    from werkzeug.serving import make_server
    from branch_analysis.webapp import WebContext, create_app

    port = free_port(args.port)
    server_ref = {}
    out = args.output or os.path.join(_BASE, "output", "branch_web_runs")
    ctx = WebContext(work_root=out, server_ref=server_ref)
    app = create_app(ctx)
    srv = make_server("127.0.0.1", port, app, threaded=True)
    server_ref["server"] = srv
    url = "http://127.0.0.1:%d/" % port

    safe_print("")
    safe_print("=" * 62)
    safe_print("  " + config.APP_NAME + "  v" + config.APP_VERSION)
    safe_print("  单机离线运行 | 无需数据库 | 数据不离开本机")
    safe_print("  新版本：同时上传 C1 + C3 可出 freeman 版两个手机版页面")
    safe_print("=" * 62)
    safe_print("  打开地址: " + url)
    safe_print("  报告保存: " + ctx.work_root)
    safe_print("  结束运行: 关闭本窗口，或在页面上点「退出程序」。")
    safe_print("=" * 62)
    if not args.no_browser:
        threading.Timer(0.9, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        try:
            srv.server_close()
        except Exception:                              # noqa: BLE001
            pass
        safe_print("服务已停止。")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description=config.APP_NAME + " v" + config.APP_VERSION)
    ap.add_argument("--port", type=int, default=config.DEFAULT_PORT)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--output", help="报告输出目录")
    ap.add_argument("--cli", action="store_true")
    ap.add_argument("--input", help="[CLI] 输入 Excel 路径")
    ap.add_argument("--me-code", default=config.ME_CODE)
    ap.add_argument("--me-name", default=config.ME_NAME)
    ap.add_argument("--peers")
    ap.add_argument("--top-n", type=int, default=config.TOP_N)
    ap.add_argument("--month")
    ap.add_argument("--include-raw", action="store_true")
    ap.add_argument("--topics", default="")
    ap.add_argument("--version", action="version", version=config.APP_VERSION)
    args = ap.parse_args()
    try:
        return run_cli(args) if args.cli else run_web(args)
    except Exception as exc:                            # noqa: BLE001
        import traceback
        traceback.print_exc()
        safe_print("程序出错: " + str(exc))
        if getattr(sys, "frozen", False):
            safe_print("按回车键退出...")
            try:
                input()
            except Exception:                          # noqa: BLE001
                pass
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
