# -*- coding: utf-8 -*-
"""车险承保分析器·精析版 —— 独立程序入口。

双击 EXE（或 python main.py）后：
  1. 本机 127.0.0.1 启动临时 Web 服务；
  2. 自动打开浏览器；
  3. 页面导入 Excel → 分析 → 在线查看 / 下载报告；
  4. 关闭窗口 / Ctrl+C / 页面「退出程序」结束，不留后台进程。
纯命令行模式：python main.py --cli --input xxx.xlsx --output 目录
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

VERSION = "4.0.0"
APP_NAME = "车险承保理赔分析器·月度版（承保+理赔双报告）"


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


def run_web(args):
    from werkzeug.serving import make_server
    from webapp import WebContext, create_app

    port = free_port(args.port)
    server_ref = {}
    ctx = WebContext(work_root=args.output, server_ref=server_ref)
    app = create_app(ctx, server_ref=server_ref)
    srv = make_server("127.0.0.1", port, app, threaded=True)
    server_ref["server"] = srv
    url = "http://127.0.0.1:%d/" % port

    safe_print("")
    safe_print("=" * 60)
    safe_print("  " + APP_NAME + "  v" + VERSION)
    safe_print("  单机离线运行 | 无需数据库 | 数据不离开本机")
    safe_print("=" * 60)
    safe_print("  打开地址: " + url)
    safe_print("  报告保存: " + ctx.work_root)
    safe_print("  浏览器会自动打开；如未打开请手动复制上面地址。")
    safe_print("  结束运行: 关闭本窗口，或页面点「退出程序」。")
    safe_print("=" * 60)
    safe_print("")

    if not args.no_browser:
        threading.Timer(0.9, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        try:
            srv.server_close()
        except Exception:
            pass
        safe_print("服务已停止。")
    return 0


def run_cli(args):
    import loader, analyzer, html_report
    from run import write_excel
    inp = args.input
    if not inp:
        # 默认用内置样例
        inp = os.path.join(_BASE, "input", "车险承保样例.xlsx")
    safe_print("[1/5] 读取: " + inp)
    data = loader.load(inp, extra_dir=args.extradata, week_path=getattr(args, "week", None))
    safe_print("[2/5] 计算指标与诊断 ...")
    R = analyzer.analyze(data)
    R["source"] = inp
    outdir = args.output or os.path.join(os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
                                         else os.path.dirname(os.path.abspath(__file__)), "output")
    os.makedirs(outdir, exist_ok=True)
    safe_print("[3/5] 生成 HTML（桌面版 + 手机版）...")
    hp = os.path.join(outdir, "车险承保深度分析报告.html")
    with open(hp, "w", encoding="utf-8") as f:
        f.write(html_report.render(R))
    mp = os.path.join(outdir, "车险承保深度分析报告_手机版.html")
    with open(mp, "w", encoding="utf-8") as f:
        f.write(html_report.render_mobile(R))
    safe_print("[4/5] 生成 Excel ...")
    xp = os.path.join(outdir, "车险承保深度分析报告.xlsx")
    write_excel(R, xp)
    safe_print("[5/5] 完成")
    safe_print("完成：\n  HTML(桌面): " + hp + "\n  HTML(手机): " + mp + "\n  Excel: " + xp)
    return 0


def main():
    ap = argparse.ArgumentParser(description=APP_NAME + " v" + VERSION)
    ap.add_argument("--port", type=int, default=8767)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--output", help="报告输出目录")
    ap.add_argument("--cli", action="store_true")
    ap.add_argument("--input", help="CLI 模式输入的 Excel")
    ap.add_argument("--extradata", help="CLI 模式配套数据目录（平台/燃油/分车型 xlsx）")
    ap.add_argument("--week", help="CLI 模式最新周（周版承保情况统计）文件路径，用于跨期趋势对比")
    ap.add_argument("--version", action="store_true")
    args = ap.parse_args()
    if args.version:
        safe_print(APP_NAME + " v" + VERSION)
        return 0
    return run_cli(args) if args.cli else run_web(args)


if __name__ == "__main__":
    sys.exit(main())
